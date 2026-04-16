import streamlit as st
import pandas as pd
import io
import openpyxl
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D

# 페이지 설정
st.set_page_config(page_title="Shipyard Comment Master v3.9", layout="wide")

st.title("🚢 Shipyard Comment Master")
st.markdown("##### [최종] QR코드 제거 및 현장 사진 위치 최적화")

# 사이드바 설정
main_vendor = st.sidebar.radio("메인 업체 선택", ["수성테크", "인우산업"])
paper_size = st.sidebar.selectbox("용지 크기", ["A4", "A3"])
uploaded_file = st.file_uploader("엑셀 파일(.xlsx) 업로드", type=["xlsx"])

def process_shipyard_data(input_file, main_company):
    wb = openpyxl.load_workbook(input_file)
    ws = wb.active
    
    input_file.seek(0)
    df_raw = pd.read_excel(input_file, header=None)
    header_idx = 2  # 3행
    
    analysis_results = []
    rows_to_keep = list(range(1, header_idx + 2)) 
    
    # [STEP 1] 데이터 분석 및 필터링
    for row_idx in range(header_idx + 1, len(df_raw)):
        def get_val(col_idx):
            val = df_raw.iloc[row_idx, col_idx]
            return str(val).strip() if pd.notna(val) else ""

        dept = get_val(11)
        f_code = get_val(12)
        area = get_val(8).upper()
        title = get_val(3).upper()
        comment = get_val(4).upper()
        full_text = f"{title} {comment}"

        if "의장3부" in dept and any(code in f_code for code in ["선장배관-3", "선장철의장-3"]):
            if any(kw in comment for kw in ["DWG", "DRAWING", "MAKER"]) or "ACC" in area:
                res = "부서 이관"
            elif any(kw in area for kw in ["E/R", "S/G", "A DECK", "B DECK", "C DECK"]) or \
                 any(kw in comment for kw in ["PAINT", "TOUCH UP", "PAINTED", "CABLE", "BINDING", "BIND", "MULTI CORE", "MULTI-CORE", "PANEL", "COMPOUND", "TRAY", "FB"]):
                res = "과 이관"
            else:
                if 'INSULATION' in full_text: res = '보온업체'
                elif 'PASSAVATION' in full_text or 'PASSIVATION' in full_text: res = 'PASSIVATION 업체'
                elif '선장철의장-3' in f_code and main_company == "수성테크":
                    is_inwoo = any(kw in full_text for kw in ['DAVIT', 'CHALK', 'CAPSTAN', 'ACC ', 'DOOR']) or \
                               ('TEST' in full_text and any(x in full_text for x in ['AIR TEST', 'FUNCTION TEST', 'SHOP TEST']))
                    res = "인우산업" if is_inwoo else "수성테크"
                else: res = main_company
            
            rows_to_keep.append(row_idx + 1)
            analysis_results.append({"original_row": row_idx + 1, "res": res, "data": [dept, area, title, comment]})

    # [STEP 2] 이미지 필터링 (현장 사진만 백업, QR코드 제외)
    image_loader = []
    if hasattr(ws, '_images'):
        for img in ws._images:
            try:
                # 시작 위치 파악
                if hasattr(img.anchor, '_from'):
                    img_row = img.anchor._from.row + 1
                    img_col = img.anchor._from.col
                else:
                    img_row = img.anchor.row + 1
                    img_col = img.anchor.col
                
                # 1. 유지될 행에 있고 2. 열 위치가 R열(인덱스 17)이 아닌 경우만 저장
                # 보통 현장 사진은 Q열(16)에 있으므로 17번 열 이미지는 QR코드로 간주하고 제외합니다.
                if img_row in rows_to_keep and img_col < 17:
                    w, h = 0, 0
                    if hasattr(img.anchor, 'ext'):
                        w = int(img.anchor.ext.cx)
                        h = int(img.anchor.ext.cy)
                    elif hasattr(img, 'width') and hasattr(img, 'height'):
                        w = int(img.width * 9525)
                        h = int(img.height * 9525)
                    
                    if w > 0 and h > 0:
                        image_loader.append({'img': img, 'row': int(img_row), 'w': w, 'h': h})
            except Exception:
                continue
        ws._images = []

    # [STEP 3] 행 삭제
    all_rows = list(range(1, ws.max_row + 1))
    for r_num in reversed(all_rows):
        if r_num not in rows_to_keep:
            ws.delete_rows(r_num)

    # [STEP 4] R열(QR코드 열) 삭제
    # R열은 18번째 열입니다.
    ws.delete_cols(18)

    # [STEP 5] 결과 기입 및 현장 사진 재배치
    for i, res_item in enumerate(analysis_results):
        new_row = int(header_idx + 2 + i)
        
        # S열이었던 업체 결과는 이제 R열로 당겨집니다 (삭제 전 19열 -> 삭제 후 18열)
        target_col = 18
        cell = ws.cell(row=new_row, column=target_col)
        cell.value = res_item["res"]
        cell.fill = PatternFill(start_color="FFEBCC", end_color="FFEBCC", fill_type="solid")
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

        for item in image_loader:
            if item['row'] == res_item['original_row']:
                img = item['img']
                try:
                    # 사진은 Q열(17번열)에 배치
                    marker = AnchorMarker(col=int(16), colOff=int(0), row=int(new_row-1), rowOff=int(0))
                    size = XDRPositiveSize2D(int(item['w']), int(item['h']))
                    img.anchor = OneCellAnchor(_from=marker, ext=size)
                    ws.add_image(img)
                except Exception:
                    continue

    # 헤더 이름 수정 (R열로 당겨진 헤더)
    ws.cell(row=3, column=18).value = "작업업체"
    
    # 인쇄 설정 유지
    try:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
    except: pass

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue(), [r["data"] + [r["res"]] for r in analysis_results]

# --- 앱 UI ---
if uploaded_file:
    with st.spinner("QR코드를 제거하고 현장 사진만 정리 중입니다..."):
        try:
            processed_excel, results_list = process_shipyard_data(uploaded_file, main_vendor)
            if results_list:
                st.success(f"✅ 최종 리스트 정리 완료! ({len(results_list)}건)")
                df_view = pd.DataFrame(results_list, columns=["부서", "구역", "제목", "Comment", "결과"])
                st.dataframe(df_view, use_container_width=True, height=400)
                st.download_button("💾 최종 결과 파일 다운로드", processed_excel, f"Comment_List_Final.xlsx")
        except Exception as e:
            st.error(f"오류 발생: {e}")
