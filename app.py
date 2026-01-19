import os
import math
import hmac
from io import BytesIO
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


# =========================
# 0) 간단 비밀번호 보호 (Streamlit Secrets: APP_PASSWORD)
# =========================
def check_password():
    """
    Streamlit Cloud > Settings > Secrets 에서
    APP_PASSWORD = "원하는비밀번호"
    를 설정해두면, 접속 시 비밀번호 입력을 요구합니다.
    """
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False

    app_pw = os.environ.get("APP_PASSWORD", "")
    if not app_pw:
        st.error("서버에 APP_PASSWORD가 설정되어 있지 않습니다. (Streamlit Secrets 확인 필요)")
        st.stop()

    if not st.session_state.authenticated:
        st.title("🔐 접근 비밀번호 입력")
        pw = st.text_input("비밀번호", type="password")

        col1, col2 = st.columns([1, 4])
        with col1:
            ok = st.button("확인", use_container_width=True)
        with col2:
            st.caption("※ 이 페이지는 비밀번호 입력 후에만 이용 가능합니다.")

        if ok:
            if hmac.compare_digest(pw, app_pw):
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("비밀번호가 올바르지 않습니다.")

        st.stop()


# =========================
# 1) 경로 설정
# =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
MASTER_PATH = os.path.join(DATA_DIR, "materialMstList.xlsx")
SETS_PATH = os.path.join(DATA_DIR, "장비 예상 투자비 산정 항목분류(수정).xlsx")

# =========================
# 2) 고정값 (의탁자 추정)
# =========================
KITCHEN_PYEONG_FIXED = 20.0
SEATS_PER_PYEONG = 1.95
TABLES_PER_PYEONG = 0.98
COST_PER_PYEONG = 384_000  # 원/평

# =========================
# 3) 키오스크 자재코드 (확정)
# =========================
KIOSK_LOW_CODE = "143357"
KIOSK_HIGH_CODE = "143358"
DONGLE_CODE = "124762"
TTS_CODE = "141615"
V3_CODE = "144279"

# =========================
# 4) 전면간판 (백판 + 채널)
# =========================
FRONT_SIGN_CODES = {"143124", "143128"}
SIGN_BLOCK_KEY = "전면간판 세트구성"

# =========================
# 5) 컬럼 표준(중요: 비고 맨 오른쪽)
# =========================
STD_COLS = ["투자구분", "관리구분", "자재코드", "품명", "수량", "단가", "금액", "비고"]

# =========================
# 6) 유틸
# =========================
def file_exists(path: str) -> bool:
    return os.path.exists(path) and os.path.isfile(path)

def normalize_code(x) -> str:
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return ""
    s = str(x).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s

def to_money(x) -> int:
    try:
        return int(round(float(x), 0))
    except:
        return 0

def fmt_money(x) -> str:
    try:
        return f"{int(x):,}"
    except:
        return str(x)

def norm_str(x) -> str:
    if x is None or (isinstance(x, float) and math.isnan(x)):
        return ""
    return str(x).strip()

def ensure_columns(df: pd.DataFrame) -> pd.DataFrame:
    """표시/엑셀용 컬럼 순서 강제 (비고 맨 오른쪽)"""
    if df is None or df.empty:
        out = pd.DataFrame(columns=STD_COLS)
    else:
        out = df.copy()
        for c in STD_COLS:
            if c not in out.columns:
                out[c] = ""
        out = out[STD_COLS].copy()

    for c in ["수량", "단가", "금액"]:
        out[c] = pd.to_numeric(out[c], errors="coerce").fillna(0).astype(int)
    for c in ["투자구분", "관리구분", "자재코드", "품명", "비고"]:
        out[c] = out[c].astype("string").fillna("").astype(str)
    return out

# =========================
# 7) 마스터 로드 (⭐ 판가금액 기준)
# =========================
@st.cache_data(show_spinner=False)
def load_master(master_path: str) -> pd.DataFrame:
    df = pd.read_excel(master_path, dtype={"자재코드": "string"})
    df.columns = [str(c).strip() for c in df.columns]

    if "자재코드" not in df.columns:
        raise ValueError("마스터 파일에 '자재코드' 컬럼이 없습니다.")

    df["자재코드"] = df["자재코드"].astype("string").fillna("").str.strip()

    price_col = None
    exact_candidates = ["판가금액", "판가", "판매가", "판매금액", "판가액"]
    for c in df.columns:
        if str(c).strip() in exact_candidates:
            price_col = c
            break
    if price_col is None:
        for c in df.columns:
            lc = str(c).replace(" ", "")
            if "판가" in lc or "판매가" in lc or "판매금액" in lc:
                price_col = c
                break
    if price_col is None:
        raise ValueError("마스터 파일에서 '판가금액'(또는 판가/판매가 유사) 컬럼을 찾지 못했습니다.")

    df["_판가금액"] = pd.to_numeric(df[price_col], errors="coerce").fillna(0)

    name_col = None
    for cand in ["자재내역", "품명", "자재명", "내역"]:
        if cand in df.columns:
            name_col = cand
            break
    df["_품명"] = df[name_col].astype("string").fillna("").str.strip() if name_col else ""

    inv_col = None
    for cand in ["투자구분", "투자구분명", "구분"]:
        if cand in df.columns:
            inv_col = cand
            break
    df["_투자구분"] = df[inv_col].astype("string").fillna("").str.strip() if inv_col else ""

    return df

def master_lookup(master_df: pd.DataFrame, code: str) -> dict:
    code = normalize_code(code)
    hit = master_df.loc[master_df["자재코드"] == code]
    if hit.empty:
        return {"품명": "", "판가금액": 0, "투자구분": ""}
    row = hit.iloc[0]
    return {
        "품명": str(row.get("_품명", "")).strip(),
        "판가금액": float(row.get("_판가금액", 0)),
        "투자구분": str(row.get("_투자구분", "")).strip(),
    }

# =========================
# 8) 세트정의 로드: '상황별 투자항목' 시트의 ▶ 블록 읽기
# =========================
@st.cache_data(show_spinner=False)
def read_sets_blocks(sets_path: str) -> dict:
    wb = load_workbook(sets_path, data_only=True)
    sheet_name = "상황별 투자항목"
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"세트정의 엑셀에 '{sheet_name}' 시트가 없습니다. 현재 시트: {wb.sheetnames}")
    ws = wb[sheet_name]

    def row_values(r):
        return [ws.cell(r, c).value for c in range(1, 9)]  # A~H

    blocks = {}
    current_key = None
    current_rows = []

    for r in range(1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        a_str = str(a).strip() if isinstance(a, str) else ""

        if isinstance(a, str) and a_str.startswith("▶"):
            if current_key and current_rows:
                df = pd.DataFrame(
                    current_rows,
                    columns=["투자구분", "자재코드", "품명", "수량", "단가", "금액", "관리구분", "비고"],
                )
                df["자재코드"] = df["자재코드"].apply(normalize_code)
                df = df[df["자재코드"] != ""].copy()
                blocks[current_key] = df

            current_key = a_str.replace("▶", "").strip()
            current_rows = []
            continue

        if current_key:
            row = row_values(r)
            if (row[0] == "투자구분") and (row[1] in ("기자재코드", "자재코드")):
                continue
            if all(v is None for v in row):
                continue
            if isinstance(row[0], str) and row[0].strip().upper().startswith("STEP"):
                continue
            current_rows.append(row)

    if current_key and current_rows:
        df = pd.DataFrame(
            current_rows,
            columns=["투자구분", "자재코드", "품명", "수량", "단가", "금액", "관리구분", "비고"],
        )
        df["자재코드"] = df["자재코드"].apply(normalize_code)
        df = df[df["자재코드"] != ""].copy()
        blocks[current_key] = df

    return blocks

# =========================
# 9) STEP3 키오스크 수량 규칙 반영
# =========================
def build_kiosk_items_from_block(block_df: pd.DataFrame, kiosk_count: int) -> pd.DataFrame:
    kiosk_count = max(0, int(kiosk_count))
    low_qty = 1 if kiosk_count >= 1 else 0
    high_qty = max(kiosk_count - 1, 0)
    etc_qty = kiosk_count

    df = block_df.copy()
    df["자재코드"] = df["자재코드"].apply(normalize_code)
    df["수량"] = pd.to_numeric(df["수량"], errors="coerce").fillna(0).astype(int)

    def set_qty(code, qty):
        m = df["자재코드"] == normalize_code(code)
        if m.any():
            df.loc[m, "수량"] = int(qty)

    set_qty(KIOSK_LOW_CODE, low_qty)
    set_qty(KIOSK_HIGH_CODE, high_qty)
    set_qty(DONGLE_CODE, etc_qty)
    set_qty(TTS_CODE, etc_qty)
    set_qty(V3_CODE, etc_qty)

    df = df[df["수량"] > 0].copy()
    return df

# =========================
# 10) 투자리스트 병합 & 마스터(판가금액) 적용 (관리구분 유지)
# =========================
def merge_items(df_list, master_df: pd.DataFrame) -> pd.DataFrame:
    if not df_list:
        return pd.DataFrame(columns=STD_COLS)

    df = pd.concat(df_list, ignore_index=True).copy()
    df["자재코드"] = df["자재코드"].apply(normalize_code)
    df["수량"] = pd.to_numeric(df["수량"], errors="coerce").fillna(0).astype(int)

    if "관리구분" not in df.columns:
        df["관리구분"] = ""
    df["관리구분"] = df["관리구분"].apply(norm_str)

    if "비고" not in df.columns:
        df["비고"] = ""
    df["비고"] = df["비고"].apply(norm_str)

    final_names, final_prices, final_inv = [], [], []
    for code in df["자재코드"].tolist():
        m = master_lookup(master_df, code)
        final_names.append(m["품명"])
        final_prices.append(m["판가금액"])
        final_inv.append(m["투자구분"])

    df["마스터품명"] = final_names
    df["마스터판가"] = final_prices
    df["마스터투자구분"] = final_inv

    df["품명"] = df["마스터품명"].where(df["마스터품명"].astype(str).str.strip() != "", df["품명"])
    df["단가_final"] = pd.to_numeric(df["마스터판가"], errors="coerce").fillna(0)

    df["투자구분"] = df["투자구분"].apply(norm_str)
    df["마스터투자구분"] = pd.Series(df["마스터투자구분"]).apply(norm_str)
    df["투자구분"] = df["투자구분"].where(df["투자구분"] != "", df["마스터투자구분"])
    df["투자구분"] = df["투자구분"].where(df["투자구분"] != "", "미분류")

    agg = (
        df.groupby(["투자구분", "관리구분", "자재코드"], as_index=False)
          .agg(
              품명=("품명", "first"),
              수량=("수량", "sum"),
              단가=("단가_final", "max"),
              비고=("비고", "first"),
          )
    )

    agg["금액"] = (agg["수량"] * agg["단가"]).apply(to_money)
    agg["단가"] = pd.to_numeric(agg["단가"], errors="coerce").fillna(0).astype(int)
    agg["금액"] = pd.to_numeric(agg["금액"], errors="coerce").fillna(0).astype(int)

    agg = ensure_columns(agg)
    return agg

# =========================
# 11) 의탁자 추정 (✅ 자산)
# =========================
def furniture_estimate(area_pyeong: float) -> dict:
    total = max(0.0, float(area_pyeong))
    dining = max(0.0, total - KITCHEN_PYEONG_FIXED)
    tables = math.floor(dining * TABLES_PER_PYEONG)
    seats = math.floor(dining * SEATS_PER_PYEONG)
    cost = to_money(dining * COST_PER_PYEONG)
    return {"dining": round(dining, 2), "tables": tables, "seats": seats, "cost": cost}

def make_furniture_row(area_pyeong: float) -> pd.DataFrame:
    e = furniture_estimate(area_pyeong)
    qty = int(math.floor(e["dining"]))
    df = pd.DataFrame([{
        "투자구분": "의탁자",
        "관리구분": "자산",
        "자재코드": "(평당추정)",
        "품명": f"의탁자(평당추정) / 테이블 {e['tables']}조, 의자 {e['seats']}석",
        "수량": qty,
        "단가": COST_PER_PYEONG,
        "금액": e["cost"],
        "비고": "주방 20평 제외 후 평당추정",
    }])
    return ensure_columns(df)

# =========================
# 12) 엑셀 생성 - 헤더 요약정보 박스 추가
# =========================
def _excel_styles():
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="F2F2F2")
    section_fill = PatternFill("solid", fgColor="E8F0FE")
    sum_fill = PatternFill("solid", fgColor="FFF2CC")    # 합계행 강조색
    info_fill = PatternFill("solid", fgColor="F7F7F7")   # 요약정보 박스

    title_font = Font(bold=True, size=14)
    section_font = Font(bold=True, size=12)
    header_font = Font(bold=True)
    sum_font = Font(bold=True)
    info_key_font = Font(bold=True)

    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")
    right = Alignment(horizontal="right", vertical="center")

    return {
        "border": border,
        "header_fill": header_fill,
        "section_fill": section_fill,
        "sum_fill": sum_fill,
        "info_fill": info_fill,
        "title_font": title_font,
        "section_font": section_font,
        "header_font": header_font,
        "sum_font": sum_font,
        "info_key_font": info_key_font,
        "center": center,
        "left": left,
        "right": right,
    }

def _write_info_box(ws, start_row: int, meta: dict, styles: dict):
    keys = [
        ("점포명", meta.get("store_name", "")),
        ("총면적(평)", meta.get("area_pyeong", "")),
        ("외부노출", meta.get("exposure_type", "")),
        ("연료", meta.get("fuel", "")),
        ("주방형태", meta.get("kitchen", "")),
        ("키오스크(대)", meta.get("kiosk_count", "")),
    ]
    rows = [keys[0:2], keys[2:4], keys[4:6]]
    r = start_row
    for row_pairs in rows:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        ws.unmerge_cells(f"A{r}:H{r}")

        (k1, v1), (k2, v2) = row_pairs

        ws.cell(r, 1, k1).font = styles["info_key_font"]
        ws.cell(r, 1).fill = styles["info_fill"]
        ws.cell(r, 1).alignment = styles["left"]
        ws.cell(r, 1).border = styles["border"]

        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        ws.cell(r, 2, v1).fill = styles["info_fill"]
        ws.cell(r, 2).alignment = styles["left"]
        ws.cell(r, 2).border = styles["border"]

        ws.cell(r, 5, k2).font = styles["info_key_font"]
        ws.cell(r, 5).fill = styles["info_fill"]
        ws.cell(r, 5).alignment = styles["left"]
        ws.cell(r, 5).border = styles["border"]

        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
        ws.cell(r, 6, v2).fill = styles["info_fill"]
        ws.cell(r, 6).alignment = styles["left"]
        ws.cell(r, 6).border = styles["border"]

        r += 1
    return r

def _write_table(ws, start_row: int, title: str, df: pd.DataFrame, styles: dict) -> int:
    df = ensure_columns(df)
    cols = STD_COLS
    r = start_row

    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(cols))
    c = ws.cell(r, 1, title)
    c.font = styles["section_font"]
    c.fill = styles["section_fill"]
    c.alignment = styles["left"]
    c.border = styles["border"]
    r += 1

    header_row = r
    for j, h in enumerate(cols, start=1):
        cell = ws.cell(r, j, h)
        cell.font = styles["header_font"]
        cell.fill = styles["header_fill"]
        cell.alignment = styles["center"]
        cell.border = styles["border"]
    r += 1

    for _, row in df.iterrows():
        for j, c_name in enumerate(cols, start=1):
            v = row[c_name]
            cell = ws.cell(r, j, v)
            cell.border = styles["border"]
            if c_name in ("수량", "단가", "금액"):
                cell.alignment = styles["right"]
                cell.number_format = "#,##0"
            else:
                cell.alignment = styles["left"]
        r += 1

    data_end = r - 1
    if data_end >= header_row:
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(len(cols))}{data_end}"

    amt = int(df["금액"].sum()) if not df.empty else 0
    for j in range(1, len(cols) + 1):
        cell = ws.cell(r, j)
        cell.fill = styles["sum_fill"]
        cell.border = styles["border"]

    ws.cell(r, 1, "합계").font = styles["sum_font"]
    ws.cell(r, 1).alignment = styles["left"]

    sum_cell = ws.cell(r, cols.index("금액") + 1, amt)
    sum_cell.font = styles["sum_font"]
    sum_cell.alignment = styles["right"]
    sum_cell.number_format = "#,##0"

    r += 2
    return r

def write_invest_workbook_clean(meta: dict, assets_df: pd.DataFrame, supplies_df: pd.DataFrame, unknown_df: pd.DataFrame) -> bytes:
    styles = _excel_styles()
    wb = Workbook()

    def setup_ws(ws, title_text: str):
        ws["A1"] = "투자비 산정 결과"
        ws["A1"].font = styles["title_font"]
        ws["A2"] = f"생성일시: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        ws["A3"] = title_text
        ws["A3"].font = styles["section_font"]
        widths = [14, 10, 12, 60, 8, 14, 14, 26]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w

    all_df = ensure_columns(pd.concat([assets_df, supplies_df, unknown_df], ignore_index=True))
    assets = ensure_columns(assets_df)
    supplies = ensure_columns(supplies_df)
    unknown = ensure_columns(unknown_df)

    ws_all = wb.active
    ws_all.title = "전체"
    setup_ws(ws_all, "전체 리스트(자산+비품+미분류)")
    next_r = _write_info_box(ws_all, 5, meta, styles)
    ws_all.freeze_panes = f"A{next_r+1}"
    row_ptr = _write_table(ws_all, next_r + 1, "전체 리스트", all_df, styles)

    total_amt = int(all_df["금액"].sum()) if not all_df.empty else 0
    ws_all[f"A{row_ptr}"] = "총 투자비"
    ws_all[f"A{row_ptr}"].font = styles["section_font"]
    ws_all[f"G{row_ptr}"] = total_amt
    ws_all[f"G{row_ptr}"].font = styles["section_font"]
    ws_all[f"G{row_ptr}"].number_format = "#,##0"
    ws_all[f"G{row_ptr}"].alignment = styles["right"]

    ws_a = wb.create_sheet("자산")
    setup_ws(ws_a, "자산 리스트(F.C)")
    next_r = _write_info_box(ws_a, 5, meta, styles)
    ws_a.freeze_panes = f"A{next_r+1}"
    _write_table(ws_a, next_r + 1, "자산 리스트", assets, styles)

    ws_b = wb.create_sheet("비품")
    setup_ws(ws_b, "비품 리스트(F.C)")
    next_r = _write_info_box(ws_b, 5, meta, styles)
    ws_b.freeze_panes = f"A{next_r+1}"
    _write_table(ws_b, next_r + 1, "비품 리스트", supplies, styles)

    if not unknown.empty:
        ws_u = wb.create_sheet("미분류")
        setup_ws(ws_u, "관리구분 미분류(확인 필요)")
        next_r = _write_info_box(ws_u, 5, meta, styles)
        ws_u.freeze_panes = f"A{next_r+1}"
        _write_table(ws_u, next_r + 1, "미분류 리스트", unknown, styles)

    bio = BytesIO()
    wb.save(bio)
    return bio.getvalue()

def write_cover_workbook_clean(meta: dict, invest_df_all: pd.DataFrame, assets_amt: int, supplies_amt: int, unknown_amt: int) -> bytes:
    styles = _excel_styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "갑지(요약)"

    ws["A1"] = "투자비 산정 갑지(요약)"
    ws["A1"].font = styles["title_font"]
    ws["A2"] = f"생성일시: {datetime.now().strftime('%Y-%m-%d %H:%M')}"

    widths = [6, 24, 12, 16]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 4
    info_pairs = [
        ("점포명", meta.get("store_name", "")),
        ("총면적(평)", meta.get("area_pyeong", "")),
        ("외부노출", meta.get("exposure_type", "")),
        ("연료", meta.get("fuel", "")),
        ("주방형태", meta.get("kitchen", "")),
        ("키오스크(대)", meta.get("kiosk_count", "")),
    ]
    for k, v in info_pairs:
        ws.cell(r, 1, k).font = styles["info_key_font"]
        ws.cell(r, 1).fill = styles["info_fill"]
        ws.cell(r, 1).border = styles["border"]
        ws.cell(r, 2, v).fill = styles["info_fill"]
        ws.cell(r, 2).border = styles["border"]
        r += 1

    df = ensure_columns(invest_df_all)
    df_asset = df[df["관리구분"] == "자산"].copy()
    summary = (
        df_asset.groupby("투자구분", as_index=False)
               .agg(수량합=("수량", "sum"), 금액합=("금액", "sum"))
               .sort_values("투자구분")
               .reset_index(drop=True)
    ) if not df_asset.empty else pd.DataFrame(columns=["투자구분", "수량합", "금액합"])

    start_row = r + 1
    headers = ["NO", "투자구분(자산만)", "수량합계", "금액합계"]
    for j, h in enumerate(headers, start=1):
        cell = ws.cell(start_row, j, h)
        cell.font = styles["header_font"]
        cell.fill = styles["header_fill"]
        cell.alignment = styles["center"]
        cell.border = styles["border"]

    rr = start_row + 1
    for i, row in enumerate(summary.itertuples(index=False), start=1):
        vals = [i, row.투자구분, int(row.수량합), int(row.금액합)]
        for j, v in enumerate(vals, start=1):
            cell = ws.cell(rr, j, v)
            cell.border = styles["border"]
            if j == 1:
                cell.alignment = styles["center"]
            elif j in (3, 4):
                cell.alignment = styles["right"]
                cell.number_format = "#,##0"
            else:
                cell.alignment = styles["left"]
        rr += 1

    if rr - 1 >= start_row:
        ws.auto_filter.ref = f"A{start_row}:{get_column_letter(4)}{rr-1}"

    rr += 1
    ws.cell(rr, 1, "참고").font = styles["section_font"]
    rr += 1

    info_rows = [
        ("자산 합계(본표 기준)", assets_amt),
        ("비품 합계(참고)", supplies_amt),
        ("미분류 합계(참고)", unknown_amt),
        ("총 투자비(자산+비품+미분류)", assets_amt + supplies_amt + unknown_amt),
    ]
    for label, amt in info_rows:
        ws.cell(rr, 2, label).font = styles["header_font"]
        c_amt = ws.cell(rr, 4, int(amt))
        c_amt.font = styles["header_font"]
        c_amt.number_format = "#,##0"
        c_amt.alignment = styles["right"]
        rr += 1

    bio = BytesIO()
    wb.save(bio)
    return bio.getvalue()


# =========================
# 13) Streamlit UI (비밀번호 통과 후 실행)
# =========================
def main():
    st.set_page_config(page_title="롯데리아 예상 투자비 산정", layout="wide")
    st.title("롯데리아 예상 투자비 산정")
    st.caption("※ F.C 기준")

    with st.expander("파일 상태(필수 파일 존재 여부)", expanded=True):
        ok_master = file_exists(MASTER_PATH)
        ok_sets = file_exists(SETS_PATH)
        st.write(f"마스터: {'✅' if ok_master else '❌'} {MASTER_PATH}")
        st.write(f"세트정의: {'✅' if ok_sets else '❌'} {SETS_PATH}")
        if not (ok_master and ok_sets):
            st.error("필수 파일이 누락되었습니다. data 폴더에 파일을 넣어주세요.")
            st.stop()

    try:
        master_df = load_master(MASTER_PATH)
        blocks = read_sets_blocks(SETS_PATH)
    except Exception as e:
        st.error(f"데이터 로드 오류: {e}")
        st.stop()

    # 입력
    c1, c2 = st.columns([2, 1])
    with c1:
        store_name = st.text_input("점포명", value="(가칭) 리아 OO점")
        area_pyeong = st.number_input("총면적(평)", min_value=0.0, value=60.0, step=1.0)
        exposure_type = st.radio("STEP0 점포 외부 노출 형태", ["단면 점포", "이면 점포"], horizontal=True, index=0)
    with c2:
        fuel = st.selectbox("STEP1 연료", ["LNG", "LPG", "전기"], index=0)
        kitchen = st.selectbox("STEP2 주방형태", ["일자주방", "복식주방(향후개발)"], index=0)
        kiosk_count = st.number_input("STEP3 키오스크 수량", min_value=0, max_value=20, value=2, step=1)

    st.divider()

    f = furniture_estimate(area_pyeong)
    m0, m1, m2, m3, m4 = st.columns(5)
    m0.metric("총 면적(평)", f"{area_pyeong:.2f}")
    m1.metric("객장면적(평)", f"{f['dining']:.2f}")
    m2.metric("테이블(조)", f"{f['tables']}")
    m3.metric("의자(석)", f"{f['seats']}")
    m4.metric("의탁자 추정비(원)", fmt_money(f["cost"]))

    picked = []

    # STEP0: 전면간판
    sign_df = blocks.get(SIGN_BLOCK_KEY)
    if sign_df is None or sign_df.empty:
        st.warning(f"세트정의에서 ▶ {SIGN_BLOCK_KEY} 블록을 못 찾았습니다.")
    else:
        picked.append(sign_df)

    # STEP1: 연료
    fuel_df = blocks.get(fuel)
    if fuel_df is None or fuel_df.empty:
        st.warning(f"세트정의에서 ▶ {fuel} 블록을 못 찾았습니다.")
    else:
        picked.append(fuel_df)

    # STEP2: 주방형태
    if not kitchen.startswith("복식"):
        k_df = blocks.get("일자주방")
        if k_df is None or k_df.empty:
            st.warning("세트정의에서 ▶ 일자주방 블록을 못 찾았습니다.")
        else:
            picked.append(k_df)

    # STEP3: 키오스크
    kiosk_key = "키오스크(희망 수량 선택)"
    k_df = blocks.get(kiosk_key)
    if k_df is None or k_df.empty:
        st.warning("세트정의에서 ▶ 키오스크(희망 수량 선택) 블록을 못 찾았습니다.")
    else:
        picked.append(build_kiosk_items_from_block(k_df, kiosk_count))

    invest_df_all = merge_items(picked, master_df)

    # 단면/이면 전면간판 배수 적용(143124/143128)
    sign_mult = 1 if exposure_type == "단면 점포" else 2
    mask = invest_df_all["자재코드"].isin(FRONT_SIGN_CODES)
    if mask.any():
        invest_df_all.loc[mask, "수량"] = invest_df_all.loc[mask, "수량"] * sign_mult
        invest_df_all.loc[mask, "금액"] = invest_df_all.loc[mask, "수량"] * invest_df_all.loc[mask, "단가"]

    # 의탁자(자산) 추가
    invest_df_all = pd.concat([invest_df_all, make_furniture_row(area_pyeong)], ignore_index=True)
    invest_df_all = ensure_columns(invest_df_all)

    assets_df = ensure_columns(invest_df_all[invest_df_all["관리구분"] == "자산"].copy())
    supplies_df = ensure_columns(invest_df_all[invest_df_all["관리구분"] == "비품"].copy())
    unknown_df = ensure_columns(invest_df_all[~invest_df_all["관리구분"].isin(["자산", "비품"])].copy())

    assets_amt = int(assets_df["금액"].sum()) if not assets_df.empty else 0
    supplies_amt = int(supplies_df["금액"].sum()) if not supplies_df.empty else 0
    unknown_amt = int(unknown_df["금액"].sum()) if not unknown_df.empty else 0
    total_amt = assets_amt + supplies_amt + unknown_amt

    # 숫자 표시(컬럼 설정)
    NUM_CFG = {
        "수량": st.column_config.NumberColumn("수량"),
        "단가": st.column_config.NumberColumn("단가"),
        "금액": st.column_config.NumberColumn("금액"),
    }

    st.subheader("자산 리스트(F.C)")
    st.dataframe(assets_df, use_container_width=True, hide_index=True, column_config=NUM_CFG)
    st.metric("자산 합계(원)", fmt_money(assets_amt))

    st.divider()

    st.subheader("비품 리스트(F.C)")
    st.dataframe(supplies_df, use_container_width=True, hide_index=True, column_config=NUM_CFG)
    st.metric("비품 합계(원)", fmt_money(supplies_amt))

    if not unknown_df.empty:
        st.divider()
        st.subheader("관리구분 미분류(확인 필요)")
        st.dataframe(unknown_df, use_container_width=True, hide_index=True, column_config=NUM_CFG)
        st.metric("미분류 합계(원)", fmt_money(unknown_amt))

    st.divider()
    st.metric("총 투자비(원) = 자산 + 비품 (+미분류)", fmt_money(total_amt))

    meta = {
        "store_name": store_name,
        "area_pyeong": f"{area_pyeong:.2f}",
        "exposure_type": exposure_type,
        "fuel": fuel,
        "kitchen": kitchen,
        "kiosk_count": int(kiosk_count),
    }

    st.divider()

    left, right = st.columns(2)
    with left:
        invest_bytes = write_invest_workbook_clean(meta, assets_df, supplies_df, unknown_df)
        st.download_button(
            "📥 투자리스트 엑셀 다운로드(요약정보 포함)",
            data=invest_bytes,
            file_name=f"{store_name}_투자리스트_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    with right:
        cover_bytes = write_cover_workbook_clean(meta, invest_df_all, assets_amt, supplies_amt, unknown_amt)
        st.download_button(
            "📥 갑지(요약) 엑셀 다운로드(요약정보 포함)",
            data=cover_bytes,
            file_name=f"{store_name}_갑지요약_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    st.success("완료: 다운로드 버튼으로 엑셀 파일(투자리스트/갑지)을 생성할 수 있습니다.")


# =========================
# 14) 실행 순서: 비밀번호 → 본문
# =========================
check_password()
main()