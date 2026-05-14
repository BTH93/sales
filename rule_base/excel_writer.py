import io
from datetime import date

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEADER_FILL    = PatternFill(start_color="1565C0", end_color="1565C0", fill_type="solid")
HEADER_FONT    = Font(color="FFFFFF", bold=True)
HIGHLIGHT_FILL = PatternFill(start_color="FFE0B2", end_color="FFE0B2", fill_type="solid")
NEGATIVE_FILL  = PatternFill(start_color="FFCDD2", end_color="FFCDD2", fill_type="solid")
NETTED_FILL    = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
AMOUNT_FORMAT  = '#,##0'

# 미정리집계 시트에 표시할 컬럼 순서 및 후보
_NETTED_DETAIL_MAP = [
    ("계정명",       ["계정명", "채권유형"]),
    ("거래선코드",   ["고객코드", "거래선코드", "KUNNR"]),
    ("거래선명",     ["거래선명", "고객명", "NAME1"]),
    ("전표번호",     ["전표번호", "문서번호", "참조번호", "BELNR", "참조키1"]),
    ("담당자명",     ["담당자명", "참조키2", "ZUONR"]),
    ("전기일",       ["전기일", "BLDAT", "청구일", "FAEDT"]),
    ("현지통화금액", ["청구금액", "현지통화금액", "DMBTR"]),
]

# Excel 쓰기 전용 금액 컬럼 목록 (통화 서식 적용 대상)
_AMOUNT_COLS = [
    "미수잔액", "청구금액", "현지통화금액", "선수금금액",
    "채권_합계금액", "선수금_합계금액", "총_미수금액",
]


def _strip_time(df: pd.DataFrame) -> pd.DataFrame:
    """datetime64 컬럼을 YYYY-MM-DD 문자열로 변환 — Excel·Streamlit 공용."""
    if df is None or df.empty:
        return df
    df = df.copy()
    for col in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[col]):
            df[col] = df[col].dt.strftime("%Y-%m-%d").where(df[col].notna(), "")
    return df


def build_netted_detail(df: pd.DataFrame) -> pd.DataFrame:
    """미정리채권 DataFrame에서 지정 7개 컬럼만 추출해 미정리집계용 뷰를 반환.
    정렬: 계정명 오름차순 → 거래선코드 오름차순."""
    if df is None or df.empty:
        return pd.DataFrame(columns=[t for t, _ in _NETTED_DETAIL_MAP])
    cols = list(df.columns)
    result: dict = {}
    for target, candidates in _NETTED_DETAIL_MAP:
        found = next((c for c in candidates if c in cols), None)
        result[target] = df[found].reset_index(drop=True) if found else pd.Series([""] * len(df))
    out = pd.DataFrame(result)
    sort_cols = [c for c in ["계정명", "거래선코드"] if c in out.columns]
    if sort_cols:
        out = out.sort_values(sort_cols, ascending=True).reset_index(drop=True)
    return out


def _apply_sheet_style(
    ws,
    amount_cols: list[str] | None = None,
    days_col: str | None = "경과일수",
    highlight_days: int = 9999,
    neg_amount_col: str | None = None,
):
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    headers = {cell.value: cell.column for cell in ws[1]}

    for col in ws.columns:
        max_len = max((len(str(cell.value or "")) for cell in col), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 40)

    # 경과일수 초과 행 강조 (연주황)
    if days_col and days_col in headers:
        days_idx = headers[days_col] - 1
        for row in ws.iter_rows(min_row=2):
            try:
                val = row[days_idx].value
                if val is not None and int(val) >= highlight_days:
                    for cell in row:
                        cell.fill = HIGHLIGHT_FILL
            except (ValueError, TypeError):
                pass

    # 음수 금액 행 강조 (연홍색, 연주황보다 우선)
    if neg_amount_col and neg_amount_col in headers:
        neg_idx = headers[neg_amount_col] - 1
        for row in ws.iter_rows(min_row=2):
            try:
                val = row[neg_idx].value
                if val is not None and float(val) < 0:
                    for cell in row:
                        cell.fill = NEGATIVE_FILL
            except (ValueError, TypeError):
                pass

    # 금액 컬럼 통화 서식 (₩#,##0)
    if amount_cols:
        for col_name in amount_cols:
            if col_name in headers:
                col_idx = headers[col_name] - 1
                for row in ws.iter_rows(min_row=2):
                    row[col_idx].number_format = AMOUNT_FORMAT


def write_excel(
    ar_df: pd.DataFrame | None,
    advance_df: pd.DataFrame | None,
    misc_df: pd.DataFrame | None,
    netted_df: pd.DataFrame | None,
    summary_df: pd.DataFrame | None,
    exceptions_df: pd.DataFrame | None,
    excluded_df: pd.DataFrame | None = None,
    base_date: date | None = None,
    ar_highlight_days: int = 120,
    adv_highlight_days: int = 60,
    amount_col: str = "미수잔액",
) -> bytes:
    if base_date is None:
        base_date = date.today()

    def _safe(df):
        """None/빈 DataFrame 보호 후 날짜 문자열 변환."""
        df = df if df is not None and not df.empty else pd.DataFrame()
        return _strip_time(df)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        _safe(ar_df).to_excel(writer,       sheet_name="매출채권",  index=False)
        _safe(advance_df).to_excel(writer,   sheet_name="선수금",   index=False)
        _safe(misc_df).to_excel(writer,      sheet_name="미수금",   index=False)
        _safe(netted_df).to_excel(writer,    sheet_name="미정리채권", index=False)
        _safe(excluded_df).to_excel(writer,  sheet_name="예외처리",  index=False)
        _safe(summary_df).to_excel(writer,   sheet_name="미회수집계", index=False)
        _strip_time(build_netted_detail(netted_df)).to_excel(writer, sheet_name="미정리집계", index=False)
        if exceptions_df is not None and not exceptions_df.empty:
            exceptions_df.to_excel(writer, sheet_name="오류로그", index=False)

    buf.seek(0)
    wb = openpyxl.load_workbook(buf)

    sheet_cfg = {
        "매출채권":   {"highlight_days": ar_highlight_days,  "neg_amount_col": amount_col},
        "선수금":    {"highlight_days": adv_highlight_days, "neg_amount_col": amount_col},
        "미수금":    {"highlight_days": 9999,               "neg_amount_col": None},
        "미정리채권": {"highlight_days": 9999,               "neg_amount_col": None},
        "예외처리":  {"highlight_days": 9999,               "neg_amount_col": None},
        "미회수집계": {"highlight_days": 9999,               "neg_amount_col": None},
        "미정리집계": {"highlight_days": 9999,               "neg_amount_col": None},
        "오류로그":  {"highlight_days": 9999,               "neg_amount_col": None},
    }

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ws.max_row > 1:
            scfg = sheet_cfg.get(sheet_name, {"highlight_days": 9999, "neg_amount_col": None})
            _apply_sheet_style(
                ws,
                amount_cols=_AMOUNT_COLS,
                days_col="경과일수",
                highlight_days=scfg["highlight_days"],
                neg_amount_col=scfg["neg_amount_col"],
            )

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
