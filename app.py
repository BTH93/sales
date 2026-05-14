"""
미회수채권 자동화 시스템 — Streamlit App
Part 1 : Rule Base Engine   (기능 1~8)
Part 2 : 메일 자동화 Agent  (기능 9~13)
"""

import os
import sys
from datetime import date, datetime

import pandas as pd
import streamlit as st
import yaml

sys.path.insert(0, os.path.dirname(__file__))

from rule_base.column_cleaner import rename_columns, standardize_columns
from rule_base.date_processor import parse_dates_and_calc_days
from rule_base.exception_logger import ExceptionLogger
from rule_base.excel_writer import build_netted_detail, write_excel, _strip_time
from rule_base.file_loader import load_file
from rule_base.filters import filter_advance, filter_ar
from rule_base.grouper import group_by_customer, group_by_manager
from agent.excel_parser import extract_manager_records, load_email_master, parse_processed_excel
from agent.mail_generator import generate_clearing_mail, generate_mail
from agent.mail_sender import send_email
from agent.report_writer import write_report


# ─── 헬퍼 함수 ────────────────────────────────────────────────────────────────
def _make_subject(bd: date) -> str:
    return f"[요청] 미회수채권 및 선수금 확인 요청 (기준일: {bd.strftime('%Y-%m-%d')})"


def _fallback_body(rec: dict, bd: date) -> str:
    ar_cnt  = int(rec.get("채권_건수", 0) or 0)
    ar_amt  = float(rec.get("채권_합계금액", 0) or 0)
    ar_max  = int(rec.get("채권_최대경과일수", rec.get("최대_경과일수", 0)) or 0)
    adv_cnt = int(rec.get("선수금_건수", 0) or 0)
    adv_amt = float(rec.get("선수금_합계금액", 0) or 0)
    adv_max = int(rec.get("선수금_최대경과일수", rec.get("최대_경과일수", 0)) or 0)

    body = "안녕하세요. 회계정보팀 배태휘 책임입니다.\n\n"
    body += f"기준일({bd.strftime('%Y-%m-%d')}) 현재 아래와 같이 미회수 채권 현황을 안내드립니다.\n\n"
    if ar_cnt  > 0:
        body += f"■ 매출채권 : {ar_cnt}건 / {ar_amt:,.0f}원 (최대 경과 {ar_max}일)\n"
    if adv_cnt > 0:
        body += f"■ 선수금   : {adv_cnt}건 / {adv_amt:,.0f}원 (최대 경과 {adv_max}일)\n"
    body += "\n조속한 처리 부탁드립니다.\n담당자가 변경되었을 경우 전달 부탁드립니다.\n\n감사합니다."
    return body


def _detect_netted(
    ar_df: pd.DataFrame,
    adv_df: pd.DataFrame,
    cust_col: str | None,
    amt_col: str | None,
    threshold: float = 1.0,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    if not cust_col or not amt_col:
        return ar_df, adv_df, pd.DataFrame()
    if adv_df.empty or cust_col not in adv_df.columns or amt_col not in adv_df.columns:
        return ar_df, adv_df, pd.DataFrame()

    adv_tot = adv_df.groupby(cust_col)[amt_col].apply(
        lambda s: pd.to_numeric(s, errors="coerce").sum()
    )

    ar_tot = pd.Series(dtype=float)
    if not ar_df.empty and cust_col in ar_df.columns and amt_col in ar_df.columns:
        ar_tot = ar_df.groupby(cust_col)[amt_col].apply(
            lambda s: pd.to_numeric(s, errors="coerce").sum()
        )

    # 조건 1: 채권+선수금 합계 ≈ 0 → AR·선수금 행 모두 이동
    common = ar_tot.index.intersection(adv_tot.index)
    cond1 = {c for c in common if abs(ar_tot[c] + adv_tot[c]) < threshold}

    # 조건 2: 선수금 합계 ≈ 0 → 선수금 행만 이동 (AR 유지)
    cond2 = {c for c in adv_tot.index if abs(adv_tot[c]) < threshold and c not in cond1}

    if not cond1 and not cond2:
        return ar_df, adv_df, pd.DataFrame()

    adv_mask_1 = adv_df[cust_col].astype(str).isin({str(c) for c in cond1})
    adv_mask_2 = adv_df[cust_col].astype(str).isin({str(c) for c in cond2})

    adv_clean = adv_df[~(adv_mask_1 | adv_mask_2)].reset_index(drop=True)

    netted_parts = [adv_df[adv_mask_1 | adv_mask_2]]
    if not ar_df.empty and cust_col in ar_df.columns:
        ar_mask_1 = ar_df[cust_col].astype(str).isin({str(c) for c in cond1})
        ar_clean  = ar_df[~ar_mask_1].reset_index(drop=True)
        netted_parts.insert(0, ar_df[ar_mask_1])
    else:
        ar_clean = ar_df

    netted_df = pd.concat(netted_parts, ignore_index=True)
    return ar_clean, adv_clean, netted_df


def _group_netted_by_manager(
    netted_df: pd.DataFrame,
    mgr_col: str | None,
    cust_col: str | None,
    amt_col: str | None,
) -> list[dict]:
    if netted_df.empty or not mgr_col or not cust_col or not amt_col:
        return []
    if mgr_col not in netted_df.columns or cust_col not in netted_df.columns:
        return []

    by_mgr: dict[str, dict] = {}
    for _, row in netted_df.iterrows():
        mgr  = str(row.get(mgr_col, "미배정")).strip() or "미배정"
        cust = str(row.get(cust_col, "")).strip()
        amt  = float(pd.to_numeric(row.get(amt_col, 0), errors="coerce") or 0)
        bond = str(row.get("채권유형", "")).strip()

        by_mgr.setdefault(mgr, {})
        by_mgr[mgr].setdefault(cust, {"채권금액": 0.0, "선수금금액": 0.0})
        if bond == "선수금":
            by_mgr[mgr][cust]["선수금금액"] += amt
        else:
            by_mgr[mgr][cust]["채권금액"] += amt

    return [
        {
            "담당자명": mgr,
            "거래선_목록": [
                {
                    "거래선명":   c,
                    "채권금액":   v["채권금액"],
                    "선수금금액": v["선수금금액"],
                    "순잔액":     v["채권금액"] + v["선수금금액"],
                }
                for c, v in custs.items()
            ],
        }
        for mgr, custs in by_mgr.items()
    ]


def _fallback_clearing_body(rec: dict, bd: date) -> str:
    custs = rec.get("거래선_목록", [])
    body  = "안녕하세요. 회계정보팀 배태휘 책임입니다.\n\n"
    body += f"기준일({bd.strftime('%Y-%m-%d')}) 현재 아래 거래선의 채권·선수금 잔액이 상계되어 미정리 전표가 있습니다.\n"
    body += "전표 정리를 진행해 주시기 바랍니다.\n\n"
    for c in custs:
        body += (
            f"■ {c['거래선명']} : "
            f"채권 {c['채권금액']:,.0f}원 / 선수금 {c['선수금금액']:,.0f}원 "
            f"→ 순잔액 {c['순잔액']:,.0f}원\n"
        )
    body += "\n담당자가 변경되었을 경우 전달 부탁드립니다.\n\n감사합니다."
    return body


# ─── 설정 로드 ────────────────────────────────────────────────────────────────
CONFIG_PATH = os.path.join(os.path.dirname(__file__), "config.yaml")


@st.cache_resource
def _load_config() -> dict:
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return yaml.safe_load(f) or {}
    return {}


def save_config(cfg: dict):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        yaml.dump(cfg, f, allow_unicode=True, default_flow_style=False)


if "cfg" not in st.session_state:
    st.session_state.cfg = _load_config()
cfg = st.session_state.cfg

# ─── 페이지 설정 ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="미회수채권 자동화 시스템",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
/* 전체 폰트 */
html, body, [class*="css"] { font-family: 'Pretendard', 'Noto Sans KR', sans-serif; }

/* 사이드바 */
section[data-testid="stSidebar"] { background: #0d2137; }
section[data-testid="stSidebar"] * { color: #e8edf2 !important; }
section[data-testid="stSidebar"] hr { border-color: #1e3a55; }
section[data-testid="stSidebar"] .stRadio label { font-size: 0.95rem; }

/* 헤더 */
.page-title  { font-size: 1.75rem; font-weight: 700; color: #0d2137; letter-spacing: -.02em; }
.page-sub    { font-size: 0.95rem; color: #6b7684; margin-top: -.4rem; margin-bottom: 1.2rem; }

/* 스텝 뱃지 */
.step-badge  {
    display: inline-block;
    background: #1565C0; color: #fff;
    font-size: .72rem; font-weight: 700;
    padding: .18rem .55rem; border-radius: 999px;
    margin-right: .4rem; vertical-align: middle;
}
.step-label  { font-size: .82rem; font-weight: 600; color: #444; vertical-align: middle; }

/* KPI 카드 */
.kpi-row     { display: flex; gap: 14px; margin: 1rem 0; flex-wrap: wrap; }
.kpi-card    {
    flex: 1; min-width: 130px;
    background: #f4f7fb; border-radius: 12px;
    padding: 14px 18px; border-top: 4px solid #1565C0;
}
.kpi-card.warn { border-top-color: #e65100; }
.kpi-card.ok   { border-top-color: #2e7d32; }
.kpi-num  { font-size: 1.7rem; font-weight: 700; color: #0d2137; line-height: 1.1; }
.kpi-lbl  { font-size: .78rem; color: #6b7684; margin-top: .15rem; }

/* 섹션 구분선 */
.section-divider { border: none; border-top: 1px solid #e8edf2; margin: 1.5rem 0; }

/* 메일 미리보기 카드 */
.mail-header {
    background: #f4f7fb; border-radius: 8px;
    padding: .6rem 1rem; margin-bottom: .3rem;
    font-size: .88rem;
}
</style>
""", unsafe_allow_html=True)


# ─── 사이드바 ─────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 📊 미회수채권 자동화")
    st.markdown("회계정보팀 | 한솔제지")
    st.markdown("---")

    page = st.radio(
        "메뉴",
        ["⚙️  Part 1 · Rule Base", "📧  Part 2 · 메일 자동화", "🛠  설정"],
        label_visibility="collapsed",
    )
    st.markdown("---")

    rb_cfg = cfg.setdefault("rule_base", {})
    st.markdown("**필터 기준**")
    AR_DAYS  = st.number_input("매출채권 경과일수 (≥N일)", value=rb_cfg.get("ar_threshold_days", 120),  min_value=1, step=10)
    ADV_DAYS = st.number_input("선수금 경과일수 (≥N일)",   value=rb_cfg.get("advance_threshold_days", 60), min_value=1, step=10)
    HL_DAYS  = rb_cfg.get("highlight_days", 150)

    st.markdown("---")
    if st.session_state.get("rule_done"):
        st.success("✅ Part 1 완료")
    else:
        st.caption("Part 1을 먼저 실행하세요.")


# ══════════════════════════════════════════════════════════════════════════════
# PART 1  Rule Base Engine
# ══════════════════════════════════════════════════════════════════════════════
if "Part 1" in page:
    st.markdown('<p class="page-title">⚙️  Part 1 · Rule Base Engine</p>', unsafe_allow_html=True)
    st.markdown('<p class="page-sub">매출채권원장.xlsx (원장 시트)를 업로드하면 미회수 채권·선수금을 자동으로 필터링합니다.</p>', unsafe_allow_html=True)

    # ── Step 1 · 파일 & 기준일 ──────────────────────────────────────────────
    st.markdown('<span class="step-badge">STEP 1</span><span class="step-label">파일 업로드 및 기준일자 입력</span>', unsafe_allow_html=True)

    col_up, col_date = st.columns([2, 1])
    with col_up:
        uploaded = st.file_uploader("매출채권원장.xlsx", type=["xlsx", "xls"], label_visibility="collapsed")
    with col_date:
        base_date = st.date_input("기준일자", value=date(2026, 4, 30))

    # ── Step 2 · 컬럼 매핑 (선택) ───────────────────────────────────────────
    st.markdown('<span class="step-badge">STEP 2</span><span class="step-label">컬럼 매핑 (SAP 원본 컬럼명이 다를 경우)</span>', unsafe_allow_html=True)

    with st.expander("컬럼 매핑 열기", expanded=False):
        if "raw_df" in st.session_state:
            raw_cols = ["(자동감지)"] + list(st.session_state["raw_df"].columns)
        else:
            raw_cols = ["(자동감지)"]

        def _pick(label, key, hint):
            guesses = [c for c in raw_cols if hint in str(c)]
            idx = raw_cols.index(guesses[0]) if guesses else 0
            return st.selectbox(label, raw_cols, index=idx, key=key)

        mc1, mc2, mc3 = st.columns(3)
        with mc1:
            m_date = _pick("청구일 / 전기일 컬럼",  "m_date",  "전기일")
            m_mgr  = _pick("담당자명 컬럼",          "m_mgr",   "참조키2")
        with mc2:
            m_amt  = _pick("미수잔액 컬럼",           "m_amt",   "잔액")
            m_cust = _pick("거래선명 (고객명) 컬럼",  "m_cust",  "거래선")
        with mc3:
            m_acct = _pick("계정명 컬럼",             "m_acct",  "계정명")

    # ── Step 3 · 실행 ───────────────────────────────────────────────────────
    st.markdown('<span class="step-badge">STEP 3</span><span class="step-label">분석 실행</span>', unsafe_allow_html=True)

    run_btn = st.button("▶  분석 실행", type="primary", use_container_width=True, disabled=(uploaded is None))

    if run_btn and uploaded:
        exc = ExceptionLogger()
        bar = st.progress(0, "")

        try:
            # 기능 1  파일 로드 (원장 시트)
            bar.progress(10, "[1/8] 파일 로드 중…")
            raw_df = load_file(uploaded, sheet_name="원장")
            st.session_state["raw_df"] = raw_df

            # 전월확인 시트 로드 (없으면 빈 집합)
            prev_excluded: set = set()
            try:
                uploaded.seek(0)
                _prev = pd.read_excel(uploaded, sheet_name="전월확인")
                _col  = "거래선명" if "거래선명" in _prev.columns else _prev.columns[0]
                prev_excluded = {str(v).strip() for v in _prev[_col].dropna() if str(v).strip()}
            except Exception:
                pass

            # 컬럼 매핑 적용
            col_map = {k: v for k, v in {
                m_date: "전기일", m_mgr: "참조키2",
                m_amt:  "미수잔액", m_cust: "거래선명", m_acct: "계정명",
            }.items() if k != "(자동감지)" and k in raw_df.columns}
            df = rename_columns(raw_df, col_map)

            # 기능 2  날짜 파싱·경과일수
            bar.progress(25, "[2/8] 날짜 파싱 · 경과일수 계산 중…")
            date_col = next(
                (c for c in df.columns if any(k in str(c) for k in ["전기일","청구일","FAEDT","BLDAT"])),
                df.columns[0]
            )
            df, date_exc = parse_dates_and_calc_days(df, date_col, base_date=base_date)
            exc.extend(date_exc)

            # 금액 컬럼 후보 탐색
            bar.progress(35, "[3/8] 이상값 감지 중…")
            amt_candidates = [c for c in df.columns if any(k in str(c) for k in ["잔액","금액","WRBTR","DMBTR"])]

            # 기능 3  계정명 기반 채권/선수금/미수금 분류
            bar.progress(45, "[4/8] 채권/선수금/미수금 분류 중…")
            acct_col = next((c for c in df.columns if "계정명" in str(c)), None)
            if acct_col:
                def _classify(x):
                    v = str(x).strip()
                    if v == "선수금":
                        return "선수금"
                    if v == "미수금":
                        return "미수금"
                    return "매출채권"
                df["채권유형"] = df[acct_col].apply(_classify)
            else:
                exc.log("계정명컬럼누락", 0, "(없음)", "전체를 매출채권으로 처리")
                df["채권유형"] = "매출채권"

            ar_base   = df[df["채권유형"] == "매출채권"].copy()
            adv_base  = df[df["채권유형"] == "선수금"].copy()
            misc_base = df[df["채권유형"] == "미수금"].copy()

            # 기능 4  필터링
            bar.progress(55, f"[5/8] 필터링 중 (채권≥{AR_DAYS}일 / 선수금≥{ADV_DAYS}일)…")
            amt_col = amt_candidates[0] if amt_candidates else None
            ar_df = filter_ar(ar_base, amt_col or "미수잔액", "경과일수", threshold_days=AR_DAYS) \
                    if amt_col else ar_base[ar_base["경과일수"] >= AR_DAYS].copy()
            adv_df = filter_advance(adv_base, "경과일수", threshold_days=ADV_DAYS)

            # 담당자 / 거래선 / 거래선코드 컬럼 탐지
            mgr_col  = next((c for c in df.columns if "참조키2" in str(c) or "담당자" in str(c)), None)
            cust_col = next((c for c in df.columns if any(k in str(c) for k in ["거래선명","고객명","NAME1"])), None)
            code_col = next((c for c in df.columns if any(k in str(c) for k in ["고객코드","거래선코드","KUNNR"])), None)

            # 담당자 누락 처리
            if mgr_col:
                for subset in [ar_df, adv_df]:
                    if mgr_col in subset.columns:
                        missing = subset[mgr_col].isna() | subset[mgr_col].astype(str).str.strip().eq("")
                        for idx in subset[missing].index:
                            exc.log("담당자명누락", idx + 2, "(없음)", "미배정 처리")

            # 전월확인 예외처리 — 해당 거래선의 채권·선수금을 예외처리 시트로 분리
            bar.progress(58, "[6/8] 전월확인 예외처리 중…")
            excluded_df = pd.DataFrame()
            if prev_excluded and cust_col:
                _excl_set = prev_excluded
                _parts = []
                for _df, _name in [(ar_df, "ar"), (adv_df, "adv")]:
                    if cust_col in _df.columns:
                        _mask = _df[cust_col].astype(str).str.strip().isin(_excl_set)
                        if _mask.any():
                            _parts.append(_df[_mask].copy())
                            if _name == "ar":
                                ar_df  = _df[~_mask].reset_index(drop=True)
                            else:
                                adv_df = _df[~_mask].reset_index(drop=True)
                if _parts:
                    excluded_df = pd.concat(_parts, ignore_index=True)

            # 미수금 컬럼 표준화
            misc_df = standardize_columns(misc_base, amount_cols=amt_candidates, int_cols=["경과일수"])

            # 미정리채권 감지 (동일 거래선 AR+선수금 합계 ≈ 0)
            bar.progress(65, "[7/8] 미정리채권 감지 중…")
            ar_df, adv_df, netted_df = _detect_netted(ar_df, adv_df, cust_col, amt_col)

            # 기능 5  거래선별 집계 (엑셀 출력용) + 담당자별 집계 (메일 발송용)
            bar.progress(75, "[8/8] 거래선별·담당자별 집계 및 엑셀 생성 중…")
            customer_summary = group_by_customer(
                ar_df  if not ar_df.empty  else None,
                adv_df if not adv_df.empty else None,
                customer_col=cust_col or "거래선명",
                customer_code_col=code_col,
                manager_col=mgr_col  or "참조키2",
                ar_amount_col=amt_col or "미수잔액",
                advance_amount_col=amt_col or "미수잔액",
            )
            manager_summary = group_by_manager(
                ar_df  if not ar_df.empty  else None,
                adv_df if not adv_df.empty else None,
                manager_col=mgr_col or "담당자명",
                ar_amount_col=amt_col or "미수잔액",
                advance_amount_col=amt_col or "미수잔액",
            )

            # 기능 6  컬럼 표준화
            ar_df  = standardize_columns(ar_df,  amount_cols=amt_candidates, int_cols=["경과일수"])
            adv_df = standardize_columns(adv_df, amount_cols=amt_candidates, int_cols=["경과일수"])

            # 기능 7  엑셀 생성
            bar.progress(90, "[8/8] 엑셀 파일 생성 중…")
            excel_bytes = write_excel(
                ar_df          if not ar_df.empty          else None,
                adv_df         if not adv_df.empty         else None,
                misc_df        if not misc_df.empty        else None,
                netted_df      if not netted_df.empty      else None,
                customer_summary if not customer_summary.empty else None,
                exc.to_dataframe() if exc.count() > 0     else None,
                excluded_df=excluded_df if not excluded_df.empty else None,
                base_date=base_date,
                ar_highlight_days=AR_DAYS,
                adv_highlight_days=ADV_DAYS,
                amount_col=amt_col or "미수잔액",
            )
            bar.progress(100, "완료!")

            st.session_state.update({
                "rule_done":        True,
                "ar_df":            ar_df,
                "adv_df":           adv_df,
                "misc_df":          misc_df,
                "netted_df":        netted_df,
                "excluded_df":      excluded_df,
                "customer_summary": customer_summary,
                "summary":          manager_summary,   # Part 2 메일 발송 기준
                "exc_df":           exc.to_dataframe(),
                "excel_bytes":      excel_bytes,
                "base_date":        base_date,
                "total_rows":       len(df),
                "amt_col":          amt_col,
                "mgr_col":          mgr_col,
                "cust_col":         cust_col,
                "code_col":         code_col,
            })

        except Exception as e:
            bar.empty()
            st.error(f"❌ 처리 오류: {e}")
            st.stop()

    # ── 결과 ────────────────────────────────────────────────────────────────
    if st.session_state.get("rule_done"):
        ar_df       = st.session_state["ar_df"]
        adv_df      = st.session_state["adv_df"]
        misc_df     = st.session_state["misc_df"]
        netted_df   = st.session_state.get("netted_df",   pd.DataFrame())
        excluded_df = st.session_state.get("excluded_df", pd.DataFrame())
        cust_summ   = st.session_state.get("customer_summary", pd.DataFrame())
        exc_df      = st.session_state["exc_df"]
        amt_col     = st.session_state.get("amt_col")

        st.markdown("<hr class='section-divider'>", unsafe_allow_html=True)

        # KPI
        ar_sum  = pd.to_numeric(ar_df[amt_col],  errors="coerce").sum() if amt_col and amt_col in ar_df.columns  else 0
        adv_sum = pd.to_numeric(adv_df[amt_col], errors="coerce").sum() if amt_col and amt_col in adv_df.columns else 0
        ar_neg  = int((pd.to_numeric(ar_df[amt_col],  errors="coerce").fillna(0) < 0).sum()) if amt_col and amt_col in ar_df.columns  else 0
        adv_neg = int((pd.to_numeric(adv_df[amt_col], errors="coerce").fillna(0) < 0).sum()) if amt_col and amt_col in adv_df.columns else 0

        st.markdown(f"""
        <div class="kpi-row">
          <div class="kpi-card"><div class="kpi-num">{st.session_state['total_rows']:,}</div><div class="kpi-lbl">전체 데이터</div></div>
          <div class="kpi-card"><div class="kpi-num">{len(ar_df):,}</div><div class="kpi-lbl">매출채권 (≥{AR_DAYS}일)</div></div>
          <div class="kpi-card warn"><div class="kpi-num">{ar_sum:,.0f}</div><div class="kpi-lbl">매출채권 합계 (원)</div></div>
          <div class="kpi-card"><div class="kpi-num">{len(adv_df):,}</div><div class="kpi-lbl">선수금 (≥{ADV_DAYS}일)</div></div>
          <div class="kpi-card warn"><div class="kpi-num">{adv_sum:,.0f}</div><div class="kpi-lbl">선수금 합계 (원)</div></div>
          <div class="kpi-card"><div class="kpi-num">{len(misc_df):,}</div><div class="kpi-lbl">미수금</div></div>
          <div class="kpi-card ok"><div class="kpi-num">{len(netted_df):,}</div><div class="kpi-lbl">미정리채권 (전표정리)</div></div>
          <div class="kpi-card"><div class="kpi-num">{len(excluded_df):,}</div><div class="kpi-lbl">예외처리 (전월확인)</div></div>
          <div class="kpi-card{'  ok' if exc_df.empty else ' warn'}"><div class="kpi-num">{len(exc_df):,}</div><div class="kpi-lbl">오류 기록</div></div>
        </div>
        """, unsafe_allow_html=True)

        if ar_neg + adv_neg > 0:
            st.warning(f"⚠️ 음수 금액: 매출채권 {ar_neg}건 · 선수금 {adv_neg}건 (엑셀에서 연홍색으로 표시됩니다)")
        if not excluded_df.empty:
            st.info(f"ℹ️ 전월확인 예외처리 {len(excluded_df)}건 — '전월확인' 시트 거래선에 해당하는 채권·선수금이 분리되었습니다.")
        if not netted_df.empty:
            st.info(f"ℹ️ 미정리채권 {len(netted_df)}건 감지 — 채권·선수금 합계=0인 거래선, Part 2에서 전표정리 메일을 발송할 수 있습니다.")
        if not exc_df.empty:
            st.warning(f"⚠️ 오류 레코드 {len(exc_df)}건 감지 — '오류 로그' 탭 확인")

        # 결과 탭
        t1, t2, t3, t4, t5, t6, t7, t8 = st.tabs([
            "📋  매출채권", "💰  선수금", "🗂️  미수금", "🔄  미정리채권",
            "🚫  예외처리", "🏢  미회수집계", "📊  미정리집계", "⚠️  오류 로그"
        ])
        with t1:
            st.caption(f"미회수 매출채권 {len(ar_df):,}건 | 경과일수 ≥ {AR_DAYS}일 | 음수 {ar_neg}건 포함")
            st.dataframe(_strip_time(ar_df), use_container_width=True, height=420, hide_index=True)
        with t2:
            st.caption(f"미회수 선수금 {len(adv_df):,}건 | 경과일수 ≥ {ADV_DAYS}일 | 음수 {adv_neg}건 포함")
            st.dataframe(_strip_time(adv_df), use_container_width=True, height=420, hide_index=True)
        with t3:
            st.caption(f"미수금 {len(misc_df):,}건 (필터링 제외 — 별도 관리)")
            st.dataframe(_strip_time(misc_df), use_container_width=True, height=420, hide_index=True)
        with t4:
            if netted_df.empty:
                st.success("미정리채권 없음")
            else:
                st.caption(f"채권+선수금 합계=0인 거래선 {len(netted_df):,}건 — 전표정리 대상 (전체 컬럼)")
                st.dataframe(_strip_time(netted_df), use_container_width=True, height=420, hide_index=True)
        with t5:
            if excluded_df.empty:
                st.success("전월확인 예외처리 건 없음 — 원장 파일에 '전월확인' 시트를 추가하면 해당 거래선이 여기로 분리됩니다.")
            else:
                st.caption(f"전월확인 예외처리 {len(excluded_df):,}건 — 전월확인 시트 거래선에 해당하는 채권·선수금")
                st.dataframe(_strip_time(excluded_df), use_container_width=True, height=420, hide_index=True)
        with t6:
            if not cust_summ.empty:
                disp = cust_summ.copy()
                for c in ["채권_합계금액", "선수금_합계금액", "총_미수금액"]:
                    if c in disp.columns:
                        disp[c] = disp[c].apply(lambda x: f"{x:,.0f}")
                st.dataframe(disp, use_container_width=True, height=420, hide_index=True)
            else:
                st.info("집계 데이터 없음")
        with t7:
            detail_df = build_netted_detail(netted_df)
            if detail_df.empty:
                st.success("미정리채권 없음")
            else:
                st.caption(f"미정리채권 {len(detail_df):,}건 — 계정명·거래선코드·거래선명·전표번호·담당자명·전기일·현지통화금액")
                st.dataframe(detail_df, use_container_width=True, height=420, hide_index=True)
        with t8:
            if exc_df.empty:
                st.success("오류 없음")
            else:
                st.dataframe(exc_df, use_container_width=True, height=300, hide_index=True)

        # 다운로드
        st.markdown("<hr class='section-divider'>", unsafe_allow_html=True)
        file_date = st.session_state["base_date"].strftime("%Y%m%d")
        st.download_button(
            "⬇️  미회수채권 엑셀 다운로드",
            data=st.session_state["excel_bytes"],
            file_name=f"미회수채권_{file_date}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
        st.caption(
            f"[완료] 전체 {st.session_state['total_rows']:,}행 | "
            f"채권: {len(ar_df):,}건 | 선수금: {len(adv_df):,}건 | "
            f"미수금: {len(misc_df):,}건 | 미정리채권: {len(netted_df):,}건 | "
            f"예외처리: {len(excluded_df):,}건 | 오류: {len(exc_df):,}건"
        )


# ══════════════════════════════════════════════════════════════════════════════
# PART 2  Agent — 메일 자동화
# ══════════════════════════════════════════════════════════════════════════════
elif "Part 2" in page:
    st.markdown('<p class="page-title">📧  Part 2 · 메일 자동화 Agent</p>', unsafe_allow_html=True)
    st.markdown('<p class="page-sub">LLM이 담당자별 미회수 채권 회수 요청 메일을 생성·검토·발송합니다.</p>', unsafe_allow_html=True)

    agent_cfg = cfg.setdefault("agent", {})

    # ── Step 1 · 데이터 소스 & 마스터 파일 ─────────────────────────────────
    st.markdown('<span class="step-badge">STEP 1</span><span class="step-label">데이터 소스 및 담당자 마스터</span>', unsafe_allow_html=True)

    col_src, col_mst = st.columns(2)
    with col_src:
        if st.session_state.get("rule_done"):
            st.success(f"✅ Part 1 결과 자동 연동 ({len(st.session_state.get('summary', pd.DataFrame()))}명)")
            result_file = None
        else:
            st.info("Part 1을 먼저 실행하거나 아래에서 파일을 업로드하세요.")
            result_file = st.file_uploader("미회수채권_YYYYMMDD.xlsx", type=["xlsx"])

    with col_mst:
        master_file = st.file_uploader("담당자_마스터.xlsx  (담당자명 · 이메일 컬럼)", type=["xlsx","xls","csv"])

    # ── Step 2 · API & SMTP 설정 ────────────────────────────────────────────
    st.markdown('<span class="step-badge">STEP 2</span><span class="step-label">API 키 및 발송 설정</span>', unsafe_allow_html=True)

    with st.expander("API / SMTP 설정", expanded=not st.session_state.get("agent_cfg_ok")):
        cfg_c1, cfg_c2 = st.columns(2)
        with cfg_c1:
            st.markdown("**Anthropic API 키**")
            api_key = st.text_input("API Key", type="password",
                                    value=st.session_state.get("api_key", ""),
                                    placeholder="sk-ant-…")
            st.caption("미입력 시 템플릿 본문으로 대체합니다.")
        with cfg_c2:
            st.markdown("**발송 방식**")
            mail_method = st.selectbox("방식", ["SMTP", "테스트 모드 (미발송)"])

        st.markdown("**수신 이메일 (고정 발송)**")
        recipient_override = st.text_input(
            "수신 이메일",
            value=st.session_state.get("recipient_override", agent_cfg.get("recipient_override", "thbae@hansol.com")),
            label_visibility="collapsed",
        )
        st.caption("담당자 개별 이메일 대신 이 주소로 일괄 발송됩니다. 제목에 [담당자: OOO]가 자동 추가됩니다.")

        if mail_method == "SMTP":
            sc1, sc2, sc3, sc4 = st.columns(4)
            smtp_h = sc1.text_input("Host",         value=st.session_state.get("smtp_h", agent_cfg.get("smtp", {}).get("host", "")))
            smtp_p = sc2.number_input("Port",        value=int(st.session_state.get("smtp_p", agent_cfg.get("smtp", {}).get("port", 587))), step=1)
            smtp_u = sc3.text_input("발신 이메일",   value=st.session_state.get("smtp_u", agent_cfg.get("smtp", {}).get("user", "")))
            smtp_w = sc4.text_input("비밀번호",       type="password")
        else:
            smtp_h, smtp_p, smtp_u, smtp_w = "", 587, "", ""

        if st.button("저장", type="secondary"):
            st.session_state.update({
                "api_key": api_key, "mail_method": mail_method,
                "smtp_h": smtp_h, "smtp_p": smtp_p, "smtp_u": smtp_u, "smtp_w": smtp_w,
                "recipient_override": recipient_override,
                "agent_cfg_ok": True,
            })
            st.success("설정 저장 완료")

    # ── Step 3 · 메일 생성 ──────────────────────────────────────────────────
    st.markdown('<span class="step-badge">STEP 3</span><span class="step-label">메일 본문 생성</span>', unsafe_allow_html=True)

    gen_btn = st.button("✉️  메일 본문 생성 (LLM)", type="primary", use_container_width=True)

    if gen_btn:
        # 데이터 소스 결정
        summary_df = st.session_state.get("summary")
        base_date_agent = st.session_state.get("base_date", date.today())

        if summary_df is not None and not summary_df.empty:
            records = summary_df.to_dict("records")
        elif result_file:
            sheets  = parse_processed_excel(result_file)
            records = extract_manager_records(sheets)
            base_date_agent = date.today()
        else:
            st.error("데이터 소스가 없습니다. Part 1을 실행하거나 결과 파일을 업로드하세요.")
            st.stop()

        if not records:
            st.error("담당자 목록을 찾을 수 없습니다.")
            st.stop()

        email_map: dict = load_email_master(master_file) if master_file else {}
        ak               = st.session_state.get("api_key", "")
        model            = agent_cfg.get("llm_model", "claude-sonnet-4-6")
        signature        = agent_cfg.get("signature_template", "--\n회계정보팀 | 한솔제지")
        override_email   = st.session_state.get("recipient_override", agent_cfg.get("recipient_override", "thbae@hansol.com"))

        mails  = []
        errors = []
        prog   = st.progress(0, "")

        for i, rec in enumerate(records):
            name = str(rec.get("담당자명", "")).strip()
            if not name or name == "미배정":
                prog.progress((i + 1) / max(len(records), 1))
                continue

            if ak:
                try:
                    result = generate_mail(rec, api_key=ak, model=model,
                                           signature=signature, base_date=base_date_agent)
                    body, subject = result["body"], result["subject"]
                except Exception as e:
                    errors.append(f"{name}: {e}")
                    body    = _fallback_body(rec, base_date_agent)
                    subject = _make_subject(base_date_agent)
            else:
                body    = _fallback_body(rec, base_date_agent)
                subject = _make_subject(base_date_agent)

            subject = f"[담당자: {name}] {subject}"

            mails.append({
                "담당자명":  name,
                "이메일":   override_email,
                "제목":     subject,
                "본문":     body,
                "채권":     f"{int(rec.get('채권_건수',0) or 0)}건 / {float(rec.get('채권_합계금액',0) or 0):,.0f}원",
                "선수금":   f"{int(rec.get('선수금_건수',0) or 0)}건 / {float(rec.get('선수금_합계금액',0) or 0):,.0f}원",
                "발송포함": bool(override_email),
            })
            prog.progress((i + 1) / max(len(records), 1), f"생성 중… {i+1}/{len(records)}")

        prog.empty()
        st.session_state["mails"] = mails

        if errors:
            st.warning("일부 LLM 오류 → 템플릿 본문 사용:\n" + "\n".join(errors))
        st.success(f"✅ 메일 {len(mails)}건 생성 완료  (이메일 없음: {sum(1 for m in mails if not m['이메일'])}건)")

    # ── Step 4 · 검토 및 발송 ───────────────────────────────────────────────
    if st.session_state.get("mails"):
        mails = st.session_state["mails"]

        st.markdown("<hr class='section-divider'>", unsafe_allow_html=True)
        st.markdown('<span class="step-badge">STEP 4</span><span class="step-label">발송 전 검토 · 수정 · 특정 담당자 제외</span>', unsafe_allow_html=True)

        _ov = st.session_state.get("recipient_override", agent_cfg.get("recipient_override", "thbae@hansol.com"))
        st.info(f"📬 모든 메일의 수신자: **{_ov}** | 제목에 [담당자: OOO] 자동 표기")

        for i, mail in enumerate(mails):
            icon = "✅" if mail["발송포함"] else "⛔"
            with st.expander(
                f"{icon}  [{i+1}/{len(mails)}]  **{mail['담당자명']}**  "
                f"<{mail['이메일'] or '이메일 없음'}>  │  채권 {mail['채권']}  │  선수금 {mail['선수금']}"
            ):
                ec1, ec2 = st.columns([3, 1])
                with ec1:
                    st.caption(f"제목: {mail['제목']}")
                    new_body = st.text_area("본문", value=mail["본문"], height=240, key=f"body_{i}")
                    mails[i]["본문"] = new_body
                with ec2:
                    include = st.checkbox("발송 포함", value=mail["발송포함"], key=f"inc_{i}")
                    new_email = st.text_input("수신 이메일", value=mail["이메일"], key=f"em_{i}")
                    mails[i]["발송포함"] = include and bool(new_email)
                    mails[i]["이메일"]   = new_email
                    if not new_email:
                        st.caption("⛔ 이메일 없음 → 자동 제외")

        st.session_state["mails"] = mails

        send_n = sum(1 for m in mails if m["발송포함"] and m["이메일"])
        skip_n = len(mails) - send_n

        st.markdown("<hr class='section-divider'>", unsafe_allow_html=True)
        st.info(f"📬 발송 대상 **{send_n}명** · 제외 **{skip_n}명**")

        send_btn = st.button(
            f"📤  {send_n}건 메일 발송",
            type="primary", use_container_width=True, disabled=(send_n == 0)
        )

        if send_btn:
            method   = st.session_state.get("mail_method", "테스트 모드 (미발송)")
            smtp_cfg = {k: st.session_state.get(k, "") for k in ("smtp_h","smtp_p","smtp_u","smtp_w")}

            results  = []
            s_prog   = st.progress(0, "")
            s_status = st.empty()

            for i, mail in enumerate(mails):
                rec = {"담당자명": mail["담당자명"], "이메일": mail["이메일"],
                       "발송상태": "제외", "실패사유": "", "발송시각": datetime.now().isoformat()}

                if not mail["발송포함"] or not mail["이메일"]:
                    results.append(rec)
                    s_prog.progress((i + 1) / len(mails))
                    continue

                s_status.info(f"발송 중 ({i+1}/{len(mails)}): {mail['담당자명']}")

                if method == "SMTP":
                    smtp_dict = {"host": smtp_cfg["smtp_h"], "port": smtp_cfg["smtp_p"],
                                 "user": smtp_cfg["smtp_u"], "password": smtp_cfg["smtp_w"]}
                    ok, err = send_email(mail["이메일"], mail["제목"], mail["본문"], smtp_dict)
                    rec["발송상태"] = "성공" if ok else "실패"
                    rec["실패사유"] = err or ""
                    rec["발송시각"] = datetime.now().isoformat()
                else:
                    rec["발송상태"] = "성공 (테스트)"
                    rec["발송시각"] = datetime.now().isoformat()

                results.append(rec)
                s_prog.progress((i + 1) / len(mails))

            s_prog.empty()
            s_status.empty()

            # 결과 요약
            ok_n   = sum(1 for r in results if "성공" in r["발송상태"])
            fail_n = sum(1 for r in results if r["발송상태"] == "실패")
            excl_n = sum(1 for r in results if r["발송상태"] == "제외")

            col_ok, col_fail, col_excl, col_tot = st.columns(4)
            col_ok.metric("성공",   f"{ok_n}명")
            col_fail.metric("실패", f"{fail_n}명")
            col_excl.metric("제외", f"{excl_n}명")
            col_tot.metric("전체",  f"{len(results)}명")

            if fail_n == 0:
                st.success("✅ 모든 메일 발송 완료!")
            else:
                st.warning(f"⚠️ {fail_n}건 실패 — 결과 리포트 확인")

            st.dataframe(pd.DataFrame(results), use_container_width=True, height=280, hide_index=True)

            now_str = datetime.now().strftime("%Y%m%d_%H%M%S")
            st.download_button(
                "⬇️  발송결과 엑셀 다운로드",
                data=write_report(results),
                file_name=f"발송결과_{now_str}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )

    # ── 미정리채권 전표정리 메일 ────────────────────────────────────────────
    netted_ss = st.session_state.get("netted_df", pd.DataFrame())
    if not netted_ss.empty:
        st.markdown("<hr class='section-divider'>", unsafe_allow_html=True)
        st.markdown('<span class="step-badge">STEP 5</span><span class="step-label">미정리채권 — 전표정리 요청 메일</span>', unsafe_allow_html=True)
        st.info(f"채권·선수금 합계가 0인 거래선 {len(netted_ss)}건이 감지되었습니다. 담당자에게 전표정리 요청 메일을 발송합니다.")

        gen_cl_btn = st.button("📝  전표정리 요청 메일 생성", type="primary", use_container_width=True)

        if gen_cl_btn:
            mgr_col_s  = st.session_state.get("mgr_col")
            cust_col_s = st.session_state.get("cust_col")
            amt_col_s  = st.session_state.get("amt_col")
            base_date_a = st.session_state.get("base_date", date.today())

            clearing_records = _group_netted_by_manager(netted_ss, mgr_col_s, cust_col_s, amt_col_s)

            email_map: dict = load_email_master(master_file) if master_file else {}
            ak               = st.session_state.get("api_key", "")
            model            = agent_cfg.get("llm_model", "claude-sonnet-4-6")
            signature        = agent_cfg.get("signature_template", "--\n회계정보팀 | 한솔제지")
            override_email   = st.session_state.get("recipient_override", agent_cfg.get("recipient_override", "thbae@hansol.com"))

            cl_mails  = []
            cl_errors = []
            cl_prog   = st.progress(0, "")

            for i, rec in enumerate(clearing_records):
                name = str(rec.get("담당자명", "")).strip()
                if not name or name == "미배정":
                    cl_prog.progress((i + 1) / max(len(clearing_records), 1))
                    continue

                if ak:
                    try:
                        res = generate_clearing_mail(rec, api_key=ak, model=model,
                                                     signature=signature, base_date=base_date_a)
                        body, subject = res["body"], res["subject"]
                    except Exception as e:
                        cl_errors.append(f"{name}: {e}")
                        body    = _fallback_clearing_body(rec, base_date_a)
                        subject = f"[요청] 미정리 전표 정리 요청 (기준일: {base_date_a.strftime('%Y-%m-%d')})"
                else:
                    body    = _fallback_clearing_body(rec, base_date_a)
                    subject = f"[요청] 미정리 전표 정리 요청 (기준일: {base_date_a.strftime('%Y-%m-%d')})"

                subject = f"[담당자: {name}] {subject}"

                cl_mails.append({
                    "담당자명":  name,
                    "이메일":   override_email,
                    "제목":     subject,
                    "본문":     body,
                    "거래선수": len(rec.get("거래선_목록", [])),
                    "발송포함": bool(override_email),
                })
                cl_prog.progress((i + 1) / max(len(clearing_records), 1), f"생성 중… {i+1}/{len(clearing_records)}")

            cl_prog.empty()
            st.session_state["cl_mails"] = cl_mails

            if cl_errors:
                st.warning("일부 LLM 오류 → 템플릿 사용:\n" + "\n".join(cl_errors))
            st.success(f"✅ 전표정리 메일 {len(cl_mails)}건 생성 완료")

        if st.session_state.get("cl_mails"):
            cl_mails = st.session_state["cl_mails"]
            for i, mail in enumerate(cl_mails):
                icon = "✅" if mail["발송포함"] else "⛔"
                with st.expander(f"{icon}  [{i+1}]  **{mail['담당자명']}**  <{mail['이메일'] or '이메일 없음'}>  │  거래선 {mail['거래선수']}건"):
                    ec1, ec2 = st.columns([3, 1])
                    with ec1:
                        st.caption(f"제목: {mail['제목']}")
                        new_body = st.text_area("본문", value=mail["본문"], height=200, key=f"cl_body_{i}")
                        cl_mails[i]["본문"] = new_body
                    with ec2:
                        inc = st.checkbox("발송 포함", value=mail["발송포함"], key=f"cl_inc_{i}")
                        new_em = st.text_input("수신 이메일", value=mail["이메일"], key=f"cl_em_{i}")
                        cl_mails[i]["발송포함"] = inc and bool(new_em)
                        cl_mails[i]["이메일"]   = new_em

            st.session_state["cl_mails"] = cl_mails

            cl_send_n = sum(1 for m in cl_mails if m["발송포함"] and m["이메일"])
            cl_send_btn = st.button(f"📤  전표정리 메일 {cl_send_n}건 발송",
                                    type="primary", use_container_width=True, disabled=(cl_send_n == 0))

            if cl_send_btn:
                method   = st.session_state.get("mail_method", "테스트 모드 (미발송)")
                smtp_cfg = {k: st.session_state.get(k, "") for k in ("smtp_h","smtp_p","smtp_u","smtp_w")}
                cl_results = []

                for mail in cl_mails:
                    rec = {"담당자명": mail["담당자명"], "이메일": mail["이메일"],
                           "발송상태": "제외", "실패사유": "", "발송시각": datetime.now().isoformat()}
                    if mail["발송포함"] and mail["이메일"]:
                        if method == "SMTP":
                            smtp_dict = {"host": smtp_cfg["smtp_h"], "port": smtp_cfg["smtp_p"],
                                         "user": smtp_cfg["smtp_u"], "password": smtp_cfg["smtp_w"]}
                            ok, err = send_email(mail["이메일"], mail["제목"], mail["본문"], smtp_dict)
                            rec["발송상태"] = "성공" if ok else "실패"
                            rec["실패사유"] = err or ""
                        else:
                            rec["발송상태"] = "성공 (테스트)"
                        rec["발송시각"] = datetime.now().isoformat()
                    cl_results.append(rec)

                ok_n = sum(1 for r in cl_results if "성공" in r["발송상태"])
                st.success(f"✅ 전표정리 메일 발송 완료 ({ok_n}/{len(cl_results)}건)")
                st.dataframe(pd.DataFrame(cl_results), use_container_width=True, height=240, hide_index=True)


# ══════════════════════════════════════════════════════════════════════════════
# 설정
# ══════════════════════════════════════════════════════════════════════════════
else:
    st.markdown('<p class="page-title">🛠  설정</p>', unsafe_allow_html=True)

    with st.expander("Rule Base 파라미터", expanded=True):
        rb = cfg.setdefault("rule_base", {})
        c1, c2, c3 = st.columns(3)
        rb["ar_threshold_days"]      = c1.number_input("매출채권 기준일수", value=rb.get("ar_threshold_days",120), min_value=1)
        rb["advance_threshold_days"] = c2.number_input("선수금 기준일수",   value=rb.get("advance_threshold_days",60), min_value=1)
        rb["highlight_days"]         = c3.number_input("강조 경과일수 (주황)", value=rb.get("highlight_days",150), min_value=1)

    with st.expander("SAP 컬럼 매핑", expanded=False):
        col_map = rb.setdefault("column_map", {})
        default_map = {"KUNNR":"고객코드","NAME1":"고객명","ZUONR":"담당자명",
                       "FAEDT":"청구일","DMBTR":"청구금액","WRBTR":"미수잔액"}
        pairs = list(col_map.items()) or list(default_map.items())
        new_map = {}
        for sap, kr in pairs:
            a, b = st.columns(2)
            k = a.text_input("SAP 컬럼명", value=sap, key=f"sap_{sap}")
            v = b.text_input("한글 표준명", value=kr,  key=f"kr_{sap}")
            if k: new_map[k] = v
        col_map.clear(); col_map.update(new_map)

    with st.expander("Agent / LLM 설정", expanded=False):
        ag = cfg.setdefault("agent", {})
        ag["llm_model"] = st.selectbox(
            "LLM 모델",
            ["claude-sonnet-4-6", "claude-opus-4-7", "claude-haiku-4-5-20251001"],
            index=["claude-sonnet-4-6","claude-opus-4-7","claude-haiku-4-5-20251001"].index(
                ag.get("llm_model","claude-sonnet-4-6")
            ),
        )
        ag["signature_template"] = st.text_area(
            "메일 서명 템플릿",
            value=ag.get("signature_template", "--\n회계정보팀 | 한솔제지\nTel: 02-XXX-XXXX\nEmail: finance@hansol.com"),
            height=110,
        )

    with st.expander("SMTP 기본 설정", expanded=False):
        smtp = ag.setdefault("smtp", {})
        smtp["host"] = st.text_input("Host", value=smtp.get("host",""))
        smtp["port"] = st.number_input("Port", value=int(smtp.get("port",587)), min_value=1)
        smtp["user"] = st.text_input("발신 이메일", value=smtp.get("user",""))
        st.caption("비밀번호는 메일 자동화 탭에서 직접 입력합니다.")

    if st.button("💾  설정 저장", type="primary"):
        save_config(cfg)
        _load_config.clear()
        st.success("config.yaml 저장 완료")


