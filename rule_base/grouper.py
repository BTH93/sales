import pandas as pd


def group_by_manager(
    ar_df: pd.DataFrame | None,
    advance_df: pd.DataFrame | None,
    manager_col: str = "담당자명",
    ar_amount_col: str = "미수잔액",
    advance_amount_col: str = "선수금금액",
    days_col: str = "경과일수",
) -> pd.DataFrame:
    """담당자별 집계 (Part 2 메일 발송 기준)."""

    def _normalize(df: pd.DataFrame) -> pd.DataFrame:
        df = df.copy()
        df[manager_col] = df[manager_col].fillna("").astype(str).str.strip()
        df.loc[df[manager_col] == "", manager_col] = "미배정"
        return df

    ar  = _normalize(ar_df)  if ar_df  is not None and not ar_df.empty  else pd.DataFrame()
    adv = _normalize(advance_df) if advance_df is not None and not advance_df.empty else pd.DataFrame()

    managers: set = set()
    if not ar.empty  and manager_col in ar.columns:  managers |= set(ar[manager_col].unique())
    if not adv.empty and manager_col in adv.columns: managers |= set(adv[manager_col].unique())

    rows = []
    for mgr in managers:
        ar_rows  = ar[ar[manager_col] == mgr]   if not ar.empty  else pd.DataFrame()
        adv_rows = adv[adv[manager_col] == mgr] if not adv.empty else pd.DataFrame()

        ar_amount  = pd.to_numeric(ar_rows[ar_amount_col],  errors="coerce").sum() \
                     if not ar_rows.empty  and ar_amount_col  in ar_rows.columns  else 0
        adv_amount = pd.to_numeric(adv_rows[advance_amount_col], errors="coerce").sum() \
                     if not adv_rows.empty and advance_amount_col in adv_rows.columns else 0
        ar_max  = int(pd.to_numeric(ar_rows[days_col],  errors="coerce").max()) \
                  if not ar_rows.empty  and days_col in ar_rows.columns  else 0
        adv_max = int(pd.to_numeric(adv_rows[days_col], errors="coerce").max()) \
                  if not adv_rows.empty and days_col in adv_rows.columns else 0

        rows.append({
            "담당자명":           mgr,
            "채권_건수":          len(ar_rows),
            "채권_합계금액":      round(ar_amount,  0),
            "채권_최대경과일수":  ar_max,
            "선수금_건수":        len(adv_rows),
            "선수금_합계금액":    round(adv_amount, 0),
            "선수금_최대경과일수": adv_max,
            "총_미수금액":        round(ar_amount + adv_amount, 0),
        })

    result = pd.DataFrame(rows)
    if not result.empty:
        result = result.sort_values("총_미수금액", ascending=False).reset_index(drop=True)
    return result


def group_by_customer(
    ar_df: pd.DataFrame | None,
    advance_df: pd.DataFrame | None,
    customer_col: str = "거래선명",
    customer_code_col: str | None = None,
    manager_col: str = "참조키2",
    ar_amount_col: str = "미수잔액",
    advance_amount_col: str = "미수잔액",
    days_col: str = "경과일수",
) -> pd.DataFrame:
    """거래선(고객)별 집계. 담당자명은 해당 거래선의 최빈 담당자로 표기."""

    def _normalize(df: pd.DataFrame) -> pd.DataFrame:
        df = df.copy()
        df[customer_col] = df[customer_col].fillna("").astype(str).str.strip()
        df.loc[df[customer_col] == "", customer_col] = "미확인거래선"
        return df

    ar  = _normalize(ar_df)  if ar_df  is not None and not ar_df.empty  else pd.DataFrame()
    adv = _normalize(advance_df) if advance_df is not None and not advance_df.empty else pd.DataFrame()

    customers: set = set()
    if not ar.empty  and customer_col in ar.columns:  customers |= set(ar[customer_col].unique())
    if not adv.empty and customer_col in adv.columns: customers |= set(adv[customer_col].unique())

    rows = []
    for cust in customers:
        ar_rows  = ar[ar[customer_col] == cust]   if not ar.empty  else pd.DataFrame()
        adv_rows = adv[adv[customer_col] == cust] if not adv.empty else pd.DataFrame()

        # 거래선코드: 첫 번째 유효값
        code = ""
        if customer_code_col:
            for subset in [ar_rows, adv_rows]:
                if not subset.empty and customer_code_col in subset.columns:
                    vals = subset[customer_code_col].dropna().astype(str).str.strip().tolist()
                    vals = [v for v in vals if v and v.lower() != "nan"]
                    if vals:
                        code = vals[0]
                        break

        # 대표 담당자: 가장 많이 등장하는 값
        mgrs = []
        for subset in [ar_rows, adv_rows]:
            if not subset.empty and manager_col in subset.columns:
                mgrs.extend(subset[manager_col].dropna().astype(str).str.strip().tolist())
        mgrs = [m for m in mgrs if m and m.lower() != "nan"]
        manager = pd.Series(mgrs).mode()[0] if mgrs else "미배정"

        ar_amount  = pd.to_numeric(ar_rows[ar_amount_col],  errors="coerce").sum() \
                     if not ar_rows.empty  and ar_amount_col  in ar_rows.columns  else 0
        adv_amount = pd.to_numeric(adv_rows[advance_amount_col], errors="coerce").sum() \
                     if not adv_rows.empty and advance_amount_col in adv_rows.columns else 0
        ar_max  = int(pd.to_numeric(ar_rows[days_col],  errors="coerce").max()) \
                  if not ar_rows.empty  and days_col in ar_rows.columns  else 0
        adv_max = int(pd.to_numeric(adv_rows[days_col], errors="coerce").max()) \
                  if not adv_rows.empty and days_col in adv_rows.columns else 0

        row: dict = {}
        if customer_code_col:
            row["거래선코드"] = code
        row.update({
            "거래선명":           cust,
            "담당자명":           manager,
            "채권_건수":          len(ar_rows),
            "채권_합계금액":      round(ar_amount,  0),
            "채권_최대경과일수":  ar_max,
            "선수금_건수":        len(adv_rows),
            "선수금_합계금액":    round(adv_amount, 0),
            "선수금_최대경과일수": adv_max,
            "총_미수금액":        round(ar_amount + adv_amount, 0),
        })
        rows.append(row)

    result = pd.DataFrame(rows)
    if not result.empty:
        result = result.sort_values("총_미수금액", ascending=False).reset_index(drop=True)
    return result
