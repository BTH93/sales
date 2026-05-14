from datetime import date
from typing import List, Tuple
import pandas as pd


def parse_dates_and_calc_days(
    df: pd.DataFrame,
    date_column: str,
    base_date: date | None = None,
) -> Tuple[pd.DataFrame, List[dict]]:
    if base_date is None:
        base_date = date.today()

    df = df.copy()
    exceptions: List[dict] = []
    today_ts = pd.Timestamp(base_date)

    df[date_column] = pd.to_datetime(df[date_column], errors="coerce")

    future_mask = df[date_column] > today_ts
    old_mask = df[date_column] < pd.Timestamp("1990-01-01")
    nat_mask = df[date_column].isna()

    for idx in df[future_mask].index:
        exceptions.append({
            "예외유형": "미래날짜",
            "원본행번호": idx + 2,
            "원본값": str(df.loc[idx, date_column]),
            "처리결과": "경과일수 0으로 처리",
        })

    for idx in df[old_mask].index:
        exceptions.append({
            "예외유형": "1990년이전날짜",
            "원본행번호": idx + 2,
            "원본값": str(df.loc[idx, date_column]),
            "처리결과": "경고 후 계속 처리",
        })

    for idx in df[nat_mask].index:
        exceptions.append({
            "예외유형": "날짜파싱실패",
            "원본행번호": idx + 2,
            "원본값": "(파싱불가)",
            "처리결과": "경과일수 -1 처리",
        })

    df["경과일수"] = (today_ts - df[date_column]).dt.days
    df.loc[future_mask, "경과일수"] = 0
    df["경과일수"] = df["경과일수"].fillna(-1).astype(int)

    return df, exceptions
