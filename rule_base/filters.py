import pandas as pd


def filter_ar(
    df: pd.DataFrame,
    amount_col: str,
    days_col: str = "경과일수",
    threshold_days: int = 120,
) -> pd.DataFrame:
    df = df.copy()
    df[amount_col] = pd.to_numeric(df[amount_col], errors="coerce").fillna(0)
    mask = df[days_col] >= threshold_days
    return df[mask].reset_index(drop=True)


def filter_advance(
    df: pd.DataFrame,
    days_col: str = "경과일수",
    recognition_col: str | None = None,
    threshold_days: int = 60,
) -> pd.DataFrame:
    df = df.copy()
    if recognition_col and recognition_col in df.columns:
        not_recognized = (
            df[recognition_col].isna()
            | df[recognition_col].astype(str).str.strip().isin(["", "N", "미인식", "nan"])
        )
        mask = (df[days_col] >= threshold_days) & not_recognized
    else:
        mask = df[days_col] >= threshold_days
    return df[mask].reset_index(drop=True)
