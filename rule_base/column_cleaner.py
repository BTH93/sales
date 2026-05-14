import pandas as pd


def rename_columns(df: pd.DataFrame, column_map: dict) -> pd.DataFrame:
    df = df.copy()
    rename_dict = {k: v for k, v in column_map.items() if k in df.columns}
    return df.rename(columns=rename_dict)


def standardize_columns(
    df: pd.DataFrame,
    amount_cols: list[str] | None = None,
    int_cols: list[str] | None = None,
) -> pd.DataFrame:
    df = df.copy()
    if amount_cols:
        for col in amount_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    if int_cols:
        for col in int_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
    return df
