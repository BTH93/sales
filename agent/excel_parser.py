import io
import pandas as pd


def parse_processed_excel(file_obj) -> dict[str, pd.DataFrame]:
    file_bytes = file_obj.read()
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    return {name: xls.parse(name) for name in xls.sheet_names}


def extract_manager_records(sheets: dict[str, pd.DataFrame]) -> list[dict]:
    for name, df in sheets.items():
        if "요약" in name or "담당자" in name:
            return df.to_dict("records")
    # fallback: first sheet
    if sheets:
        return list(sheets.values())[0].to_dict("records")
    return []


def load_email_master(file_obj) -> dict[str, str]:
    if file_obj is None:
        return {}

    file_bytes = file_obj.read()
    filename = file_obj.name

    if filename.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes))
    else:
        df = pd.read_excel(io.BytesIO(file_bytes))

    name_col = email_col = None
    for col in df.columns:
        col_s = str(col).lower()
        if any(k in col_s for k in ["담당자", "이름", "name"]) and name_col is None:
            name_col = col
        if any(k in col_s for k in ["이메일", "email", "mail"]) and email_col is None:
            email_col = col

    if name_col is None and len(df.columns) >= 2:
        name_col, email_col = df.columns[0], df.columns[1]

    if name_col is None or email_col is None:
        return {}

    return {
        str(n).strip(): str(e).strip()
        for n, e in zip(df[name_col], df[email_col])
        if str(e).strip() and "@" in str(e)
    }
