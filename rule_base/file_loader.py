import pandas as pd
import chardet
import io


def detect_encoding(file_bytes: bytes) -> str:
    result = chardet.detect(file_bytes[:10000])
    enc = result.get("encoding") or "utf-8"
    return enc if enc else "utf-8"


def find_header_row(df_raw: pd.DataFrame, max_scan: int = 6) -> int:
    keywords = ["고객", "담당", "금액", "날짜", "청구", "KUNNR", "NAME", "BELNR", "DATE",
                "코드", "잔액", "경과", "전기", "문서"]
    for i in range(min(max_scan, len(df_raw))):
        row_vals = df_raw.iloc[i].astype(str).str.upper()
        hits = sum(any(kw.upper() in val for kw in keywords) for val in row_vals)
        if hits >= 2:
            return i
    return 0


def load_file(file_obj, sheet_name: str | None = "원장") -> pd.DataFrame:
    """엑셀/CSV 파일을 로드한다. sheet_name 지정 시 해당 시트를 우선 로드."""
    filename = file_obj.name
    file_bytes = file_obj.read()

    ext = filename.lower().rsplit(".", 1)[-1]
    if ext not in ("xlsx", "xls", "csv"):
        raise ValueError(f"지원하지 않는 파일 형식: .{ext} (xlsx / xls / csv 만 허용)")

    # First pass — no header
    if ext == "csv":
        encoding = detect_encoding(file_bytes)
        try:
            raw = pd.read_csv(io.BytesIO(file_bytes), encoding=encoding, header=None, dtype=str)
        except Exception:
            raw = pd.read_csv(io.BytesIO(file_bytes), encoding="utf-8", header=None, dtype=str)
    else:
        excel_kwargs: dict = {"header": None, "dtype": str}
        if sheet_name:
            excel_kwargs["sheet_name"] = sheet_name
        try:
            raw = pd.read_excel(io.BytesIO(file_bytes), **excel_kwargs)
        except Exception:
            # 지정 시트 없으면 첫 번째 시트로 폴백
            raw = pd.read_excel(io.BytesIO(file_bytes), header=None, dtype=str)

    header_row = find_header_row(raw)

    # Second pass — with correct header
    if ext == "csv":
        encoding = detect_encoding(file_bytes)
        try:
            df = pd.read_csv(io.BytesIO(file_bytes), encoding=encoding, skiprows=header_row)
        except Exception:
            df = pd.read_csv(io.BytesIO(file_bytes), encoding="utf-8", skiprows=header_row)
    else:
        excel_kwargs2: dict = {"skiprows": header_row}
        if sheet_name:
            excel_kwargs2["sheet_name"] = sheet_name
        try:
            df = pd.read_excel(io.BytesIO(file_bytes), **excel_kwargs2)
        except Exception:
            df = pd.read_excel(io.BytesIO(file_bytes), skiprows=header_row)

    df = df.dropna(how="all").drop_duplicates().reset_index(drop=True)
    return df
