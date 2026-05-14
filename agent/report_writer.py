import io
import pandas as pd


def write_report(results: list[dict]) -> bytes:
    df = pd.DataFrame(results) if results else pd.DataFrame(
        columns=["담당자명", "이메일", "발송상태", "실패사유", "발송시각"]
    )
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="발송결과", index=False)
    return buf.getvalue()
