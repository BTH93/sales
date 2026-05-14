import pandas as pd


class ExceptionLogger:
    def __init__(self):
        self._records: list[dict] = []

    def log(self, exc_type: str, row_num: int, original_value: str, result: str):
        self._records.append({
            "예외유형": exc_type,
            "원본행번호": row_num,
            "원본값": str(original_value),
            "처리결과": result,
        })

    def extend(self, records: list[dict]):
        self._records.extend(records)

    def to_dataframe(self) -> pd.DataFrame:
        if not self._records:
            return pd.DataFrame(columns=["예외유형", "원본행번호", "원본값", "처리결과"])
        return pd.DataFrame(self._records)

    def count(self) -> int:
        return len(self._records)
