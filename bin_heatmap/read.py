from __future__ import annotations
import pandas as pd
from pathlib import Path

ALLOWED_EXTS = {".xlsx", ".xls"}

class ExcelShapeError(ValueError):
    pass

def read_excel_12x8(path: str | Path) -> pd.DataFrame:
    p = Path(path)
    if p.suffix.lower() not in ALLOWED_EXTS:
        raise ValueError("엑셀 파일은 .xlsx 또는 .xls만 허용됩니다.")
    # 첫 시트 기준. 필요하면 sheet_name=... 인수로 확장
    df = pd.read_excel(p, engine="openpyxl")  # .xls도 openpyxl이 읽을 수 있음(권장 포맷은 .xlsx)
    

    
    return df