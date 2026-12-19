from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from fastmcp import FastMCP

BASE_DIR = Path("./data").resolve()
BASE_DIR.mkdir(parents=True, exist_ok=True)

mcp = FastMCP("Excel Tools")

def _safe_path(filename: str) -> Path:
    target = (BASE_DIR / filename).resolve()
    if not target.is_relative_to(BASE_DIR) or target.suffix.lower() != ".xlsx":
        raise ValueError("Only .xlsx files inside ./data are allowed.")
    return target

@mcp.tool
def list_sheets(filename: str) -> list[str]:
    """List worksheet names in an Excel (.xlsx) workbook."""
    wb = load_workbook(_safe_path(filename), read_only=True)
    try:
        return wb.sheetnames
    finally:
        wb.close()

@mcp.tool
def preview_sheet(filename: str, sheet_name: str, max_rows: int = 25) -> dict:
    """Return columns, row count, and sample rows from a worksheet."""
    df = pd.read_excel(_safe_path(filename), sheet_name=sheet_name)
    return {
        "rows": int(len(df)),
        "columns": list(df.columns),
        "sample": df.head(max_rows).to_dict(orient="records"),
    }

@mcp.tool
def append_rows(filename: str, sheet_name: str, rows: list[list]) -> str:
    """Append rows to an existing worksheet and save."""
    path = _safe_path(filename)
    wb = load_workbook(path)
    ws = wb[sheet_name]
    for row in rows:
        ws.append(row)
    wb.save(path)
    wb.close()
    return f"Appended {len(rows)} row(s) to {sheet_name}."

if __name__ == "__main__":
    mcp.run()  # stdio transport by default
