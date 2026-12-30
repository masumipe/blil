"""BLIL MCP server — read-only tools over the BLIL budget/recovery workbook data.

Runs on stdio for Hermes Agent and exposes tools against the workbooks in
D:/blil (budget 2027-2031, monthly recovery, cashflow, case data).

Tools
-----
blil_ping            health check
blil_list_files      list BLIL data files (name/size/mtime)
blil_budget_overview sheet names + Summary sheet of the budget workbook
blil_read_sheet      read rows from any .xlsx/.xlsm/.xlsb workbook under D:/blil
blil_recovery_latest read the newest Monthly_Recovery_* workbook

Environment
-----------
BLIL_ROOT   data root directory (default: D:/blil)

Run standalone (stdio):
    uv run --with mcp --with openpyxl --with pyxlsb python D:/blil/blil_mcp_server.py
"""
from __future__ import annotations

import os
from datetime import datetime
from pathlib import Path
from typing import Any

from mcp.server.mcpserver import MCPServer

BLIL_ROOT = Path(os.environ.get("BLIL_ROOT", "D:/blil"))

server = MCPServer(
    name="blil-data",
    version="0.1.0",
    instructions=(
        "BLIL budget & recovery data connector. Read-only tools over the "
        "workbooks in D:/blil: five-year budget (FY2027-FY2031), "
        "monthly account-wise recovery, cashflow (.xlsx), "
        "loan book and case data. Input files live under Input_Files/ and generated outputs under "
        "Generated_Outputs/. All file paths are resolved inside the BLIL data root; only existing files can be read."
    ),
)


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def _resolve(rel: str) -> Path:
    """Resolve a user-supplied filename inside BLIL_ROOT (no traversal)."""
    p = (BLIL_ROOT / rel).resolve()
    root = BLIL_ROOT.resolve()
    if not str(p).startswith(str(root)):
        raise ValueError(f"path escapes BLIL root: {rel}")
    if not p.is_file():
        raise FileNotFoundError(f"not found: {rel}")
    return p


def _cell(v: Any) -> Any:
    if v is None or isinstance(v, (int, float, str, bool)):
        return v
    if isinstance(v, datetime):
        return v.isoformat(sep=" ", timespec="seconds")
    return str(v)


def _rows_xlsx(path: Path, sheet: str, max_rows: int) -> dict[str, Any]:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        name = sheet if sheet and sheet in wb.sheetnames else wb.sheetnames[0]
        ws = wb[name]
        rows: list[list[Any]] = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i >= max_rows:
                rows.append(["... truncated ..."])
                break
            rows.append([_cell(c) for c in row])
        return {
            "file": path.name,
            "sheet": name,
            "all_sheets": wb.sheetnames,
            "rows": rows,
            "row_count": len(rows),
        }
    finally:
        wb.close()


def _rows_xlsb(path: Path, sheet: str, max_rows: int) -> dict[str, Any]:
    from pyxlsb import open_workbook

    with open_workbook(path) as wb:
        names = wb.sheets
        name = sheet if sheet and sheet in names else (names[0] if names else "")
        rows: list[list[Any]] = []
        if name:
            with wb.get_sheet(name) as sh:
                for i, row in enumerate(sh.rows()):
                    if i >= max_rows:
                        rows.append(["... truncated ..."])
                        break
                    rows.append([_cell(c.v) for c in row])
        return {
            "file": path.name,
            "sheet": name,
            "all_sheets": names,
            "rows": rows,
            "row_count": len(rows),
        }


def _read(path: Path, sheet: str, max_rows: int) -> dict[str, Any]:
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        return _rows_xlsx(path, sheet, max_rows)
    if suffix == ".xlsb":
        return _rows_xlsb(path, sheet, max_rows)
    raise ValueError(f"unsupported workbook type: {suffix} (use .xlsx/.xlsm/.xlsb)")


def _file_info(p: Path) -> dict[str, Any]:
    st = p.stat()
    return {
        "name": p.name,
        "size_kb": round(st.st_size / 1024, 1),
        "modified": datetime.fromtimestamp(st.st_mtime).isoformat(sep=" ", timespec="seconds"),
    }


# --------------------------------------------------------------------------- #
# Tools
# --------------------------------------------------------------------------- #
@server.tool()
async def blil_ping() -> dict[str, Any]:
    """BLIL-native health tool proving this MCP server is alive locally."""
    return {
        "status": "ok",
        "server": "blil-data",
        "version": "0.1.0",
        "root": str(BLIL_ROOT),
        "root_exists": BLIL_ROOT.is_dir(),
    }


@server.tool()
async def blil_list_files(pattern: str = "*") -> dict[str, Any]:
    """List files in the BLIL data root matching a glob pattern (default *).

    Returns name, size and last-modified time, newest first, max 100 entries.
    """
    matches = [p for p in BLIL_ROOT.glob(pattern) if p.is_file()]
    matches.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return {"pattern": pattern, "count": len(matches[:100]), "files": [_file_info(p) for p in matches[:100]]}


@server.tool()
async def blil_budget_overview() -> dict[str, Any]:
    """Overview of the five-year BLIL budget workbook.

    Returns every sheet name plus the first rows of the 'Summary' sheet.
    """
    path = _resolve("Generated_Outputs/BLIL_Budget_2027-2031.xlsx")
    data = _read(path, "Summary", 40)
    return data


@server.tool()
async def blil_read_sheet(file: str, sheet: str = "", max_rows: int = 60) -> dict[str, Any]:
    """Read rows from a workbook in the BLIL data root.

    ``file`` is a filename (or subpath) under D:/blil, e.g.
    'BLIL_Budget_2027-2031.xlsx' or 'Generated_Outputs/BLIL_CashFlow.xlsx'.
    ``sheet`` optional (defaults to the first sheet); ``max_rows`` capped
    at 500. Supports .xlsx/.xlsm/.xlsb.
    """
    max_rows = max(1, min(int(max_rows), 500))
    return _read(_resolve(file), sheet, max_rows)


@server.tool()
async def blil_recovery_latest(max_rows: int = 60) -> dict[str, Any]:
    """Read the newest Monthly_Recovery_* workbook (account-wise recovery data).

    Finds the most recently modified file matching 'Monthly_Recovery*' and
    returns its first rows.
    """
    max_rows = max(1, min(int(max_rows), 500))
    candidates = [
        p for p in BLIL_ROOT.glob("Input_Files/Monthly_Recovery*")
        if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm", ".xlsb")
    ]
    if not candidates:
        raise FileNotFoundError("no Monthly_Recovery_* workbook found in BLIL root")
    path = max(candidates, key=lambda p: p.stat().st_mtime)
    data = _read(path, "", max_rows)
    data["note"] = "newest Monthly_Recovery workbook by modified time"
    return data


if __name__ == "__main__":
    server.run(transport="stdio")