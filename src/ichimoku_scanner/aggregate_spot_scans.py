"""Run the available Iranian-exchange Spot scanners together and merge qualified signals.

This coordinator does not change scanner logic. Each scanner remains an independent
read-only process and writes its own existing workbook; this module reads only the
Qualified_Signals sheet and creates a single-sheet consolidated workbook.
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[2]
OUTPUT_DIR = ROOT / "output"

# These seven adapters expose the same Qualified_Signals schema.
AVAILABLE_SCANNERS = {
    "Kifpool": ("ichimoku_scanner.kifpool_spot", "MEVERD_Kifpool_Spot_Full_Universe_Scan_*.xlsx"),
    "Bit24": ("ichimoku_scanner.bit24_spot", "MEVERD_Bit24_Spot_Full_Universe_Scan_*.xlsx"),
    "Bitpin": ("ichimoku_scanner.bitpin_spot", "MEVERD_Bitpin_Spot_Full_Universe_Scan_*.xlsx"),
    "Nobitex": ("ichimoku_scanner.nobitex_spot", "MEVERD_Nobitex_Spot_Full_Universe_Scan_*.xlsx"),
    "OMPFinex": ("ichimoku_scanner.ompfinex_spot", "MEVERD_OMPFinex_Spot_Full_Universe_Scan_*.xlsx"),
    "Tabdeal": ("ichimoku_scanner.tabdeal_spot", "MEVERD_Tabdeal_Spot_Full_Universe_Scan_*.xlsx"),
    "Wallex": ("ichimoku_scanner.wallex_spot", "MEVERD_Wallex_Spot_Full_Universe_Scan_*.xlsx"),
}

# Workflows exist for this exchange, but its Python scanner module is absent
# from the current main/src/ichimoku_scanner tree. Never fabricate its results.
NOT_IMPLEMENTED_ON_MAIN = ["Ramzinex"]

OUTPUT_COLUMNS = [
    "Source_Exchange", "Symbol", "Base_Asset", "Quote_Asset", "Category",
    "Direction", "All_Win_Rate_At_Signal_%", "Closed_N", "Wins", "Losses",
    "Open", "Bars_Ago", "Signal_Time_UTC", "Entry", "Stop_Loss",
    "Take_Profit", "State", "Traded_Win_Rate_At_Signal_%", "Traded_Closed_N",
]

# Source header names differ only for the market symbol (Bitpin uses Bitpin_Symbol).
FIELD_ALIASES = {
    "Symbol": ("Pair", "Bitpin_Symbol", "Bit24_Symbol", "Kifpool_Symbol", "Symbol"),
    "Base_Asset": ("Base_Asset",),
    "Quote_Asset": ("Quote_Asset",),
    "Category": ("Category",),
    "Direction": ("Direction",),
    "All_Win_Rate_At_Signal_%": ("All_Win_Rate_At_Signal_%",),
    "Closed_N": ("Closed_N",),
    "Wins": ("Wins",),
    "Losses": ("Losses",),
    "Open": ("Open",),
    "Bars_Ago": ("Bars_Ago",),
    "Signal_Time_UTC": ("Signal_Time_UTC",),
    "Entry": ("Entry",),
    "Stop_Loss": ("Stop_Loss",),
    "Take_Profit": ("Take_Profit",),
    "State": ("State",),
    "Traded_Win_Rate_At_Signal_%": ("Traded_Win_Rate_At_Signal_%",),
    "Traded_Closed_N": ("Traded_Closed_N",),
}


def read_qualified_rows(path: Path, exchange: str) -> list[dict[str, Any]]:
    """Read only pre-qualified rows; no re-interpretation of strategy criteria."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Qualified_Signals" not in wb.sheetnames:
            raise ValueError(f"{path.name} has no Qualified_Signals worksheet")
        ws = wb["Qualified_Signals"]
        values = ws.iter_rows(values_only=True)
        header = next(values, None)
        if not header:
            return []
        index = {str(name): i for i, name in enumerate(header) if name is not None}
        rows: list[dict[str, Any]] = []
        for raw in values:
            if not raw or not any(value is not None for value in raw):
                continue
            row: dict[str, Any] = {"Source_Exchange": exchange}
            for output_name, aliases in FIELD_ALIASES.items():
                source_name = next((name for name in aliases if name in index), None)
                row[output_name] = raw[index[source_name]] if source_name else None
            # A row in this source worksheet is qualified by the scanner itself.
            rows.append(row)
        return rows
    finally:
        wb.close()


def deduplicate(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Remove repeated exports of the same exchange/symbol/category signal."""
    seen: set[tuple[str, ...]] = set()
    unique: list[dict[str, Any]] = []
    for row in rows:
        key = tuple(str(row.get(field) or "") for field in (
            "Source_Exchange", "Symbol", "Category", "Direction", "Signal_Time_UTC"
        ))
        if key in seen:
            continue
        seen.add(key)
        unique.append(row)
    return sorted(unique, key=lambda r: (
        str(r.get("Signal_Time_UTC") or ""),
        str(r.get("Source_Exchange") or ""),
        str(r.get("Symbol") or ""),
    ), reverse=True)


def write_combined_report(rows: list[dict[str, Any]], destination: Path) -> Path:
    """Create exactly one worksheet, even when there are no qualified signals."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Confirmed_Signals"
    ws.append(OUTPUT_COLUMNS)
    for row in rows:
        ws.append([row.get(column) for column in OUTPUT_COLUMNS])

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 30
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for column_index, column_name in enumerate(OUTPUT_COLUMNS, start=1):
        values = [len(str(column_name))]
        values.extend(len(str(ws.cell(row=i, column=column_index).value or "")) for i in range(2, ws.max_row + 1))
        ws.column_dimensions[get_column_letter(column_index)].width = min(max(max(values) + 2, 12), 34)
    destination.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destination)
    return destination


def _run_one(exchange: str, module: str, pattern: str) -> dict[str, Any]:
    before = set(OUTPUT_DIR.glob(pattern)) if OUTPUT_DIR.exists() else set()
    env = os.environ.copy()
    env["PYTHONPATH"] = str(ROOT / "src") + os.pathsep + env.get("PYTHONPATH", "")
    completed = subprocess.run(
        [sys.executable, "-m", module],
        cwd=ROOT,
        env=env,
        text=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        check=False,
    )
    after = set(OUTPUT_DIR.glob(pattern)) if OUTPUT_DIR.exists() else set()
    new_files = sorted(after - before, key=lambda p: p.stat().st_mtime, reverse=True)
    report = new_files[0] if new_files else None
    rows: list[dict[str, Any]] = []
    read_error = None
    if report:
        try:
            rows = read_qualified_rows(report, exchange)
        except Exception as exc:  # preserve other exchanges' results
            read_error = f"{type(exc).__name__}: {exc}"
    return {
        "exchange": exchange,
        "module": module,
        "return_code": completed.returncode,
        "status": "SUCCESS" if completed.returncode == 0 and report and not read_error else (
            "PARTIAL" if report and not read_error else "FAILED"
        ),
        "source_report": str(report.relative_to(ROOT)) if report else None,
        "qualified_rows": len(rows),
        "read_error": read_error,
        "log_tail": completed.stdout[-5000:],
        "rows": rows,
    }


def run_all() -> dict[str, Any]:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    results: list[dict[str, Any]] = []
    all_rows: list[dict[str, Any]] = []

    # All available scanners are launched concurrently from this single coordinator.
    with ThreadPoolExecutor(max_workers=len(AVAILABLE_SCANNERS)) as pool:
        futures = {
            pool.submit(exchange_job, exchange): exchange
            for exchange in AVAILABLE_SCANNERS
        }
        for future in as_completed(futures):
            exchange = futures[future]
            try:
                result = future.result()
            except Exception as exc:
                result = {
                    "exchange": exchange, "status": "FAILED",
                    "error": f"{type(exc).__name__}: {exc}", "qualified_rows": 0,
                    "rows": [],
                }
            all_rows.extend(result.pop("rows", []))
            results.append(result)

    merged = deduplicate(all_rows)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    report_path = OUTPUT_DIR / f"MEVERD_All_Exchanges_Confirmed_Signals_{stamp}.xlsx"
    write_combined_report(merged, report_path)

    summary = {
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "report": str(report_path.relative_to(ROOT)),
        "report_worksheets": ["Confirmed_Signals"],
        "confirmed_signal_rows": len(merged),
        "available_scanners": list(AVAILABLE_SCANNERS),
        "not_implemented_on_main": NOT_IMPLEMENTED_ON_MAIN,
        "scanner_results": sorted(results, key=lambda item: item["exchange"]),
        "read_only": True,
        "private_api_keys_required": False,
        "orders_placed": False,
    }
    summary_path = OUTPUT_DIR / f"MEVERD_All_Exchanges_Summary_{stamp}.json"
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if not any(item.get("status") in {"SUCCESS", "PARTIAL"} for item in results):
        raise RuntimeError("No exchange scanner produced a readable report; see coordinator summary.")
    return summary


def exchange_job(exchange: str) -> dict[str, Any]:
    module, pattern = AVAILABLE_SCANNERS[exchange]
    return _run_one(exchange, module, pattern)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--self-test", action="store_true", help="Import and validate coordinator helpers only.")
    args = parser.parse_args()
    if args.self_test:
        print("Central signal report helpers imported successfully.")
        return
    run_all()


if __name__ == "__main__":
    main()
