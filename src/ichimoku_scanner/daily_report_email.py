"""Collect daily scanner artifacts, build a partial-or-complete workbook, and email it via Gmail."""
from __future__ import annotations

import json
import os
import smtplib
import sys
import zipfile
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any

import requests

from ichimoku_scanner.aggregate_spot_scans import (
    OUTPUT_COLUMNS,
    deduplicate,
    read_qualified_rows,
    write_combined_report,
)

API = "https://api.github.com"
REPO = os.getenv("GITHUB_REPOSITORY", "")
TOKEN = os.getenv("GITHUB_TOKEN", "")
HEADERS = {
    "Authorization": f"Bearer {TOKEN}",
    "Accept": "application/vnd.github+json",
    "X-GitHub-Api-Version": "2022-11-28",
}
OUT = Path("output")
SCANNERS = {
    "Bit24": ("bit24-spot-full-universe.yml", "MEVERD Bit24 Spot Full-Universe Production Scan", "meverd-bit24-spot-full-universe"),
    "Bitpin": ("bitpin-spot-full-universe.yml", "MEVERD Bitpin Spot Full-Universe Production Scan", "meverd-bitpin-spot-full-universe"),
    "Nobitex": ("nobitex-spot-full-universe.yml", "MEVERD Nobitex Spot Full-Universe Scan", "meverd-nobitex-spot-full-universe"),
    "OMPFinex": ("ompfinex-spot-full-universe.yml", "MEVERD OMPFinex Spot Full-Universe Scan", "meverd-ompfinex-spot-full-universe"),
    "Tabdeal": ("tabdeal-spot-full-universe.yml", "MEVERD Tabdeal Spot Full-Universe Scan", "meverd-tabdeal-spot-full-universe"),
    "Wallex": ("wallex-spot-full-universe.yml", "MEVERD Wallex Spot Full-Universe Scan", "meverd-wallex-spot-full-universe"),
}
NOT_INCLUDED = {
    "Kifpool": "فعلاً به درخواست کاربر از اسکن روزانه خارج شده است.",
    "Ramzinex": "اسکنر آن در شاخه main پیاده‌سازی نشده است.",
}


def api_get(path: str) -> dict[str, Any]:
    response = requests.get(f"{API}{path}", headers=HEADERS, timeout=30)
    response.raise_for_status()
    return response.json()


def scanner_run(workflow_file: str, day_start: datetime) -> dict[str, Any] | None:
    data = api_get(
        f"/repos/{REPO}/actions/workflows/{workflow_file}/runs"
        "?branch=main&event=workflow_dispatch&per_page=30"
    )
    candidates = [
        run for run in data.get("workflow_runs", [])
        if run.get("head_branch") == "main"
        and datetime.fromisoformat(run["created_at"].replace("Z", "+00:00")) >= day_start
    ]
    if not candidates:
        return None
    return max(candidates, key=lambda run: run["created_at"])


def download_qualified_rows(run: dict[str, Any], artifact_prefix: str, exchange: str, temp: Path) -> tuple[list[dict[str, Any]], str | None]:
    artifacts = api_get(f"/repos/{REPO}/actions/runs/{run['id']}/artifacts").get("artifacts", [])
    matches = [
        item for item in artifacts
        if item.get("name") == artifact_prefix and not item.get("expired")
    ]
    if not matches:
        return [], "No unexpired workbook artifact was uploaded."
    artifact = max(matches, key=lambda item: item.get("created_at", ""))
    response = requests.get(artifact["archive_download_url"], headers=HEADERS, timeout=90)
    response.raise_for_status()
    with zipfile.ZipFile(BytesIO(response.content)) as archive:
        archive.extractall(temp)
    workbooks = sorted(temp.rglob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
    if not workbooks:
        return [], "Artifact ZIP contained no Excel workbook."
    try:
        return read_qualified_rows(workbooks[0], exchange), None
    except Exception as exc:
        return [], f"{type(exc).__name__}: {exc}"


def already_sent(day: str) -> bool:
    data = api_get(f"/repos/{REPO}/actions/artifacts?per_page=100")
    marker = f"meverd-daily-report-sent-{day}"
    return any(item.get("name") == marker and not item.get("expired") for item in data.get("artifacts", []))


def add_status_sheet(path: Path, statuses: list[dict[str, Any]], generated_at: str, is_partial: bool) -> None:
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = load_workbook(path)
    ws = wb.create_sheet("Scanner_Status")
    ws.append(["Exchange", "Status", "Workflow_Run_ID", "Conclusion", "Qualified_Signals", "Details"])
    for item in statuses:
        ws.append([
            item["exchange"], item["status"], item.get("run_id"), item.get("conclusion"),
            item.get("qualified_rows", 0), item.get("details", ""),
        ])
    ws.append([])
    ws.append(["Generated_At_UTC", generated_at])
    ws.append(["Report_Type", "PARTIAL" if is_partial else "COMPLETE"])
    ws.append(["Not_Included", "Kifpool - temporarily paused by user request; Ramzinex - scanner module is not implemented on main"])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{max(1, len(statuses) + 1)}"
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for col in range(1, 7):
        width = max(len(str(ws.cell(row=r, column=col).value or "")) for r in range(1, ws.max_row + 1))
        ws.column_dimensions[get_column_letter(col)].width = min(max(width + 2, 14), 60)
    wb.save(path)


def send_email(path: Path, summary_path: Path, day: str, partial: bool, counts: dict[str, int]) -> None:
    sender = os.environ["GMAIL_USERNAME"]
    password = os.environ["GMAIL_APP_PASSWORD"]
    recipient = os.environ["REPORT_EMAIL_TO"]

    message = EmailMessage()
    kind = "گزارش ناقص با وضعیت اسکنرها" if partial else "گزارش کامل"
    message["Subject"] = f"MEVERD | {kind} روزانه | {day}"
    message["From"] = sender
    message["To"] = recipient
    message.set_content(
        f"گزارش روزانه اسکنرهای Spot آماده است.\n"
        f"نوع گزارش: {'PARTIAL' if partial else 'COMPLETE'}\n"
        f"تعداد سیگنال‌های تأییدشده: {counts['signals']}\n"
        f"اسکنرهای موفق/دارای خروجی: {counts['ready']} از 6\n"
        f"اسکنرهای ناقص/ناموفق: {counts['incomplete']}\n"
        f"Kifpool فعلاً به درخواست کاربر از اسکن روزانه خارج است.\\n"
        f"Ramzinex نیز در این گزارش نیست؛ ماژول آن در main پیاده‌سازی نشده است.\\n"
        f"جزئیات وضعیت هر صرافی در شیت Scanner_Status فایل Excel آمده است."
    )
    for file_path, maintype, subtype in (
        (path, "application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
        (summary_path, "application", "json"),
    ):
        message.add_attachment(file_path.read_bytes(), maintype=maintype, subtype=subtype, filename=file_path.name)

    with smtplib.SMTP("smtp.gmail.com", 587, timeout=45) as smtp:
        smtp.ehlo()
        smtp.starttls()
        smtp.ehlo()
        smtp.login(sender, password)
        smtp.send_message(message)


def main() -> int:
    if not REPO or not TOKEN:
        raise RuntimeError("GITHUB_REPOSITORY and GITHUB_TOKEN are required.")
    now = datetime.now(timezone.utc)
    day = now.strftime("%Y%m%d")
    day_start = now.replace(hour=0, minute=30, second=0, microsecond=0)
    deadline = now.replace(hour=3, minute=0, second=0, microsecond=0)
    event = os.getenv("GITHUB_EVENT_NAME", "")
    is_deadline_check = now >= deadline

    # Ignore completion events before 02:00 UTC. The scheduled 02:00 check is
    # the first collection point; later workflow_run events re-check completion.
    if event == "workflow_run" and now < now.replace(hour=2, minute=0, second=0, microsecond=0):
        print("Scanner completed before 02:00 UTC; waiting for the scheduled collection window.")
        return 0

    if already_sent(day):
        print(f"A report for {day} has already been emailed; skipping duplicate delivery.")
        return 0

    all_done = True
    statuses: list[dict[str, Any]] = []
    rows: list[dict[str, Any]] = []

    with TemporaryDirectory(prefix="meverd-daily-") as directory:
        root = Path(directory)
        for exchange, (workflow_file, _workflow_name, artifact_prefix) in SCANNERS.items():
            try:
                run = scanner_run(workflow_file, day_start)
                if run is None:
                    all_done = False
                    statuses.append({"exchange": exchange, "status": "NOT_DISPATCHED", "qualified_rows": 0,
                                     "details": "No workflow_dispatch run found after 00:30 UTC."})
                    continue

                status = run.get("status", "unknown")
                if status != "completed":
                    all_done = False
                    statuses.append({"exchange": exchange, "status": "IN_PROGRESS", "run_id": run["id"],
                                     "conclusion": run.get("conclusion"), "qualified_rows": 0,
                                     "details": f"GitHub Actions status: {status}"})
                    continue

                run_dir = root / exchange
                run_dir.mkdir(parents=True, exist_ok=True)
                qualified, error = download_qualified_rows(run, artifact_prefix, exchange, run_dir)
                rows.extend(qualified)
                conclusion = run.get("conclusion")
                if error:
                    result_status = "NO_ARTIFACT" if "artifact" in error.lower() else "READ_ERROR"
                elif conclusion == "success":
                    result_status = "SUCCESS"
                else:
                    result_status = "PARTIAL"
                statuses.append({
                    "exchange": exchange, "status": result_status, "run_id": run["id"],
                    "conclusion": conclusion, "qualified_rows": len(qualified),
                    "details": error or f"Workflow conclusion: {conclusion}",
                })
            except Exception as exc:
                all_done = False
                statuses.append({"exchange": exchange, "status": "COLLECTION_ERROR", "qualified_rows": 0,
                                 "details": f"{type(exc).__name__}: {exc}"})

    if not all_done and not is_deadline_check:
        print("At least one scanner is still running, missing, or not yet readable. No email sent; completion events will retry.")
        print(json.dumps(statuses, ensure_ascii=False, indent=2))
        return 0

    partial = (not all_done) or any(item.get("status") != "SUCCESS" for item in statuses)
    merged = deduplicate(rows)
    OUT.mkdir(exist_ok=True)
    stamp = now.strftime("%Y%m%d_%H%M%S")
    report_path = OUT / f"MEVERD_Daily_Confirmed_Signals_{stamp}.xlsx"
    summary_path = OUT / f"MEVERD_Daily_Scan_Summary_{stamp}.json"
    write_combined_report(merged, report_path)
    add_status_sheet(report_path, statuses, now.isoformat(), partial)

    summary = {
        "generated_at_utc": now.isoformat(),
        "report_type": "PARTIAL" if partial else "COMPLETE",
        "confirmed_signal_rows": len(merged),
        "scanner_status": statuses,
        "not_included": NOT_INCLUDED,
        "read_only": True,
        "orders_placed": False,
    }
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    counts = {
        "signals": len(merged),
        "ready": sum(1 for item in statuses if item["status"] in {"SUCCESS", "PARTIAL"}),
        "incomplete": sum(1 for item in statuses if item["status"] not in {"SUCCESS", "PARTIAL"}),
    }
    send_email(report_path, summary_path, day, partial, counts)
    Path("daily-report-sent.flag").write_text(f"sent {now.isoformat()}\n", encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
