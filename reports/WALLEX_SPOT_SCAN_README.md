# MEVERD Wallex Spot Full-Universe Scan

A separate, read-only adapter for Wallex Spot, following the full-universe reporting pattern used by the Tabdeal adapter.

## Official public API

- Markets: \`GET https://api.wallex.ir/v1/markets\`
- Daily candles: \`GET https://api.wallex.ir/v1/udf/history?symbol=...&resolution=1D&from=...&to=...\`
- No API key, private endpoint, account access, or order placement is used.

The official API reference documents the markets response as \`result.symbols\` (a symbol-keyed mapping) and UDF OHLC arrays \`t/o/h/l/c/v\`. The daily resolution is \`1D\`.

## Data rules

- Every market returned by the public \`/v1/markets\` endpoint is considered an API-listed market unless an explicit status field marks it suspended/disabled.
- The official documented market schema does not define a universal active/status field. Therefore, the report does not overstate all API-listed markets as independently verified tradable markets; it records status as \`LISTED_STATUS_NOT_EXPOSED\` when absent.
- 2,000 closed daily candles are requested; 200 closed daily candles are the minimum to enter the scanner.
- The current forming daily candle is required as the next-candle OPEN reference and is not counted as closed history.
- 200–202 closed bars are recorded as warm-up only by the shared analysis engine.
- Each quote pair is scanned separately.

## Run

GitHub Actions workflow: [Wallex Spot Full-Universe Scan](../../actions/workflows/wallex-spot-full-universe.yml)

Run workflow manually and choose:
- \`offline\`: adapter unit tests only (default).
- \`live\`: public GET requests for the full listed market universe and Excel report generation.

The workflow has no push or pull-request trigger, preventing automatic live scans and unintended usage.

## Report

The live run creates an Excel artifact with Summary, Exchange_Market_List, Scan_Diagnostics, All_Category_Stats, Recent_Signals, Qualified_Signals, and Signal_Details sheets.
