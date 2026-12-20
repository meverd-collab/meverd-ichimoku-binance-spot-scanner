# Tabdeal Spot Full-Universe Scan — 2026-12-20

## Status

- Tabdeal Spot adapter integration: merged into `main` via PR #6.
- Runtime/report-generation fix and progress logging: merged into `main` via PR #7.
- Read-only live full-universe workflow run: **success**.
- This file is the durable summary record in the repository. The detailed Excel workbook remains attached to the GitHub Actions run artifact and is subject to artifact retention.

## Repository history

| Item | Value |
|---|---|
| PR #6 | https://github.com/meverd-collab/meverd-ichimoku-binance-spot-scanner/pull/6 |
| PR #6 merge commit | `680f76295acf575818f8a7599a98112aca3cd133` |
| PR #7 | https://github.com/meverd-collab/meverd-ichimoku-binance-spot-scanner/pull/7 |
| PR #7 head tested | `dc9d945bd6095f19851b0948ba8bdf6c025d0b66` |
| PR #7 merge commit | `0eefd39f7c4d0fb86b33ee9fa69986653829cb00` |
| Workflow run | https://github.com/meverd-collab/meverd-ichimoku-binance-spot-scanner/actions/runs/50660738270 |
| Workflow run ID | `50660738270` |
| Run source branch | `fix/tabdeal-scan-input-load-progress` |
| Run source commit | `dc9d945bd6095f19851b0948ba8bdf6c025d0b66` |
| Run completion | 2026-12-20; job and artifact upload succeeded |

## Live scan configuration

- Exchange: Tabdeal Spot
- Market list endpoint: `https://api1.tabdeal.org/r/api/v1/exchangeInfo`
- Server-time endpoint: `https://api1.tabdeal.org/r/api/v1/time`
- Historical chart endpoint: `https://api-web.tabdeal.org/r/plots/history/`
- Timeframe: `1d`
- Target history: 2,000 closed daily candles
- Minimum history for analysis: 200 closed daily candles
- Market eligibility: `status == TRADING` and `isSpotTradingAllowed == true`
- Existing comparison universe: `data/input/symbols_607.txt` (606 unique base assets)
- Every active pair is treated as a separate instrument; e.g. the same base asset with IRT and USDT quotes is scanned as two pairs.

## Verified results from the Excel report

| Metric | Result |
|---|---:|
| Exchange markets returned | 1,021 |
| Active Spot pairs | 1,021 |
| Unique base assets in active markets | 513 |
| Unique assets in existing input list | 606 |
| Existing-list assets found in active Tabdeal markets | 511 |
| Existing-list assets without an active Tabdeal market | 95 |
| Active pairs matching the existing input list | 1,018 |
| Pairs analyzed with sufficient history and current bar | 999 |
| Pairs below 200 closed daily candles | 22 |
| Pairs without current daily bar | 0 |
| Data/API errors | 0 |
| Pairs not analyzed | 0 |
| Historical signal events | 188,864 |
| Qualified signal rows under current filters | 20 |
| Signal categories | 28 |

Additional scan settings in the workbook: win-rate filter 40%; signal freshness threshold 2 closed daily bars.

## Interpretation and limitations

- 1,021 is the number of active trading pairs, not the number of unique coins. There are 513 unique base assets.
- 999 pairs passed the configured minimum-history gate and were analyzed. The remaining 22 pairs had fewer than 200 closed daily candles.
- The 20 qualified rows are signal candidates under the current filters; they are not proof of profitability and are not trade recommendations.
- This run validates public market-data access and scan/report generation. It does not validate live execution, order placement, account access, or future returns.
- The scanner used public GET requests only. No API keys, private endpoints, account access, or orders were used.

## Detailed workbook

The run uploaded the Excel workbook as the artifact named `meverd-tabdeal-spot-full-universe` in the workflow run above. GitHub Actions artifact retention was configured for 14 days; the artifact should be treated as temporary, while this Markdown summary remains in the main-branch Git history.
