# MEVERD OMPFinex Spot Full-Universe Scanner

Independent, public-data-only daily Ichimoku scanner for OMPFinex Spot markets.

## Data sources

- Market universe: `GET https://api.ompfinex.com/v2/market`
- Daily candles: `GET https://api.ompfinex.com/v2/udf/real/history`
- Market rows are included only when `status=LISTED`; when `isVisible` is present it must be `true`.
- Exchange symbols use `IRR` for Rial markets, while the chart feed uses `IRT` (for example, `BTCIRR` -> `BTCIRT`).
- The public OMPFinex chart feed's IRT candles are reported in Toman; OHLC values are multiplied by 10 before analysis so the workbook's IRT market prices are in Rial. USDT quote prices are not scaled.
- Candle timestamps are treated as UTC Unix seconds. Only closed daily candles count toward the minimum history. If the UDF endpoint omits the forming daily candle, the latest public market ticker price is used as an explicitly labelled live entry-price snapshot. This snapshot is not described as the daily candle open; if neither source provides a valid price, the pair remains unanalysed.

## Scan rules

- Up to 2,000 closed daily candles plus the current forming daily candle.
- Minimum 200 closed daily candles; the shared Ichimoku engine retains its warm-up rules.
- Shared engine unchanged: 28 signal categories, 40% minimum historical win-rate filter, 100-signal statistics window, freshness of 2 closed bars.
- Every listed IRT and USDT Spot pair is scanned independently.
- Excel diagnostics distinguish analyzed, warm-up, insufficient history, unavailable entry reference, API/data errors, and the source used for each entry reference.

## Safety and execution

- Public HTTP GET requests only.
- No API keys, account endpoints, balances, private endpoints, orders, or trading.
- Workflow is manual-only. Choose `offline` to run adapter tests; choose `live` to run the full read-only scan and upload the Excel workbook as a 14-day Actions artifact.
- No workflow is triggered automatically on push or pull request.

## Output workbook

`MEVERD_OMPFinex_Spot_Full_Universe_Scan_*.xlsx`

Sheets: Summary, Exchange_Market_List, Scan_Diagnostics, All_Category_Stats, Recent_Signals, Qualified_Signals, Signal_Details.
