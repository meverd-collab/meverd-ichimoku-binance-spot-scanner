# MEVERD Nobitex Spot Full-Universe Scan

Independent, read-only Nobitex Spot scanner using the shared Ichimoku analysis engine.

## Official public API

- Market universe and status: `GET https://apiv2.nobitex.ir/market/stats`
- Daily OHLC: `GET https://apiv2.nobitex.ir/market/udf/history`
- No API token, private/account endpoint, or order placement is used.

The market stats response is a mapping such as `btc-rls`; the legacy RLS quote maps to the chart symbol suffix `IRT` (for example `BTCIRT`). Only pairs explicitly marked `isClosed=false` are scanned. Closed or missing-status pairs are listed in the workbook but excluded from scanning.

## History and analysis rules

- Nobitex documents a maximum of 500 OHLC rows per page; the adapter paginates sequentially and merges/deduplicates by timestamp.
- Requests up to 2,000 closed daily candles plus the current forming daily candle.
- Only closed candles count toward the 200-bar minimum.
- The current forming candle is used only as next-bar OPEN reference.
- Shared Ichimoku engine settings match the Tabdeal/Wallex scanner: 40% win-rate filter, last 100 closed outcomes, two-closed-bar freshness.
- Each quote pair is analyzed separately.

## Workflow

[ N obitex Spot Full-Universe Scan ](../../actions/workflows/nobitex-spot-full-universe.yml)

Pull requests run offline adapter tests only. Manual workflow dispatch defaults to `offline`; choose `live` only for a public read-only full-universe scan.

The live workflow creates an Excel artifact with Summary, Exchange_Market_List, Scan_Diagnostics, All_Category_Stats, Recent_Signals, Qualified_Signals, and Signal_Details sheets. Artifacts are retained for 14 days.
