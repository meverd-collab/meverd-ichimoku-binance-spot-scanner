# MEVERD Ichimoku Binance Spot Scanner

Independent, read-only Binance Spot scanner implementing the signal engine from the supplied `Ichimoku_ST_Scanner_Trader_v10.mq5`.

## Implemented configuration

- Binance Spot public market data only; no API key, private endpoint, or order-placement code.
- Daily timeframe.
- Configurable daily history: the manual workflow accepts 200 to 2,000 closed daily candles, defaulting to 2,000. Binance's 1,000-candle API page limit is handled through pagination. At least 200 closed candles are required for coverage; signal evaluation begins at 203 closed candles because the unchanged EMA(200) warm-up requires it. The current forming candle is used only as the next-entry OPEN reference.
- Four selectable input universes: `Tabdil List`, `Kifpool List`, `Tabdil Leverag100`, and `Total List` (the combined symbol/exchange TSV). The latter contains the user-provided symbols associated with Tabdeal professional leveraged markets, but signal discovery still uses Binance Spot BASE/USDT market data. It does not query Tabdeal or verify leveraged-market availability.
- The scanner supports up to 1,500 normalized base assets per run and preserves input order if the list grows beyond that cap.
- 14 signal families / 28 directional categories, in the exact source priority order.
- EMA(100)/EMA(200) hard direction filter.
- Ichimoku 9/26/52 with displacement 26 and cloud gating; Supertrend ATR(10), factor 3.
- RSI(14), pullback and candle-pattern defaults carried over from the MQL5 source.
- One active historical trade at a time per symbol, shared across all 28 categories; category order controls priority.
- Entry at the next candle OPEN; stop = ATR(14) x 1.5; target = 2R.
- Closed-bar-only outcome resolution; if SL and TP are both touched in one candle, SL is counted first.
- WR_ALL filter: minimum 40%, based on the latest 100 closed signals per category. Minimum closed sample remains off (0).
- Excel signal history: `Qualified_Signals` (and the corresponding recent/statistics sheets) reports separate `All_Win_Rate_At_Signal_%` and `Traded_Win_Rate_At_Signal_%` values. These are point-in-time rates calculated only from outcomes fully resolved before that signal's next-candle entry; the candidate signal itself and outcomes that resolve later are excluded. The all-signals rate is used for qualification (minimum 40%); the traded rate is supplementary historical context.
- Freshness: latest two closed daily candles.
- Excel workbook sheets: Qualified_Signals, Recent_Signals, All_Symbol_Stats, Signal_Details, Symbol_Mapping, Run_Summary. Symbol-level candle coverage is included in the mapping and signal/statistics sheets: `Closed_Bars_Available`, `Closed_Bars_Used`, `Current_Bar_Available`, and `History_Capped_At_Requested_Limit`.

## Run locally

```bash
python -m pip install -r requirements.txt
PYTHONPATH=src python -m ichimoku_scanner.scanner --self-test
PYTHONPATH=src python -m ichimoku_scanner.scanner
```

The normal scanner command requests public Binance market data and writes timestamped and `latest` Excel workbooks under `output/`.

## GitHub Actions

The workflow is manual-dispatch only. It always runs the offline tests first. Choose `offline` for tests only, or explicitly choose `live` for a read-only Binance market-data scan. For live scans, select `Tabdil List`, `Kifpool List`, `Tabdil Leverag100`, or `Total List` and set `candle_limit` from 200 to 2,000 (default 2,000). No schedule or automatic trading exists.

Workflow: [Manual Binance Spot Scan](.github/workflows/manual-scan.yml)

## Important limitations

- `Tabdil Leverag100` is a symbol universe for Binance Spot signal discovery only. It is not proof that every listed asset is available for professional leveraged trading on Tabdeal. The signal's Binance Spot price path may differ from the Tabdeal contract's execution price, fees, funding/financing, and liquidation conditions.
- Historical results are gross price-path outcomes. Fees, spread, slippage, liquidity, funding (not applicable to Spot), and execution differences are not modeled.
- The candle-count fields report the closed bars returned within the selected 200-2,000-bar window, not the listing's lifetime candle count. `History_Capped_At_Requested_Limit=true` means the selected calculation window was fully available; it does not claim that the listing has no older market history. EMA values can differ from a MetaTrader run configured with a longer history because EMA seeding depends on available history.
- The Python port has been statically compared against the MQL5 source. Offline tests cover indicator calculations, signal-history boundaries, Binance candle classification and older-candle fallback, missing current candles, optional history-request failure, and Excel workbook sheet/column structure. Run the tests with the `--self-test` command shown above before any live scan.
- Symbols with 200–202 closed bars are recorded as `WARMUP_ONLY` with blank win rates, never a fabricated 0% win rate. Symbols below 200 closed bars are listed in `Symbol_Mapping` but excluded from signal statistics. If Binance does not return a currently forming daily candle, the symbol is marked `NO_CURRENT_BAR` and is not evaluated for new signals.
- No orders can be placed by this repository.


## Binance Spot market discovery

The scanner now discovers **all active Binance Spot quote pairs**, not only
BASE/USDT. For each input base asset it selects one deterministic market using
this quote preference: USDT, USDC, FDUSD, TUSD, USDP, DAI, USDE, USDS, BUSD, BTC, ETH, BNB, then
other quote assets alphabetically. The selected quote is recorded in
`Symbol_Mapping`. This avoids duplicate strategy rows for one asset while
allowing assets listed only against another quote to be scanned.

To diagnose the full input universe without downloading candle history or
placing orders, run:

```bash
python -m ichimoku_scanner.scanner --diagnose-markets
```

The diagnostic workbook contains:
- `Symbol_Diagnostics`: exact-base match, active-pair count, listed quotes,
  statuses, selected pair, and reason.
- `All_Active_Pairs`: every active Spot pair for every input base found.
- `Summary`: diagnosis totals and the quote-selection policy.

Input assets are no longer silently discarded because of exchange-label text,
and the exact asset code `USDT` is no longer accidentally normalized to an
empty symbol. Duplicate base assets across source exchanges are still scanned
once, with all source exchange labels retained. Alias suggestions are not
auto-applied; they require manual confirmation to avoid mapping one token to
another asset with a similar ticker.

In GitHub Actions, choose `scan_mode=diagnose` and `symbol_list=Total List`
for a read-only exchangeInfo diagnosis. This makes one public market-metadata
request and does not request candle history, require private API keys, or place
orders.


## CoinEx Spot market discovery (experimental)

A separate read-only CoinEx adapter is available without changing the Binance
signal engine. It first uses the official CoinEx API v2 public endpoint
`GET https://api.coinex.com/v2/spot/market` and the documented `base_ccy`,
`quote_ccy`, `market`, and `status` fields. A market is counted as active
only when its status is `online`; unknown statuses are not treated as active.
If v2 is unavailable, the adapter tries the public v1 `GET /market/info`
endpoint. Since v1 does not expose an online/offline status, those listings
are reported as `MARKET_STATUS_UNCONFIRMED`, never as confirmed active markets.
If both public endpoints fail, the workbook records `API_UNAVAILABLE` for
each input asset rather than incorrectly marking assets as absent.

Run locally:

```bash
PYTHONPATH=src python -m ichimoku_scanner.coinex
```

In GitHub Actions, choose `scan_mode=coinex-diagnose` and select the same
source universe, including `Total List`. The Excel report has the same
three-sheet structure as Binance diagnostics: `Summary`,
`Symbol_Diagnostics`, and `All_Active_Pairs`. CoinEx quote-pair selection
uses the same deterministic quote priority as the Binance adapter.

This experimental stage only downloads public market metadata. It does not
download candles, evaluate Ichimoku signals, access account data, require API
keys, or place orders. CoinEx support for candle history and a full signal
scan is a later stage, contingent on passing market-discovery validation.
The GitHub Actions workflow is manually dispatched; the feature branch does
not trigger automatic repeated scans on every push.
