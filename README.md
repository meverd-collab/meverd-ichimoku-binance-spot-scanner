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

## Bitpin Spot full-universe production scanner

The Bitpin Spot adapter is implemented at `src/ichimoku_scanner/bitpin_spot.py`.
It reuses the shared `engine.analyze_symbol()` strategy engine without changing
the existing signal logic or the Binance/Tabdeal adapters.

- Discovers active Bitpin Spot pairs from `/api/v1/mkt/markets/` using
  `tradable=true` and `suspended is not true`.
- Reads daily OHLCV from the public `/api/v1/mkt/candles/` endpoint.
- Targets up to 2,000 closed UTC daily candles plus the current forming daily
  candle; requires at least 200 closed candles for coverage.
- Generates a separate Excel workbook with market inventory, scan diagnostics,
  category statistics, recent/qualified signals, and signal history.
- Uses public GET requests only. No API key, private endpoint, order placement,
  or withdrawal capability is used.
- The live full-universe validation completed successfully on 2026-12-21:
  1,395 markets returned, 1,135 active pairs, 324 analyzed, 800 below the
  200-closed-candle minimum, 11 without a current daily candle, zero errors,
  and 4 qualified signal rows. This confirms the live API integration and
  report generation, but not complete history coverage across every market.
- The 800 pairs below the minimum history remain visible in
  `Scan_Diagnostics`; they are not silently dropped or treated as zero-win
  strategies.
- Production workflow:
  [Bitpin Spot Full-Universe Production Scan](.github/workflows/bitpin-spot-full-universe.yml).
  Pull requests and feature-branch pushes run offline regression tests only.
  A manual workflow dispatch runs the live, public, read-only full-universe
  scan and retains its Excel artifact for 30 days. No automatic schedule is
  enabled, so scans do not consume Actions quota without an explicit run.
- Offline adapter tests:
  `PYTHONPATH=src python -m unittest discover -s tests -p "test_bitpin_spot.py" -v`.

## Bit24 Spot full-universe scanner

The independent Bit24 adapter is implemented at `src/ichimoku_scanner/bit24_spot.py`.
It reuses the unchanged shared `engine.analyze_symbol()` strategy engine.

- Reads the public Pro market directory at `https://pro.bit24.cash/api/v3/markets`, follows every `last_page`, and checks the API-reported `total_data` against the fetched inventory.
- Includes markets explicitly marked active by `bot_order_status`; all returned market rows, including inactive or status-unknown rows, remain visible in `Exchange_Market_List`.
- Reads daily OHLCV from `/markets/ohclv` using public GET requests and the `1D` resolution. The requested 2,000-day window is split into two bounded time ranges and deduplicated by candle timestamp.
- Targets up to 2,000 closed UTC daily candles plus the current forming daily candle; at least 200 closed candles are required for coverage.
- Generates a timestamped Excel workbook with market inventory, scan diagnostics, category statistics, recent/qualified signals, and signal history.
- No API key, private endpoint, order placement, or withdrawal capability is used.
- Offline adapter tests: `PYTHONPATH=src python -m unittest discover -s tests -p "test_bit24_spot.py" -v`.
- Production workflow: [Bit24 Spot Full-Universe Production Scan](.github/workflows/bit24-spot-full-universe.yml). It follows the Bitpin workflow pattern: pull requests and feature-branch pushes run offline regression tests only; a manual workflow dispatch runs the read-only scan across **all active Bit24 Spot markets automatically**, with no watchlist, symbol selection, or market cap. The Excel artifact is retained for 30 days. No scheduled or automatic live scan is enabled.
- Live endpoint access, candle-history depth, and Excel output are not yet validated. Do not merge this adapter until the manual read-only live scan succeeds and its Excel artifact is reviewed.

## Kifpool Spot full-universe scanner

The independent Kifpool adapter is implemented at \`src/ichimoku_scanner/kifpool_spot.py\` and reuses the unchanged shared \`engine.analyze_symbol()\` strategy engine.

- Uses the public \`/api/spot/currencies\` directory and \`/api/udf/search\` with \`exchange=kifpool\` and \`type=crypto\` to discover listed currency pairs. If the empty-query search is incomplete, it resolves currencies individually and deduplicates by ticker.
- Uses the public \`/api/udf/history\` endpoint at daily resolution (\`D\`) for OHLCV history.
- Targets up to 2,000 closed UTC daily candles plus the current forming daily candle; requires at least 200 closed candles before evaluating a pair.
- Produces a timestamped Excel workbook with market inventory, per-symbol diagnostics, category statistics, recent/qualified signals, and signal history.
- The API's documented UDF search schema does not expose a separate active/tradable flag. The scanner therefore labels its market inventory as listed by UDF search and does not claim that every returned pair is independently confirmed tradable.
- Uses public GET requests only. No private API key, order placement, or withdrawal capability is used.
- Offline adapter tests: \`PYTHONPATH=src python -m unittest discover -s tests -p "test_kifpool_spot.py" -v\`.
- Production workflow: [Kifpool Spot Full-Universe Production Scan](.github/workflows/kifpool-spot-full-universe.yml). Pull requests run offline adapter and shared-engine tests only. A manual workflow dispatch runs the live, public, read-only scan and uploads its Excel artifact for 30 days. No schedule is enabled.
- Live full-universe coverage, candle depth, and Excel output must be verified by a manual workflow run before merging the scanner to \`main\`. The current implementation does not claim that 2,000 candles are available for every symbol.
