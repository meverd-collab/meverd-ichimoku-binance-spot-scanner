# Offline Binance Spot/USDT Symbol Mapping

## Sources
- Input: `data/input/TOTAL_LIST.tsv` (1,387 rows; 3 exchange labels).
- Binance reference: `data/reference/binance_active_spot_usdt_symbols.csv`, copied from the user's saved offline snapshot `binance_active_spot_usdt_symbols.csv` (created 2026-12-19).
- This is an offline snapshot comparison, not a live Binance availability check.

## Results
- Total input rows: 1387
- Distinct normalized base assets: 1386
- Matched input rows: 375
- Distinct matched base assets: 374
- Not found in snapshot: 1012
- Duplicate normalized base assets across input rows: GRAM

| Exchange | Input rows | Matched rows | Not found |
|---|---:|---:|---:|
| tabdil | 113 | 96 | 17 |
| Kif pol | 1089 | 279 | 810 |
| Aban Teter | 185 | 0 | 185 |

## Interpretation
- `MATCHED` means the normalized base asset appeared in the saved Binance Spot/USDT snapshot.
- `NOT_FOUND` means no matching pair was present in that snapshot. It does not prove the asset is unavailable today.
- Parenthetical annotations are removed only for base-asset matching (for example, `GRAM(prev. Toncoin)` maps to `GRAM`). Original input symbols and exchange labels remain unchanged in the mapping CSV.
- Multiple exchange rows for the same normalized base are retained. The input contains `GRAM` twice after normalization, once under each of two exchange labels.
- This symbol snapshot contains no historical OHLCV candles. Therefore it supports symbol-eligibility mapping only; it cannot produce historical Ichimoku signals, win rates, or trade outcomes.

## Important implementation blockers found
- `read_symbol_records()` now aggregates multiple exchange labels for the same normalized base and fetches Binance history once per base.
- The manual workflow's `Total List` option now points to the canonical `data/input/TOTAL_LIST.tsv`.
- The scanner currently performs live Binance requests for server time, exchange metadata, and klines. Its `--self-test` is offline, but it is a unit-test suite, not a full offline historical scan.
- README now documents the 1,500 normalized-base run cap and the fourth `Total List` input option.

## Scanner integration corrections\n- Duplicate normalized bases are collapsed for the Binance history request while all distinct source exchange labels are retained as a semicolon-separated value for the workbook.\n- The workflow's `Total List` choice points to the canonical TSV path.\n- Added a unit test for the duplicated `GRAM` base across `tabdil` and `Kif pol`.\n- These code changes have not been executed locally in this environment; GitHub Actions were intentionally not triggered.\n\n## Files
- Detailed row-by-row mapping: `reports/offline_symbol_mapping.csv`.
- Exact offline reference snapshot: `data/reference/binance_active_spot_usdt_symbols.csv`.

