# MEVERD Total Exchange List

Master inventory assembled from the three existing repository input files.

| Source file | Exchange label | Market classification | Raw rows | Unique rows | Duplicate rows removed |
|---|---|---:|---:|---:|---:|
| symbols_607.txt | Tabdeal | Spot | 606 | 606 | 0 |
| kifpool_symbols.txt | Kifpool | Unclassified | 542 | 542 | 0 |
| tabdil_leverag100.txt | Tabdeal | Leveraged | 113 | 113 | 0 |

- Total rows in master inventory: 1261
- Distinct symbols across all sources: 774
- Distinct symbol/exchange pairs: 1148

## Important data notes
- The Spot and Leveraged lists are kept as separate market classifications; they are not silently merged.
- Kifpool entries are classified as Unclassified because its source file mixes ordinary crypto tickers with other instrument-like symbols (for example, symbols ending in B) and non-Latin labels. No unsupported asset-type assumptions are made.
- This file is an inventory, not yet a scanner-ready input. The scanner currently rejects duplicate base assets across exchanges; integration requires a separate parser/deduplication change.
- Source contents were copied from the repository branch at the time of creation; exchange availability and current trading status have not been independently revalidated.

Source files:
- `data/input/symbols_607.txt`
- `data/input/kifpool_symbols.txt`
- `data/input/tabdil_leverag100.txt`
