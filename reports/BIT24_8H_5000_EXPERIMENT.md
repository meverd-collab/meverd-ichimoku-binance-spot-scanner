# Bit24 Spot 8H / 5,000-Bar Experiment

This experiment is isolated from the existing daily Bit24 adapter.

- Timeframe: 8 hours (28,800 seconds).
- Target: up to 5,000 closed bars plus the current forming bar.
- History requests: bounded chunks of 250 bars; all returned timestamps are deduplicated.
- Resolution discovery: the adapter probes candidate API values and accepts one only if observed candle timestamps differ by exactly 28,800 seconds.
- Coverage: the workbook reports actual closed bars per market. A short response is never padded or represented as 5,000 bars.
- Analysis: shared Ichimoku engine with an opt-in 5,000-bar cap; other adapters retain the 2,000-bar default.
- Safety: public GET only; no credentials, private endpoints, orders, or trading.

The 8-hour API capability probe and a full-universe live report are separate validation gates. The full scan remains manual-only.

The workflow entry is also registered on `main` so pull-request validation can execute against the proposed branch without merging the scanner code.
