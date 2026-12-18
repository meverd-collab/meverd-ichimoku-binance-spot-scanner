# MEVERD Ichimoku Binance Spot Scanner

Independent, read-only Binance Spot signal scanner based on the Ichimoku_ST_Scanner_Trader_v10.mq5 strategy.

## Project rules
- Binance Spot public market data only; no API keys or private endpoints.
- Daily candles; analyze 1,000 fully closed candles.
- 606-symbol input universe copied from the first MEVERD Binance scanner.
- Preserve the source strategy's 28 signal categories and priority order.
- Win-rate eligibility threshold: 40%, using WR_ALL over the latest 100 closed signals per category.
- Freshness: the latest two closed daily candles.
- Risk model: ATR(14) x 1.5 stop, reward/risk 2.0; stop loss wins ties when SL and TP are touched in one candle.
- Excel output; manual workflow dispatch only; no scheduled runs.
- No order placement or automated trading.

## Safety
This repository only detects and reports historical signal candidates. It never submits orders. Historical results exclude fees, slippage and execution effects and do not predict future performance.

## Status
Implementation and offline validation are in progress. Live Binance scanning and GitHub Actions execution have not been run.
