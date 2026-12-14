# Congress Trade Tracker

A Python tool that follows the publicly disclosed stock trades of members of the U.S. Congress, estimates how their portfolios have performed, and compares each one to the S&P 500. The results go into an Excel report with summary tables and one chart per person.

![Excel report summary](docs/excel%20report%20example.png)

## What it does

- **Collects trades** for a watchlist of Congress members from the [Bargo Congress Trades API](https://www.bargo.ai).
- **Keeps its own history** (`trade_history.csv`), so trades remain in the report after they drop out of the free API's three-month window. Duplicate trades are skipped using a hashed trade ID.
- **Estimates performance.** It replays each person's buys and sells using the midpoint of each disclosed dollar range and historical prices from Yahoo Finance.
- **Benchmarks against the S&P 500.** Each trade is mirrored with the same dollars in SPY on the same day, so the comparison is fair.
- **Builds an Excel report** with:
  - a summary table: estimated invested, current value, net gain/loss, S&P 500 return and the difference
  - a weekly line chart for each person covering the past year, against the S&P 500
  - tables of new trades and each person's most recent purchases and sales

<p align="center"><img src="docs/close-up%20graph%20example.png" alt="Gilbert Cisneros vs. S&amp;P 500 chart" width="600"></p>

## Getting started

Requirements: Python 3.10 or newer, an internet connection, and Excel (or another program that opens `.xlsx` files).

```bash
pip install -r requirements.txt
python trade_tracker.py
```

On Windows you can use `py trade_tracker.py`. Run it from the project folder, because it reads and writes its files in the current folder.

### Bargo API key (optional)

You don't need a key to run the program. Without one, it runs in **Rebuild** mode using the sample `trade_history.csv` included in this repo. To fetch new trades:

1. Create a free key at <https://www.bargo.ai/free-apis/dash>.
2. Save it as an environment variable. On Windows: `setx BARGO_API_KEY <your_key>`
3. Restart your terminal and code editor.

The free tier allows 100 requests a day and returns about the last three months of trades.

## Using it

1. **Choose a mode:** `F` fetches new trades, then builds the report. `R` rebuilds the report from saved history without using any API requests.
2. **Edit the watchlist (optional):** `A` adds a name, `R` removes one by number or name, and Enter continues. The watchlist is saved to `watchlist.json`. The default list is Nancy Pelosi and Daniel Meuser.
3. **Wait for the report:** `portfolio_report.xlsx` is saved and opens automatically. The first run is the slowest, because it downloads the full price history for every ticker.

## Project files

| File | Purpose |
|---|---|
| `trade_tracker.py` | The program |
| `trade_history.csv` | Every trade saved so far. Included as sample data, collected with the Bargo API and the Apify web scraper |
| `watchlist.json` | The people being tracked: Nancy Pelosi, Daniel Meuser, Gilbert Cisneros and Tim Moore |
| `seen_trades.json` | IDs of trades already processed (created automatically) |
| `portfolio_report.xlsx` | The Excel report (rewritten on every run) |
| [`docs/user manual.pdf`](docs/user%20manual.pdf) | Full user's manual with a troubleshooting guide |

## Limitations

- Disclosures report dollar **ranges**, not exact amounts, so every figure is an estimate based on the midpoint of the range.
- Sales of stock bought before the data begins are skipped, because there is no purchase price to compare against.
- Tickers Yahoo Finance can't price (for example, delisted stocks) show as N/A.
- The `setx` setup step and the automatic opening of the report are Windows-specific.

## Built with

Python · [requests](https://pypi.org/project/requests/) · [yfinance](https://pypi.org/project/yfinance/) · [openpyxl](https://pypi.org/project/openpyxl/)

## License

Released under the [MIT License](LICENSE).

## Disclaimer

This is an educational project. The figures are estimates from public disclosures and are not financial advice.
