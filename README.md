# Steam Deals Scraper

A Python web scraper that collects live game listings from the Steam store — including original price, current price, and discount percentage — and exports everything into a formatted Excel report.

## What it does

- Scrapes 500+ game listings from Steam's search results (configurable)
- Extracts game name, original price, current price, and discount %
- Handles pagination automatically
- Cleans and deduplicates the data with Pandas
- Exports a multi-sheet Excel report with formatting, live formulas, and a chart

## Output

The generated `Steam_Games_Report.xlsx` contains three sheets:

| Sheet | Contents |
|-------|----------|
| **All Games** | Full dataset of every game scraped |
| **Top 20 Deals** | Biggest discounts, sorted, with a bar chart of the top 10 |
| **Summary** | Live formulas: total games, games on sale, average discount, biggest discount |

## Tech used

- `requests` — HTTP requests with browser headers
- `BeautifulSoup` — HTML parsing
- `pandas` — data cleaning and deduplication
- `openpyxl` — Excel formatting, formulas, and charts

## How to run

Install the dependencies:

```bash
pip install requests beautifulsoup4 pandas openpyxl
```

Then run the script:

```bash
python steam_scraper.py
```

The report will be saved as `Steam_Games_Report.xlsx` in the same folder.

## Configuration

Change how many games to scrape by editing this line:

```python
max_games = 500   # increase or decrease as needed
```

## Notes

- A polite delay (`time.sleep(0.5)`) is included between requests to avoid overloading the server.
- A browser `User-Agent` header is sent, since some sites block default Python requests.
- Error handling means a single failed request won't crash the whole run.
