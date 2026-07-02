# Price Monitor & Excel Reporter

A configurable price-tracking scraper: point it at any product pages with a
CSS selector, run it on a schedule, and get a formatted Excel report with
price-change highlighting and full history.

Built as a compact, reusable pattern for the most common freelance
automation request: *"watch these prices and give me a spreadsheet."*

## Features

- **Config-driven** — add products in `config.json` (name + URL + CSS
  selector), no code changes needed
- **Robust price parsing** — handles `£51.77`, `1,299.00`, `1.299,00 TL`
  and other locale formats
- **Polite scraping** — custom User-Agent, per-request delay, timeouts,
  per-target error isolation (one broken page never kills the run)
- **History as CSV** — every run appends timestamped rows; easy to analyze
  with pandas or import anywhere
- **Formatted Excel report** — summary sheet (latest / previous / change /
  min / max per product) with green/red change highlighting + a full
  history sheet

## Usage

```bash
pip install -r requirements.txt

python main.py scrape    # fetch prices, append to data/history.csv
python main.py report    # build report.xlsx
python main.py both      # scrape + report in one go
```

Schedule it with Task Scheduler (Windows) or cron (Linux) for continuous
monitoring, e.g. hourly:

```
0 * * * * cd /path/to/price-monitor-scraper && python main.py both
```

## Configuration

```json
{
  "targets": [
    {
      "name": "Product name for the report",
      "url": "https://example.com/product-page",
      "price_selector": "span.price"
    }
  ]
}
```

The demo config tracks items on [books.toscrape.com](https://books.toscrape.com),
a site explicitly built for scraping practice — swap in your own targets.

## Notes on responsible scraping

Respect the target site's terms of service and `robots.txt`, keep request
rates low (the `request_delay_sec` setting), and identify yourself with a
meaningful User-Agent. This tool is intended for monitoring pages you have
the right to access.
