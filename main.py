"""Price Monitor — scrape product prices on a schedule, keep history,
and generate a formatted Excel report with price-change highlighting.

Usage:
    python main.py scrape    # fetch current prices, append to history CSV
    python main.py report    # build report.xlsx from the history
    python main.py both      # scrape, then report
"""

import argparse
import json
import logging
import os
import re
import sys
import time
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(BASE_DIR, "config.json")
HISTORY_PATH = os.path.join(BASE_DIR, "data", "history.csv")
REPORT_PATH = os.path.join(BASE_DIR, "report.xlsx")

log = logging.getLogger("pricemonitor")

PRICE_RE = re.compile(r"(\d{1,3}(?:[.,\s]\d{3})*(?:[.,]\d{1,2})?)")


def load_config() -> dict:
    with open(CONFIG_PATH, encoding="utf-8") as f:
        return json.load(f)


def parse_price(text: str) -> Decimal | None:
    """Extract a numeric price from arbitrary text ('£51.77', '1.299,00 TL')."""
    match = PRICE_RE.search(text or "")
    if not match:
        return None
    raw = match.group(1).replace(" ", "")
    # Decide decimal separator: the LAST separator with 1-2 trailing digits
    if "," in raw and "." in raw:
        if raw.rfind(",") > raw.rfind("."):
            raw = raw.replace(".", "").replace(",", ".")
        else:
            raw = raw.replace(",", "")
    elif "," in raw:
        head, _, tail = raw.rpartition(",")
        raw = head.replace(",", "") + "." + tail if len(tail) <= 2 else raw.replace(",", "")
    try:
        return Decimal(raw)
    except InvalidOperation:
        return None


# ------------------------------------------------------------------ scrape

def scrape(config: dict) -> pd.DataFrame:
    session = requests.Session()
    session.headers["User-Agent"] = config.get("user_agent", "price-monitor")
    delay = float(config.get("request_delay_sec", 1.0))
    timeout = int(config.get("timeout_sec", 15))
    now = datetime.now(timezone.utc).isoformat(timespec="seconds")

    rows = []
    for target in config["targets"]:
        name, url = target["name"], target["url"]
        try:
            resp = session.get(url, timeout=timeout)
            resp.raise_for_status()
        except requests.RequestException as exc:
            log.error("%s: request failed (%s)", name, exc)
            rows.append({"time": now, "name": name, "price": None,
                         "status": f"error: {type(exc).__name__}"})
            continue
        soup = BeautifulSoup(resp.text, "html.parser")
        node = soup.select_one(target["price_selector"])
        price = parse_price(node.get_text()) if node else None
        if price is None:
            log.warning("%s: selector %r matched nothing parseable",
                        name, target["price_selector"])
            rows.append({"time": now, "name": name, "price": None,
                         "status": "selector-miss"})
        else:
            log.info("%s: %s", name, price)
            rows.append({"time": now, "name": name,
                         "price": float(price), "status": "ok"})
        time.sleep(delay)  # be polite to the target server

    df = pd.DataFrame(rows)
    os.makedirs(os.path.dirname(HISTORY_PATH), exist_ok=True)
    header = not os.path.exists(HISTORY_PATH)
    df.to_csv(HISTORY_PATH, mode="a", index=False, header=header)
    log.info("Appended %d rows to %s", len(df), HISTORY_PATH)
    return df


# ------------------------------------------------------------------ report

def report(config: dict):
    if not os.path.exists(HISTORY_PATH):
        sys.exit("No history yet - run 'python main.py scrape' first.")
    hist = pd.read_csv(HISTORY_PATH, parse_dates=["time"])
    ok = hist[hist["status"] == "ok"].copy()
    if ok.empty:
        sys.exit("History contains no successful scrapes yet.")
    # Excel rejects timezone-aware datetimes; store display times as naive UTC
    ok["time"] = pd.to_datetime(ok["time"], utc=True).dt.tz_localize(None)

    cur = config.get("currency_symbol", "")

    # Summary: latest price, previous price, change, min/max per product
    summary_rows = []
    for name, grp in ok.groupby("name"):
        grp = grp.sort_values("time")
        latest = grp.iloc[-1]
        prev = grp.iloc[-2] if len(grp) >= 2 else None
        change = (latest["price"] - prev["price"]) if prev is not None else None
        summary_rows.append({
            "Product": name,
            "Latest Price": latest["price"],
            "Previous": prev["price"] if prev is not None else None,
            "Change": change,
            "Min": grp["price"].min(),
            "Max": grp["price"].max(),
            "Samples": len(grp),
            "Last Checked (UTC)": latest["time"].strftime("%Y-%m-%d %H:%M"),
        })
    summary = pd.DataFrame(summary_rows).sort_values("Product")

    with pd.ExcelWriter(REPORT_PATH, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Summary", index=False)
        ok.sort_values(["name", "time"]).to_excel(
            writer, sheet_name="History", index=False)
        _style_summary(writer.sheets["Summary"], summary, cur)
        _autofit(writer.sheets["History"])
    log.info("Report written: %s", REPORT_PATH)
    print(f"Report ready: {REPORT_PATH}")


def _style_summary(ws, summary: pd.DataFrame, currency: str):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    up_fill = PatternFill("solid", fgColor="FFC7CE")      # price increased
    down_fill = PatternFill("solid", fgColor="C6EFCE")    # price dropped
    money_fmt = f'"{currency}"#,##0.00' if currency else "#,##0.00"

    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    cols = {name: i + 1 for i, name in enumerate(summary.columns)}
    for col_name in ("Latest Price", "Previous", "Change", "Min", "Max"):
        col = cols[col_name]
        for row in range(2, ws.max_row + 1):
            ws.cell(row=row, column=col).number_format = money_fmt

    change_col = cols["Change"]
    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row=row, column=change_col)
        if cell.value is None:
            continue
        if cell.value > 0:
            cell.fill = up_fill
        elif cell.value < 0:
            cell.fill = down_fill
    _autofit(ws)


def _autofit(ws):
    for i, column in enumerate(ws.columns, start=1):
        width = max((len(str(c.value)) for c in column if c.value is not None),
                    default=8)
        ws.column_dimensions[get_column_letter(i)].width = min(width + 3, 45)


def main():
    parser = argparse.ArgumentParser(description="Price monitor & reporter")
    parser.add_argument("command", choices=["scrape", "report", "both"])
    parser.add_argument("-v", "--verbose", action="store_true")
    args = parser.parse_args()

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s %(levelname)-7s | %(message)s", datefmt="%H:%M:%S")

    config = load_config()
    if args.command in ("scrape", "both"):
        scrape(config)
    if args.command in ("report", "both"):
        report(config)


if __name__ == "__main__":
    main()
