# Kiosk

A small website for a kiosk. You use it to record sales and deliveries, and everything is saved in an Excel file.

## What it does

- **Sell**: tap products to add them to the current sale, then press *Complete sale*. You can't sell more than you have in stock.
- **Stock in**: register a delivery (product, quantity, date and an optional note).
- **Products**: add a product (name, price, starting stock, low-stock warning level), or change its name or price.
  A product that already has sales is hidden instead of deleted, so its history stays in the data.
- **History**: the latest sales and deliveries. Use *Undo* to remove one you entered by mistake.
- **Excel**: download a report for today, the last 7 days, this month, all time, or dates you choose. It contains:
  - **Summary**: for each product, the amount received, sold, revenue, stock left now, and the dates of the last sale and last delivery. Products that are low on stock are highlighted.
  - **Sales**: every sale with its date and time.
  - **Stock in**: every delivery with its date.
  - **Sales per day**: units sold per product for each day, plus revenue.

All data is saved in `data/kiosk.xlsx`, which the app creates the first time it runs. It has three sheets: *Products*, *Sales* and *Stock in*.
To look at your data, use **Download Excel** rather than opening this file directly. If `kiosk.xlsx` is open in Excel, Windows locks it and the app can't save new sales until you close it.
Back up `data/kiosk.xlsx` regularly. It is your whole history.

## Getting started

You need [Python 3](https://www.python.org/downloads/). On Windows, tick "Add Python to PATH" when you install it.

- **Windows**: double-click `start.bat`. The first time, it installs what it needs and then opens the site.
- **Mac/Linux**: run `./start.sh`, then open http://localhost:5000

Other phones or tablets on the same Wi‑Fi can use the site too. Go to `http://<this-computer's-IP>:5000`.

## Settings (optional)

Set these as environment variables before starting the app:

| Variable | Default | Meaning |
|---|---|---|
| `KIOSK_CURRENCY` | `kr` | Currency shown after prices (set it to an empty value to show none) |
| `KIOSK_PORT` | `5000` | Port of the website |
| `KIOSK_DATA` | `data/kiosk.xlsx` | Where the Excel file is stored |

## Online version

`online/kiosk-online.html` is a browser-only version of the same app, published as a claude.ai page:
https://claude.ai/artifact/77iR3B37bzDJZ8cN2PANgx

It saves products, sales and deliveries to your claude.ai account instead of `data/kiosk.xlsx`, and creates the Excel report in the browser when you download it. To save space, sales and deliveries older than 7 days are packed into one record per day. They still appear in every report, but they can no longer be undone.
