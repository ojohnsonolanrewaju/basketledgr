# BasketLedgr by Infolytics

Plan your groceries, compare prices across your shops and stay within budget.

A personal grocery planning app: pantry stock levels, a shopping list grouped
by the cheapest shop, receipt scanning with Gemini, a price book built from
your own receipts, and a monthly budget.

## How it is built

- **Front end:** `Index.html`, one page served by Google Apps Script (HtmlService).
- **Back end:** `Code.gs`, Google Apps Script functions called with `google.script.run`.
- **Database:** a Google Sheet with the tabs Products, Shops, Prices, Receipts,
  Receipt lines, Receipt names, Months and Settings.
- **Gemini API** (free tier key from Google AI Studio), called from the server.
  The key lives in Script properties, never in the code. Gemini is used for:
  - **Receipt reading:** photo or screenshot to shop, date, lines and prices.
  - **Product matching:** suggests which existing product a new receipt line is,
    or a clean name and category for a new product. You confirm before saving.
  - **Monthly review:** a short summary of the month with saving tips (Home).
  - **Ask your data:** questions about your spending, answered from the Sheet (Ask tab).
- **Price insights** on Home are plain rules, not AI: cheaper shop for the same
  item, and last price vs. your average.
- **Access:** the web app runs as the owner. Every call needs the app PIN
  (Script property `APP_PIN`).

## Files

| File | What it is |
|---|---|
| `Code.gs` | Server code: read data, save statuses, read and save receipts |
| `Index.html` | The app: Home, Pantry, List, Scan |
| `SETUP.md` | Install and update steps |

## Shop logos

In the app, open List > Your shops > Set logo and pick a picture. It is shrunk
to 128 px and stored in the Shops tab, column E.

## App icon

`icons/` holds the basket icon (180, 192, 512 px). `ICON_URL` in `Code.gs` points
to the 192 px file on GitHub, so this repo has to stay public for the icon to load.

## Configuration

`SHEET_ID` at the top of `Code.gs` points to the database Sheet. Script
properties: `GEMINI_API_KEY`, `APP_PIN`, optional `GEMINI_MODEL`.

In the Products tab, a note starting with "Mixed" marks a product that covers
several different items, so price insights skip it.
