# Formula Desk

![tests](https://github.com/Roystan-passanha/formula-desk/actions/workflows/tests.yml/badge.svg)

Ask a question about an Excel file in plain English. Formula Desk gives the answer **and the Excel formula that works it out**, written for your sheet, so you can check it, reuse it and learn it.

**Try it:** https://roystan-passanha.github.io/formula-desk/ (press "Try it with sample data")

The file is read inside the browser. Nothing is uploaded.

## Inside Excel (add-in)

Formula Desk also runs as an Excel add-in, so there is nothing to upload. It adds a **Formula Desk** button to the Home tab. The panel reads the sheet you have open, answers questions, and puts the formula (or a whole table of formulas) at the cell you select. Excel then works it out and the panel checks the result matches.

It has a second tab, **Add a column**: VAT amount, price including VAT, price before VAT, VAT inside a VAT-inclusive price, an increase or discount by a percentage, or each row's share of the total. It writes one formula per row in the first empty column after the data, for example `=IF(J2="","",J2*5%)`.

How to add it: open the [install page](https://roystan-passanha.github.io/formula-desk/addin/install.html). It shows the steps for the computer you are on: one line to paste into Terminal on a Mac, a double-click installer on Windows ([`addin/install-windows.cmd`](addin/install-windows.cmd), which writes the same registry entry Microsoft's add-in tools use), or an upload in Excel on the web. It needs Excel 2019 or later, Microsoft 365, or Excel on the web. The panel is a web page on this site; the manifest only tells Excel where to find it.

## What you can ask

| You type | You get |
| --- | --- |
| Total revenue in Dubai in March | `=SUMIFS(Revenue, Region, "Dubai", Date, ">="&DATE(2025,3,1), Date, "<"&DATE(2025,4,1))` |
| Revenue for Dubai and Sharjah | `=SUM(SUMIFS(Revenue, Region, {"Dubai","Sharjah"}))` |
| How many orders were unpaid? | `=COUNTIFS(Status, "Unpaid")` |
| Average order value in Sharjah | `=AVERAGEIFS(...)` |
| Largest single order | `=MAX(...)`, plus the row it came from |
| Top 5 customers by profit | A ranked table, one `SUMIFS` per row |
| Monthly revenue, revenue per quarter | One row per month or quarter |
| What % of revenue came from Dubai? | `=SUMIFS(...)/SUM(...)` |
| How many customers bought furniture? | `=ROWS(UNIQUE(FILTER(...)))` (Excel 365) |
| Show unpaid orders over 5000 | The rows, and a `FILTER` formula that lists them |

Filters it understands: values that appear in the data ("Dubai", "Unpaid", "Laptop"), "not" or "excluding" a value, number conditions ("over 5,000", "at least 20", "between 100 and 500"), and dates ("March", "Q2 2025", "last month", "since September", "between March and June", "2025").

Each answer shows how the question was read, which Excel versions the formula works in, a line-by-line explanation, and the rows it used. "Download workbook" saves your data plus an **Answers** sheet where every number is a live formula.

## How it works

There is no AI service behind it. The question is read by rules in [`js/parse.js`](js/parse.js): it looks for dates, number conditions and values from your data first, then column names (with common other words, such as "sales" for Revenue), then what to work out. [`js/engine.js`](js/engine.js) calculates the answer from the rows and writes the formula, and [`js/book.js`](js/book.js) builds the download.

That means the same question always gives the same answer, it runs free on any computer, and nothing leaves the browser. It also means it understands the question shapes above, not every possible sentence. When it cannot find anything from the sheet in a question, it says so instead of guessing.

## Checks

- `node --test tests/*.test.js` checks the reading of questions and every number against a hand calculation.
- `node tests/excel-check.mjs path/to/xlsx.js` writes a workbook full of the tool's formulas, has LibreOffice calculate it, and compares each result with the tool's number. The last run: 56 results, 0 differences. LibreOffice 24.2 has no `UNIQUE` or `FILTER`, so those two are covered by the unit tests only.

## Limits

- Dates must be real Excel dates, not text that looks like a date. Run the file through [Data Cleaner](https://roystan-passanha.github.io/data-cleaner/) first if they are text.
- Several values can be combined for one column at a time ("Dubai and Sharjah"), not for two columns at once.
- `MAXIFS` and `MINIFS` need Excel 2019 or later. `UNIQUE` and `FILTER` need Excel 365 or 2021. Each answer says which version it needs.

Built with plain JavaScript and [SheetJS](https://sheetjs.com) (Apache 2.0, in `vendor/`). MIT licence.
