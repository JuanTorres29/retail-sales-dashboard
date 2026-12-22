# From 1,067,371 messy sales lines to one page you can trust

A UK online gift shop exported two years of sales to Excel. The file looks fine until you add it up. This project cleans it, proves that nothing was lost on the way and turns it into a single HTML page that opens anywhere.

**[Open the page](https://juantorres29.github.io/retail-sales-dashboard/dashboard/)**

![The dashboard](tablero-completo.png)

## What was wrong with the file

| Problem | Lines | Value | What I did |
|---|---:|---:|---|
| The same nine days exported in both sheets | 22,523 | £377,488 | Kept one copy |
| Repeated lines inside one invoice | 11,812 | £54,228 | Kept one copy, listed for the owner to confirm |
| Postage, bank and marketplace fees, manual adjustments, tests | 5,800 | −£32,895 | Moved out of product sales |
| Stock write-offs and lines without a price | 5,963 | £0 | Moved out of sales |
| Orders typed wrong and cancelled within a day | 2,638 | £0 | Removed both sides |
| **Clean product sales** | **1,018,635** | **£18,888,429** | |
| **The file as it came** | **1,067,371** | **£19,287,251** | Adds up to the penny |

The one I like most: on 10 June 2011 someone typed 60 picnic baskets at £649.50, the price of a box of 60. Three minutes later they fixed it, but with a "Manual" credit instead of the product's code. If you only filter out fees and adjustments, the fix disappears and £38,970 of sales that never happened stay in. The pipeline pairs those cases by customer, amount and time.

## What the page answers

- How the last 12 months compare with the 12 before, month by month
- What sells, and where outside the UK sales are growing (up 14%, while the UK fell 0.6%)
- How many new customers come back, month by month
- Who is slipping away: 589 customers worth £990k so far, with a list of who to call first

Every chart has a table with the same numbers. It works on a phone, in dark mode and with a keyboard.

## Run it

```bash
pip install -r requirements.txt
python pipeline.py
```

It downloads the public workbook, builds `dashboard/index.html` and stops with an error if the lines or the pounds don't add up. It takes less than a minute.

| File | What it is |
|---|---|
| `pipeline.py` | Load, clean, check and summarise (DuckDB SQL, Polars to read Excel) |
| `dashboard/template.html` | The page: plain HTML, CSS and JavaScript, no libraries |
| `dashboard/index.html` | The result, with data and fonts inside |
| `dashboard/customers-slipping-away.csv` | The call list |

## Choices worth knowing

- Money is stored as decimals, not floats, so "to the penny" is literal.
- 14% of sales have no customer number. They count as sales and stay out of the customer charts.
- December 2009 is left out of the repeat-purchase table. The file starts there, so most of those customers were not new.
- A cancellation counts as a typing error only if it mirrors a sale of the same customer within 24 hours. Anything later is a return.

## Data

Chen, D. (2012). *Online Retail II* [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5CG6D. Licensed under CC BY 4.0. The figures here come from cleaning that data.

Font: IBM Plex Sans, SIL Open Font License 1.1.

[Juan Torres](https://github.com/JuanTorres29)
