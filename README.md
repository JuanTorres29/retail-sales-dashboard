# From 1,067,371 messy sales lines to one page you can trust

A UK online gift shop exported two years of sales to Excel. The file looks fine until you add it up. This project cleans it, proves that nothing was lost on the way and turns it into three reports with the same numbers: a web page that opens anywhere, a Power BI file and an Excel workbook.

**[Open the page](https://juantorres29.github.io/retail-sales-dashboard/dashboard/)** · **[Power BI file](https://github.com/JuanTorres29/retail-sales-dashboard/raw/main/powerbi/Sales.pbix)** (5 MB) · **[Excel file](https://github.com/JuanTorres29/retail-sales-dashboard/raw/main/excel/Sales.xlsx)** (7 MB)

![The dashboard](tablero-completo.png)

## What was wrong with the file

| Problem | Lines | Value | What was done |
|---|---:|---:|---|
| The same nine days exported in both sheets | 22,523 | £377,488 | Kept one copy |
| Repeated lines inside one invoice | 11,812 | £54,228 | Kept one copy, listed for the owner to confirm |
| Postage, bank and marketplace fees, manual adjustments, tests | 5,800 | −£32,895 | Moved out of product sales |
| Stock write-offs and lines without a price | 5,963 | £0 | Moved out of sales |
| Orders typed wrong and cancelled within a day | 2,638 | £0 | Removed both sides |
| **Clean product sales** | **1,018,635** | **£18,888,429** | |
| **The file as it came** | **1,067,371** | **£19,287,251** | Adds up to the penny |

The most telling case: on 10 June 2011 someone typed 60 picnic baskets at £649.50, the price of a box of 60. Three minutes later they fixed it, but with a "Manual" credit instead of the product's code. If you only filter out fees and adjustments, the fix disappears and £38,970 of sales that never happened stay in. The pipeline pairs those cases by customer, amount and time.

## What the page answers

- How the last 12 months compare with the 12 before, month by month
- What sells, and where outside the UK sales are growing (up 14%, while the UK fell 0.6%)
- How many new customers come back, month by month
- Who is slipping away: 589 customers worth £990k so far, with a list of who to call first

Every chart has a table with the same numbers. It works on a phone, in dark mode and with a keyboard.

## The same report in Power BI

![The Power BI report: sales, customers and cleaning](powerbi/report.png)

`Sales.pbix` opens in Power BI Desktop with the data inside.

- **Model:** one sales table with date, product, country and customer around it, and 33 DAX measures.
- **Titles that state the finding** and change with the data and the filters.
- **Check on every refresh:** the Cleaning page subtracts the report from the reconciliation. The difference has to be £0.00.
- `Sales.pbip` is the same report saved as text, so every change can be reviewed in git. It reads the clean tables from this repository: press Refresh the first time. To use other data, change the `Folder` parameter.

## The same report in Excel

![The Excel dashboard with Germany and France selected](excel/dashboard.png)

`Sales.xlsx` is a normal workbook: pivot tables, slicers and formulas. No macros and no add-ins.

- **Two slicers move the whole page:** headline numbers, months and best sellers. The countries chart turns grey for what is outside the selection.
- **One yellow cell sets the last month.** Add the new rows, change the month, press Refresh All, and the titles, the comparisons and the charts move with it.
- **Every figure can be traced:** the page reads the Numbers sheet, Numbers reads the pivot tables, and the pivot tables read the Data sheet.
- **Checked before saving:** the script clicks each of the 45 filters and compares the page with SQL. If one number differs, there is no file.

## Run it

```bash
pip install -r requirements.txt
python pipeline.py          # the web page
python powerbi/export.py    # the clean tables for Power BI and Excel
python excel/build.py       # the Excel file: needs Excel on Windows and pywin32
```

The first two download the public workbook and stop with an error if the lines or the pounds don't add up. Each step takes about a minute or less.

| File | What it is |
|---|---|
| `pipeline.py` | Load, clean, check and summarize (DuckDB SQL, Polars to read Excel) |
| `dashboard/template.html` | The page: plain HTML, CSS and JavaScript, no libraries |
| `dashboard/index.html` | The result, with data and fonts inside |
| `dashboard/customers-slipping-away.csv` | The call list |
| `powerbi/Sales.pbix` | The Power BI report, with data |
| `powerbi/Sales.pbip` | The same report as text: model (TMDL) and pages (PBIR) |
| `powerbi/export.py` | Writes the clean tables (Parquet) that Power BI and Excel read |
| `excel/Sales.xlsx` | The Excel dashboard, with data |
| `excel/build.py` | Builds the workbook through Excel and checks it against SQL |

## Choices worth knowing

- Money is stored as decimals, not floats, so "to the penny" is literal.
- 14% of sales have no customer number. They count as sales and stay out of the customer charts.
- December 2009 is left out of the repeat-purchase table. The file starts there, so most of those customers were not new.
- A cancellation counts as a typing error only if it mirrors a sale of the same customer within 24 hours. Anything later is a return.

## Data

Chen, D. (2012). *Online Retail II* [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5CG6D. Licensed under CC BY 4.0. The figures here come from cleaning that data.

Font: IBM Plex Sans, SIL Open Font License 1.1.

[Juan Torres](https://github.com/JuanTorres29)
