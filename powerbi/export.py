"""Write the clean tables that the Power BI file reads.

    python powerbi/export.py                      # downloads the public workbook
    python powerbi/export.py path/to/file.xlsx    # uses a local copy

Same cleaning and same checks as pipeline.py. If the lines or the pounds do not add up,
nothing is written.
"""
import sys
from pathlib import Path

import duckdb
import polars as pl

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE.parent))

import pipeline  # noqa: E402

OUT = HERE / "data"


def main() -> None:
    con = duckdb.connect()
    con.register("raw", pipeline.read_workbook(sys.argv[1] if len(sys.argv) > 1 else None).to_arrow())
    con.execute(pipeline.LOAD)
    con.execute(pipeline.FLAG)
    quality = pipeline.quality(con)

    names = con.execute("select code, any_value(product) from sales group by code order by code").fetchall()
    con.register("titled", pl.DataFrame({"code": [c for c, _ in names], "product": [pipeline.title(n) for _, n in names]}).to_arrow())

    con.execute("create table cleaning (step integer, problem varchar, done varchar, lines integer, value decimal(18,2))")
    kept = {"what": "Clean product sales", "done": "Used in every chart", **quality["kept"]}
    con.executemany("insert into cleaning values (?, ?, ?, ?, ?)",
                    [(n, s["what"], s["done"], s["lines"], s["net"]) for n, s in enumerate([*quality["steps"], kept], 1)])

    tables = {
        "sales": """select cast(ts as date) as date, invoice, code, customer, country, qty as quantity,
                           cast(value as decimal(18,3)) as value
                    from sales order by date, invoice, id""",
        "products": "select * from titled",
        "countries": """select country, case when any_value(market) = 'uk' then 'United Kingdom' else 'International' end as market
                        from sales group by country order by country""",
        "customers": "select distinct customer from sales where customer is not null order by customer",
        "cleaning": "select * from cleaning order by step",
    }
    OUT.mkdir(exist_ok=True)
    for name, sql in tables.items():
        path = (OUT / f"{name}.parquet").as_posix()
        con.execute(f"copy ({sql}) to '{path}' (format parquet, compression snappy)")
        rows = con.execute(f"select count(*) from '{path}'").fetchall()[0][0]
        print(f"{name:<10} {rows:>9,} rows  {Path(path).stat().st_size / 1e6:6.2f} MB")

    sales = (OUT / "sales.parquet").as_posix()
    same = con.execute(f"select (select sum(value) from '{sales}') = (select sum(value) from sales)").fetchall()[0][0]
    assert same, "the exported file does not match the clean sales"


if __name__ == "__main__":
    main()
