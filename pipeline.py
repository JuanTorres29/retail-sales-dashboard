"""Two years of messy sales exports in, one trusted dashboard out.

    python pipeline.py                      # downloads the public workbook, then builds
    python pipeline.py path/to/file.xlsx    # uses a local copy

Every row of the workbook ends in exactly one bucket (kept, or removed for a named
reason), and the build stops if the buckets do not add up to the raw total.
"""
from __future__ import annotations

import base64
import io
import json
import re
import sys
import urllib.request
import zipfile
from decimal import Decimal
from pathlib import Path

import duckdb
import polars as pl

HERE = Path(__file__).parent
SOURCE = "https://archive.ics.uci.edu/static/public/502/online+retail+ii.zip"

LOAD = """
create table typed as
select row_number() over () as id, sheet,
       trim("Invoice")                                             as invoice,
       upper(trim("StockCode"))                                    as code,
       nullif(trim("Description"), '')                             as description,
       cast("Quantity" as integer)                                 as qty,
       cast("InvoiceDate" as timestamp)                            as ts,
       cast("Price" as decimal(14,3))                              as price,
       cast(cast(nullif(trim("Customer ID"), '') as double) as integer) as customer,
       case trim("Country") when 'EIRE' then 'Ireland' when 'RSA' then 'South Africa'
                            when 'Korea' then 'South Korea' else trim("Country") end as country
from raw;
"""

# First matching reason wins, so no row is counted twice.
FLAG = """
create table flagged as
with marked as (
  select *,
         sheet > min(sheet) over (partition by invoice, code, description, qty, ts, price, customer, country) as second_export,
         row_number() over (partition by sheet, invoice, code, description, qty, ts, price, customer, country order by id) as copy
  from typed
)
select * exclude (second_export, copy), qty * price as value,
  case
    when second_export then 'overlap'
    when copy > 1 then 'double_entry'
    when not (regexp_matches(code, '^[0-9]{5}[A-Z]{0,3}$') or code like 'DCGS%' or code in ('SP1002', 'PADS')) then 'not_product'
    when price <= 0 or qty = 0 then 'no_price'
  end as reason
from marked;

-- A cancellation that mirrors a sale of the same customer within 24 hours is a typing
-- error, not a return. Both sides leave together, so revenue does not move.
-- Some mistakes were fixed with a "Manual" credit instead of the product code. Filtering
-- out fees alone would keep the mistake as a sale, so large exact matches are paired too.
create table reversed as
with sale as (select * from flagged where reason is null and qty > 0 and customer is not null),
     undo as (select *, -qty as sold from flagged where reason is null and qty < 0 and customer is not null),
     pair as (
       select undo.id as undo_id, sale.id as sale_id, undo.ts as undo_ts
       from undo asof join sale
         on undo.customer = sale.customer and undo.code = sale.code
        and undo.price = sale.price and undo.sold = sale.qty and undo.ts >= sale.ts
       where undo.ts - sale.ts <= interval 1 day),
     manual as (
       select undo.id as undo_id, sale.id as sale_id, undo.ts as undo_ts
       from flagged undo join sale on undo.customer = sale.customer and sale.value = -undo.value
       where undo.code = 'M' and undo.value <= -1000 and undo.reason = 'not_product'
         and undo.ts between sale.ts and sale.ts + interval 1 day)
select unnest([undo_id, sale_id]) as id
from (select *, row_number() over (partition by sale_id order by undo_ts, undo_id) as n
      from (from pair union all from manual))
where n = 1;

update flagged set reason = 'reversed' where id in (select id from reversed);

create table names as
select code, arg_max(description, n) as product
from (select code, description, count(*) as n from flagged
      where reason is null and qty > 0 and description is not null group by all)
group by code;

create table sales as
select f.*, coalesce(n.product, f.code) as product, strftime(ts, '%Y-%m') as month,
       case when country = 'United Kingdom' then 'uk' else 'intl' end as market,
       case when ts < timestamp '2010-12-01' then 'y1' when ts < timestamp '2011-12-01' then 'y2' else 'tail' end as year
from flagged f left join names n using (code)
where reason is null;
"""

REASONS = {
    "overlap": ("The same days exported in both sheets", "Kept one copy"),
    "double_entry": ("Repeated lines inside one invoice", "Kept one copy, listed for review"),
    "not_product": ("Postage, bank and marketplace fees, manual adjustments, tests", "Moved out of product sales"),
    "no_price": ("Stock write-offs and lines without a price", "Moved out of sales"),
    "reversed": ("Orders typed wrong and cancelled within a day", "Removed both sides"),
}
SEGMENTS = [
    ("regular", "Regulars", "3+ orders, bought in the last 90 days"),
    ("recent", "New or occasional", "1 or 2 orders, bought in the last 90 days"),
    ("slipping", "Slipping away", "Last order 91 to 180 days ago"),
    ("lost", "Gone quiet", "No order in more than 180 days"),
]


def read_workbook(path: str | None) -> pl.DataFrame:
    if path:
        data = Path(path).read_bytes()
    else:
        print("downloading", SOURCE)
        with urllib.request.urlopen(SOURCE, timeout=120) as answer:
            data = zipfile.ZipFile(io.BytesIO(answer.read())).read("online_retail_II.xlsx")
    sheets = pl.read_excel(io.BytesIO(data), sheet_id=0, engine="calamine", infer_schema_length=0)
    return pl.concat([frame.with_columns(pl.lit(name).alias("sheet")) for name, frame in sheets.items()])


def number(x):
    return round(float(x), 2) if isinstance(x, (Decimal, float)) else x


def rows(con, sql: str, *args) -> list[dict]:
    cursor = con.execute(sql, args)
    names = [c[0] for c in cursor.description]
    return [dict(zip(names, map(number, r))) for r in cursor.fetchall()]


def title(name: str) -> str:
    small = {"of", "and", "with", "in", "the", "for", "to", "on"}
    words = re.sub(r"\bof(\d)", r"of \1", name.lower()).split()
    return " ".join("LED" if w == "led" else w if i and w in small else w.capitalize() for i, w in enumerate(words))


def build(con) -> dict:
    out: dict = {"markets": {}}
    where = {"all": "true", "uk": "market = 'uk'", "intl": "market = 'intl'"}
    for key, cond in where.items():
        months = rows(con, f"""
            select month, sum(value) as net, count(distinct invoice) filter (where qty > 0) as orders
            from sales where {cond} and year <> 'tail' group by month order by month""")
        years = {r["year"]: r for r in rows(con, f"""
            select year, sum(value) as net, sum(value) filter (where qty > 0) as gross,
                   -coalesce(sum(value) filter (where qty < 0), 0) as returned,
                   count(distinct invoice) filter (where qty > 0) as orders,
                   count(distinct customer) filter (where qty > 0) as customers
            from sales where {cond} and year <> 'tail' group by year""")}
        products = rows(con, f"""
            select product, sum(value) filter (where year = 'y2') as y2, coalesce(sum(value) filter (where year = 'y1'), 0) as y1
            from sales where {cond} group by code, product having y2 is not null order by y2 desc limit 10""")
        for p in products:
            p["product"] = title(p["product"])
        segments = {r["segment"]: r for r in rows(con, f"""
            with c as (select customer, date_diff('day', max(ts) filter (where qty > 0), timestamp '2011-12-09 23:59:59') as days,
                              count(distinct invoice) filter (where qty > 0) as orders, sum(value) as net
                       from sales where {cond} and customer is not null group by customer)
            select case when days <= 90 and orders >= 3 then 'regular' when days <= 90 then 'recent'
                        when days <= 180 then 'slipping' else 'lost' end as segment,
                   count(*) as customers, sum(net) as net
            from c where days is not null group by 1""")}
        # Who to call first: good customers whose last order was 91 to 180 days ago.
        calls = rows(con, f"""
            select customer, sum(value) as net, strftime(max(ts) filter (where qty > 0), '%Y-%m-%d') as last_order,
                   count(distinct invoice) filter (where qty > 0) as orders
            from sales where {cond} and customer is not null group by customer
            having date_diff('day', max(ts) filter (where qty > 0), timestamp '2011-12-09 23:59:59') between 91 and 180
            order by net desc""")
        if key == "all":
            pl.DataFrame(calls).write_csv(HERE / "dashboard" / "customers-slipping-away.csv")
        # Month a customer first appears, and how many of them buy again 1 to 12 months later.
        # December 2009 is left out: the file starts there, so most of those customers are not new.
        cohorts = rows(con, f"""
            with buys as (select distinct customer, date_trunc('month', ts) as m from sales where {cond} and qty > 0 and customer is not null),
                 first as (select customer, min(m) as c from buys group by customer)
            select strftime(c, '%Y-%m') as cohort, cast(date_diff('month', c, m) as integer) as age, count(*) as customers
            from buys join first using (customer)
            where c between timestamp '2010-01-01' and timestamp '2010-11-30' and date_diff('month', c, m) <= 12 and m < timestamp '2011-12-01'
            group by all order by 1, 2""")
        out["markets"][key] = {
            "months": months, "cohorts": cohorts, "calls": calls[:5], "years": years, "products": products,
            "segments": [{"key": k, "name": n, "rule": d, **{f: segments.get(k, {}).get(f, 0) for f in ("customers", "net")}} for k, n, d in SEGMENTS],
        }
    out["countries"] = rows(con, """
        select country, sum(value) filter (where year = 'y2') as y2, coalesce(sum(value) filter (where year = 'y1'), 0) as y1
        from sales where market = 'intl' and country not in ('Unspecified', 'European Community')
        group by country having y2 is not null order by y2 desc limit 10""")
    return out


def quality(con) -> dict:
    total = rows(con, "select count(*) as lines, sum(value) as net from flagged")[0]
    kept = rows(con, "select count(*) as lines, sum(value) as net from sales")[0]
    found = {r["reason"]: r for r in rows(con, "select reason, count(*) as lines, sum(value) as net from flagged where reason is not null group by reason")}
    steps = [{"key": k, "what": w, "done": d, "lines": found[k]["lines"], "net": found[k]["net"]} for k, (w, d) in REASONS.items()]

    # The checks that let someone trust the page.
    assert kept["lines"] + sum(s["lines"] for s in steps) == total["lines"], "rows do not reconcile"
    exact = con.execute("select (select sum(value) from flagged) = (select sum(value) from sales) + (select sum(value) from flagged where reason is not null)").fetchone()[0]
    assert exact, "money does not reconcile"
    assert con.execute("select sum(value) from flagged where reason = 'reversed'").fetchone()[0] == 0, "reversed orders must net to zero"
    assert con.execute("select count(*) from sales where price <= 0 or qty = 0 or ts is null").fetchone()[0] == 0
    assert con.execute("select count(*) from (select invoice from sales group by invoice having count(distinct country) > 1)").fetchone()[0] == 0, "an invoice has two countries"
    nameless = con.execute("select sum(value) filter (where customer is null) / sum(value) from sales").fetchone()[0]
    return {"raw": total, "kept": kept, "steps": steps, "nameless": round(float(nameless), 4)}


def main() -> None:
    con = duckdb.connect()
    raw = read_workbook(sys.argv[1] if len(sys.argv) > 1 else None)  # noqa: F841 (read by DuckDB)
    con.register("raw", raw.to_arrow())
    con.execute(LOAD)
    con.execute(FLAG)
    data = {"quality": quality(con), **build(con)}
    for key, market in data["markets"].items():
        gap = abs(sum(m["net"] for m in market["months"]) - sum(y["net"] for y in market["years"].values()))
        assert gap < 0.5, f"{key}: months and years disagree by {gap}"
    split = data["markets"]["uk"]["years"]["y2"]["net"] + data["markets"]["intl"]["years"]["y2"]["net"]
    assert abs(split - data["markets"]["all"]["years"]["y2"]["net"]) < 0.05, "markets do not add up"
    payload = json.dumps(data, separators=(",", ":"), ensure_ascii=False)
    (HERE / "dashboard" / "data.json").write_text(payload, encoding="utf-8")
    # One file, no server and no outside requests: it opens straight from an email attachment.
    fonts = "".join(
        f'@font-face{{font-family:"IBM Plex Sans";font-weight:{f.stem[-3:]};font-display:block;'
        f'src:url(data:font/woff2;base64,{base64.b64encode(f.read_bytes()).decode()}) format("woff2")}}'
        for f in sorted((HERE / "dashboard" / "fonts").glob("*.woff2")))
    page = (HERE / "dashboard" / "template.html").read_text(encoding="utf-8")
    page = page.replace("/*FONTS*/", fonts).replace("/*DATA*/null", payload.replace("</", "<\\/"))
    (HERE / "dashboard" / "index.html").write_text(page, encoding="utf-8")
    q = data["quality"]
    print(f"raw {q['raw']['lines']:,} rows, kept {q['kept']['lines']:,}; all checks passed")
    for s in q["steps"]:
        print(f"  {s['lines']:>7,}  {s['net']:>14,.2f}  {s['what']}")


if __name__ == "__main__":
    main()
