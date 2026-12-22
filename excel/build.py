"""Build excel/Sales.xlsx: the clean data, pivot tables, slicers and a one-page dashboard.

    python powerbi/export.py    # first: writes the clean tables
    python excel/build.py       # needs Excel on Windows

Before saving, it clicks every market and every country in the slicers and compares the
numbers on the page with SQL. If one differs, nothing is saved.
"""
import re
import zipfile
from datetime import date
from pathlib import Path

import duckdb
import pythoncom
import win32com.client

HERE = Path(__file__).parent
TABLES = (HERE.parent / "powerbi" / "data").as_posix()
OUT = HERE / "Sales.xlsx"

NOW, BEFORE = "Last 12 months", "12 months before"
TOP = 10
FONT = "Arial"
PAGE, SURFACE, INK, INK2, LINE = "F6F7F8", "FFFFFF", "191919", "5F6368", "E4E6E8"
BLUE, GREY, IDLE, GOOD, BAD = "257DE0", "858B91", "C9CDD1", "006C10", "B3282A"
POUNDS = '[>=1000000]£0.00,,"M";[>=1000]£0,"K";£0'
AXIS = '[>=1000000]£0.0,,"M";[>=1000]£0,"K";£0'
MISSING = pythoncom.Missing


def rgb(colour: str) -> int:
    """Excel stores colours as blue-green-red."""
    return int(colour[4:6] + colour[2:4] + colour[0:2], 16)


def serial(day: date) -> int:
    return (day - date(1899, 12, 30)).days


# ---------------------------------------------------------------- data

DATA = f"""
    select cast(date_trunc('month', s.date) as date), market, s.country, p.product, sum(quantity),
           sum(value)::double, coalesce(-sum(value) filter (quantity < 0), 0)::double
    from '{TABLES}/sales.parquet' s
    join '{TABLES}/countries.parquet' c using (country)
    join '{TABLES}/products.parquet' p using (code)
    group by all order by 1, 2, 3, 4"""
ORDERS = f"""
    select cast(date_trunc('month', date) as date), country, count(distinct invoice)
    from '{TABLES}/sales.parquet' where quantity > 0 group by all order by 1, 2"""
CLEANING = f"select problem, lines, value::double, done from '{TABLES}/cleaning.parquet' order by step"
# The same numbers as the page, straight from the sales lines: to check the workbook.
TRUTH = f"""
    with s as (select *, case when date >= '2011-12-01' then 'later' when date >= '2010-12-01' then 'now' else 'before' end as period
               from '{TABLES}/sales.parquet' join '{TABLES}/countries.parquet' using (country)),
         a as (select market, country, period, sum(value) as net, count(distinct invoice) filter (quantity > 0) as orders,
                      coalesce(-sum(value) filter (quantity < 0), 0) as returned
               from s group by grouping sets ((period), (market, period), (country, period)))
    select coalesce(country, market, 'All'), max(net) filter (period = 'now')::double, max(net) filter (period = 'before')::double,
           max(orders) filter (period = 'now'), max(orders) filter (period = 'before'), max(returned) filter (period = 'now')::double
    from a group by 1"""


def fill_sheet(ws, name: str, headers: list[str], rows: list[tuple], formats: dict[int, str], extra: dict[str, str] | None = None):
    """Write the rows in blocks and turn them into an Excel table. `extra` adds calculated columns."""
    ws.Name = name
    width, block = len(headers), 20_000
    ws.Range(ws.Cells(1, 1), ws.Cells(1, width)).Value = [headers]
    clean = [tuple(serial(v) if isinstance(v, date) else v for v in row) for row in rows]
    for start in range(0, len(clean), block):
        part = clean[start:start + block]
        ws.Range(ws.Cells(start + 2, 1), ws.Cells(start + 1 + len(part), width)).Value = part
    table = ws.ListObjects.Add(1, ws.Range(ws.Cells(1, 1), ws.Cells(len(rows) + 1, width)), None, 1)
    table.Name, table.TableStyle = name, "TableStyleLight1"
    for header, formula in (extra or {}).items():
        column = table.ListColumns.Add()
        column.Name = header
        column.DataBodyRange.Formula = formula
    for column, pattern in formats.items():
        table.ListColumns(column).DataBodyRange.NumberFormat = pattern
    ws.Columns.AutoFit()
    for column in range(1, table.ListColumns.Count + 1):
        ws.Columns(column).ColumnWidth += 2
    return table


# ---------------------------------------------------------------- pivots

def pivot(cache, ws, cell: str, name: str, row: str, columns: bool = True, values=(("Net sales", "Net"),)):
    """One pivot table: `row` down the side and, if asked, the two periods across."""
    pt = cache.CreatePivotTable(ws.Range(cell), name)
    pt.ManualUpdate = True
    pt.PivotFields(row).Orientation = 1
    for source, label in values:
        pt.AddDataField(pt.PivotFields(source), label, -4157).NumberFormat = "#,##0.00"
    if columns:
        period = pt.PivotFields("Period")
        period.Orientation = 2
        period.ShowAllItems = True  # both columns stay, even for a country that stopped buying
        for item in period.PivotItems():
            item.Visible = item.Name in (NOW, BEFORE)
        period.PivotItems(NOW).Position = 1
    pt.RowAxisLayout(1)
    pt.RowGrand = pt.ColumnGrand = pt.HasAutoFormat = False
    pt.NullString = "0"
    pt.TableStyle2 = "PivotStyleLight1"
    pt.ManualUpdate = False
    return pt


def build_pivots(wb, ws):
    ws.Name = "Pivots"
    ws.Range("A1").Value = "The pivot tables behind the dashboard. The slicers filter all of them except Countries, which always shows every country outside the UK."
    ws.Range("A1").Font.Color = rgb(INK2)
    cache = wb.PivotCaches().Create(1, "Data")
    made = {
        "months": pivot(cache, ws, "A6", "Months", "Month no."),
        "totals": pivot(cache, ws, "F6", "Totals", "Period", columns=False, values=(("Net sales", "Net"), ("Returned", "Sent back"))),
        "visible": pivot(cache, ws, "K6", "Visible countries", "Country", columns=False),
        "countries": pivot(cache, ws, "N6", "Countries", "Country"),
        "products": pivot(cache, ws, "S6", "Products", "Product"),
    }
    market = made["countries"].PivotFields("Market")
    market.Orientation = 3
    market.CurrentPage = "International"
    for name in ("countries", "products"):  # best sellers first, by the last 12 months
        pt = made[name]
        pt.PivotFields("Country" if name == "countries" else "Product").AutoSort(2, "Net", pt.PivotColumnAxis.PivotLines(1), 1)
    ws.Columns("A:W").AutoFit()
    ws.Columns("A").ColumnWidth = 12
    return made


# ---------------------------------------------------------------- numbers behind the page

def build_numbers(ws):
    """Plain formulas between the pivots and the page, so every figure can be traced."""
    ws.Name = "Numbers"
    put = lambda cell, value: setattr(ws.Range(cell), "Formula", value)
    pick = lambda at, field, item, period, value="Net": f'IFERROR(GETPIVOTDATA("{value}",Pivots!{at},"{field}",{item},"Period","{period}"),0)'
    label = lambda value, change, before: (f'"£"&IF({value}>=1000,ROUND({value}/1000,0)&"K",ROUND({value},0))'
                                           f'&IF({before}<=0,"  new",IF({change}>=0,"  ▲ ","  ▼ ")&ROUND(ABS({change})*100,0)&"%")')
    put("A1", "What the dashboard shows, one step before the page. Everything here is a formula.")

    ws.Range("A3:G3").Value = [["Headline", NOW, BEFORE, "Change", "", "", ""]]
    total = lambda period, value: f'IFERROR(GETPIVOTDATA("{value}",Pivots!$F$6,"Period","{period}"),0)'
    orders = lambda start, end: (f'=SUMPRODUCT(SUMIFS(Orders[Orders],Orders[Country],Pivots!$K$7:$K$90,'
                                 f'Orders[Month],">"&EDATE(LastMonth,{start}),Orders[Month],"<="&EDATE(LastMonth,{end})))')
    for row, name in enumerate(("Net sales", "Orders", "Average order", "Returned"), 4):
        put(f"A{row}", name)
    put("B4", "=" + total(NOW, "Net")); put("C4", "=" + total(BEFORE, "Net"))
    put("B5", orders(-12, 0)); put("C5", orders(-24, -12))
    put("B6", "=IFERROR(B4/B5,0)"); put("C6", "=IFERROR(C4/C5,0)")
    for column, period in (("B", NOW), ("C", BEFORE)):
        put(f"{column}7", f'=IFERROR({total(period, "Sent back")}/({total(period, "Net")}+{total(period, "Sent back")}),0)')
    for row in (4, 5, 6):
        put(f"D{row}", f'=IF(C{row}<=0,"",B{row}/C{row}-1)')
    put("D7", "=(B7-C7)*100")

    ws.Range("A10:E10").Value = [["Position", "Month", NOW, BEFORE, "Three months in a row"]]
    for n in range(1, 13):
        row = 10 + n
        put(f"A{row}", n)
        put(f"B{row}", f"=EDATE(LastMonth,A{row}-12)")
        put(f"C{row}", "=" + pick("$A$6", "Month no.", f"$A{row}", NOW))
        put(f"D{row}", "=" + pick("$A$6", "Month no.", f"$A{row}", BEFORE))
        put(f"E{row}", f"=SUM(C{row}:C{row + 2})" if n <= 10 else "")

    for first, title, source, column in ((26, "Product", "$S$6", "S"), (40, "Country outside the UK", "$N$6", "N")):
        ws.Range(f"A{first - 1}:H{first - 1}").Value = [["Place", title, NOW, BEFORE, "Change", "Label", "Selected", "Room for the labels"]]
        field = title.split()[0]
        for n in range(1, TOP + 1):
            row = first + n - 1
            put(f"A{row}", n)
            put(f"B{row}", f'=IF(Pivots!{column}{7 + n}="","",Pivots!{column}{7 + n})')
            put(f"C{row}", "=" + pick(source, field, f"$B{row}", NOW))
            put(f"D{row}", "=" + pick(source, field, f"$B{row}", BEFORE))
            put(f"E{row}", f'=IF(D{row}<=0,"",C{row}/D{row}-1)')
            put(f"F{row}", f'=IF(OR(B{row}="",C{row}<=0),"",{label(f"C{row}", f"E{row}", f"D{row}")})')
            put(f"G{row}", f"=IF(COUNTIF(Pivots!$K$7:$K$90,B{row})>0,C{row},0)" if field == "Country" else "")
        put(f"H{first}", f"=MAX(C{first}:C{first + TOP - 1})*1.45")

    months = "{" + ",".join(f'"{m}"' for m in ("January February March April May June July August September October November December").split()) + "}"
    named = lambda cell: f"INDEX({months},MONTH({cell}))"
    ws.Range("A53").Value = "Titles"
    put("A54", f'="Sales, "&{named("EDATE(LastMonth,-11)")}&" "&YEAR(EDATE(LastMonth,-11))&" to "&{named("LastMonth")}&" "&YEAR(LastMonth)')
    best = "MATCH(MAX(E11:E20),E11:E20,0)"
    put("A55", f'=IF(B4<=0,"No sales with this filter",{named(f"INDEX(B11:B20,{best})")}&" to "&{named(f"INDEX(B13:B22,{best})")}&" bring "&ROUND(MAX(E11:E20)/B4*100,0)&"% of the year")')
    put("A56", '=IF(OR(B26="",C26<=0),"No sales with this filter",B26&" leads the best sellers")')
    abroad = lambda column: f"SUM(Pivots!${column}$8:${column}$90)"
    put("A57", f'="Outside the UK, sales "&IF({abroad("O")}>={abroad("P")},"grew ","fell ")&ROUND(ABS({abroad("O")}/{abroad("P")}-1)*100,0)&"%"')
    put("A58", '="Difference between these sales and the original file: £"&ROUND(ABS(Difference),2)&". See the Cleaning sheet."')

    ws.Range("B4:C4,B6:C6,C11:E22,C26:D35,C40:D49,G40:H49,H26").NumberFormat = "#,##0.00"
    ws.Range("B5:C5").NumberFormat = "#,##0"
    ws.Range("B7:C7,D4:D6,E26:E35,E40:E49").NumberFormat = "0.0%"
    ws.Range("D7").NumberFormat = '0.0" pts"'
    ws.Range("B11:B22").NumberFormat = "mmm"
    ws.Range("A3:G3,A10:G10,A25:H25,A39:H39,A53").Font.Bold = True
    ws.Range("B3:D3,C10:E10,C25:E25,G25:H25,C39:E39,G39:H39").HorizontalAlignment = -4152
    ws.Range("A11:B22,A26:A35,A40:A49").HorizontalAlignment = -4131
    ws.Range("F25:F49").IndentLevel = 1
    ws.Range("A1").Font.Color = rgb(INK2)
    for column, width in zip("ABCDEFGH", (16, 34, 18, 18, 22, 18, 14, 20)):
        ws.Columns(column).ColumnWidth = width


def build_cleaning(wb, ws, rows):
    """How the file as it came turns into the sales on the page, to the penny."""
    ws.Name = "Cleaning"
    ws.Range("A1").Value = "From the original file to the sales on the dashboard"
    ws.Range("A1").Font.Size, ws.Range("A1").Font.Bold = 14, True
    ws.Range("A3:D3").Value = [["What was wrong", "Lines", "Value", "What was done"]]
    last = 3 + len(rows)
    ws.Range(f"A4:D{last}").Value = rows
    ws.Range(f"A{last + 1}").Value = "The file as it came"
    ws.Range(f"B{last + 1}").Formula = f"=SUM(B4:B{last})"
    ws.Range(f"C{last + 1}").Formula = f"=SUM(C4:C{last})"
    ws.Range(f"D{last + 1}").Value = "Adds up to the original workbook"
    ws.Range(f"A{last + 3}").Value = "Net sales in the Data sheet"
    ws.Range(f"C{last + 3}").Formula = "=SUM(Data[Net sales])"
    ws.Range(f"A{last + 4}").Value = "Difference"
    ws.Range(f"C{last + 4}").Formula = f"=ROUND(C{last}-C{last + 3},2)"
    wb.Names.Add("Difference", f"=Cleaning!$C${last + 4}")
    ws.Range(f"B4:B{last + 1}").NumberFormat = "#,##0"
    ws.Range(f"C4:C{last + 4}").NumberFormat = "£#,##0.00;-£#,##0.00"
    ws.Range(f"A3:D3,A{last}:D{last + 1},A{last + 4}:C{last + 4}").Font.Bold = True
    ws.Range("B3:C3").HorizontalAlignment = -4152
    ws.Range(f"D3:D{last + 1}").IndentLevel = 1
    for cells in ("A3:D3", f"A{last + 1}:D{last + 1}"):
        edge = ws.Range(cells).Borders(9)
        edge.LineStyle, edge.Color = 1, rgb(IDLE)
    for column, width in zip("ABCD", (62, 14, 20, 38)):
        ws.Columns(column).ColumnWidth = width


# ---------------------------------------------------------------- the page

def chart(ws, kind: int, area, series, *, gap=None):
    """An empty chart over `area`, with the given series and nothing decorative."""
    shape = ws.Shapes.AddChart2(-1, kind, area.Left + 4, area.Top, area.Width - 8, area.Height - 4, False)
    ch = shape.Chart
    while ch.SeriesCollection().Count:
        ch.SeriesCollection(1).Delete()
    for name, names, values, colour in series:
        s = ch.SeriesCollection().NewSeries()
        s.Name, s.XValues, s.Values = name, f"=Numbers!{names}", f"=Numbers!{values}"
        s.Format.Fill.ForeColor.RGB = s.Format.Line.ForeColor.RGB = rgb(colour)
    ch.HasTitle = True  # Excel names a chart after its only series unless a title was there and was removed
    ch.HasTitle = ch.HasLegend = False
    ch.ChartArea.Format.Fill.Visible = ch.ChartArea.Format.Line.Visible = ch.PlotArea.Format.Fill.Visible = False
    ch.ChartArea.Font.Name, ch.ChartArea.Font.Size, ch.ChartArea.Font.Color = FONT, 9, rgb(INK2)
    if gap is not None:
        ch.ChartGroups(1).GapWidth, ch.ChartGroups(1).Overlap = gap, 100
    shape.Placement = 1
    return shape, ch


def bars(ws, area, first: int, name: str, note: str, highlight: bool):
    last = first + TOP - 1
    series = [("All", f"$B${first}:$B${last}", f"$C${first}:$C${last}", IDLE if highlight else BLUE)]
    if highlight:
        series.append(("Selected", f"$B${first}:$B${last}", f"$G${first}:$G${last}", BLUE))
    series.append(("Room", f"$B${first}:$B${last}", f"$H${first}:$H${last}", SURFACE))
    shape, ch = chart(ws, 57, area, series, gap=45)
    ch.SeriesCollection(len(series)).Format.Fill.Visible = False  # longer than any bar: keeps the labels inside
    shape.Name, shape.AlternativeText = name, note
    names, values = ch.Axes(1), ch.Axes(2)
    names.ReversePlotOrder, names.MajorTickMark = True, -4142
    names.Format.Line.Visible = False
    names.TickLabels.Font.Color = rgb(INK)
    names.TickLabelSpacing = 1
    values.HasMajorGridlines, values.TickLabelPosition = False, -4142
    values.Format.Line.Visible = False
    values.MinimumScale = 0
    s = ch.SeriesCollection(1)
    s.HasDataLabels = True
    text = s.DataLabels()
    text.Format.TextFrame2.TextRange.InsertChartField(7, f"=Numbers!$F${first}:$F${last}")
    text.ShowRange, text.ShowValue, text.Position = True, False, 2
    text.Font.Color, text.Font.Size = rgb(INK), 9


def slicer_style(wb):
    style = wb.TableStyles.Add("Report")
    style.ShowAsAvailableSlicerStyle, style.ShowAsAvailableTableStyle = True, False
    paint = {0: (SURFACE, INK, LINE), 1: (SURFACE, INK, None), 28: (SURFACE, INK, LINE), 29: (SURFACE, GREY, LINE), 30: (INK, SURFACE, INK),
             31: (IDLE, INK, IDLE), 32: ("E6F1FE", INK, BLUE), 33: ("333333", SURFACE, "333333"), 34: (SURFACE, GREY, LINE), 35: (IDLE, INK, IDLE)}
    for element, (back, ink, edge) in paint.items():
        part = style.TableStyleElements(element)
        part.Interior.Color, part.Font.Color = rgb(back), rgb(ink)
        if edge:
            for side in (7, 8, 9, 10):
                part.Borders(side).LineStyle, part.Borders(side).Color = 1, rgb(edge)
    style.TableStyleElements(1).Font.Bold = True


def build_page(wb, ws, pivots):
    ws.Name = "Dashboard"
    ws.Cells.Interior.Color = rgb(PAGE)
    ws.Cells.Font.Color = rgb(INK)
    widths = {"A": 1.7, **{c: 11 for c in "BCDEFG"}, "H": 1.7, **{c: 11 for c in "IJKLMN"}, "O": 1.7, "P": 24, "Q": 1.7}
    for column, width in widths.items():
        ws.Columns(column).ColumnWidth = width
    heights = {1: 8, 2: 27, 3: 16, 4: 9, 5: 26, 6: 32, 7: 12, 8: 9, 9: 28, 10: 15, 21: 9, 22: 28, 23: 15, 38: 9, 39: 15, 40: 6}
    for row in range(1, 41):
        ws.Rows(row).RowHeight = heights.get(row, 14)

    for cells in ("B5:N7", "B9:N20", "B22:G37", "I22:N37"):
        card = ws.Range(cells)
        card.Interior.Color = rgb(SURFACE)
        for side in (7, 8, 9, 10):
            card.Borders(side).LineStyle, card.Borders(side).Color = 1, rgb(LINE)

    text = {"B2": ("=Numbers!A54", 18, True, INK), "B3": ("UK online gift retailer, compared with the 12 months before. Pick a market or a country on the right.", 10, False, INK2),
            "B9": ("=Numbers!A55", 12, True, INK), "B22": ("=Numbers!A56", 12, True, INK), "I22": ("=Numbers!A57", 12, True, INK),
            "B23": ("Net sales in the last 12 months and change against the 12 before", 9, False, INK2),
            "I23": ("Net sales and change. Grey: outside your selection", 9, False, INK2),
            "B39": ("=Numbers!A58", 9, False, INK2), "P2": ("Last month shown", 9, False, INK2)}
    for cell, (value, size, bold, colour) in text.items():
        c = ws.Range(cell)
        c.Formula, c.Font.Size, c.Font.Bold, c.Font.Color = value, size, bold, rgb(colour)
    ws.Range("B9,B22,I22,P2").VerticalAlignment = -4107
    ws.Range("B9:B10,B22:B23,I22:I23").IndentLevel = 1

    key = ws.Range("B10")  # the legend, in words
    key.Value = "● Last 12 months    ● 12 months before"
    key.Font.Size, key.Font.Color = 9, rgb(INK2)
    key._FlagAsMethod("Characters")
    key.Characters(1, 1).Font.Color, key.Characters(21, 1).Font.Color = rgb(BLUE), rgb(GREY)

    month = ws.Range("P3")
    month.NumberFormat, month.HorizontalAlignment = "mmmm yyyy", -4131
    month.Font.Color, month.Interior.Color, month.Font.Bold = rgb("0000FF"), rgb("FFFFCC"), True
    for side in (7, 8, 9, 10):
        month.Borders(side).LineStyle, month.Borders(side).Color = 1, rgb(IDLE)
    month.Validation.Add(4, 1, 7, "=EDATE(MIN(Orders!$A:$A),23)")
    month.Validation.InputTitle, month.Validation.InputMessage = "Last month shown", "After adding new months to Data and Orders, type the first day of the last full month and press Data > Refresh All. The whole page moves."
    month.Validation.ErrorMessage = "The page needs 24 months of sales up to this month."

    for (label, value, change), row, pattern, good_up in ((("B", "C", "D"), 4, POUNDS, True), (("E", "F", "G"), 5, "#,##0", True),
                                                         (("I", "J", "K"), 6, "£#,##0", True), (("L", "M", "N"), 7, "0.0%", False)):
        name, number, moved = ws.Range(f"{label}5"), ws.Range(f"{label}6:{value}6"), ws.Range(f"{change}6")
        name.Formula, name.Font.Color, name.VerticalAlignment, name.IndentLevel = f"=Numbers!A{row}", rgb(INK2), -4107, 1
        number.Merge()
        number.Formula, number.NumberFormat = f"=Numbers!B{row}", pattern
        number.Font.Size, number.Font.Bold, number.HorizontalAlignment, number.IndentLevel, number.VerticalAlignment = 22, True, -4131, 1, -4108
        moved.Formula = f"=Numbers!D{row}"
        moved.NumberFormat = "▲ 0.0%;▼ 0.0%;0.0%" if row != 7 else '▲ 0.0" pts";▼ 0.0" pts";0.0" pts"'
        moved.Font.Bold, moved.HorizontalAlignment, moved.VerticalAlignment = True, -4131, -4108
        for sign, colour in ((">", GOOD if good_up else BAD), ("<", BAD if good_up else GOOD)):
            rule = moved.FormatConditions.Add(2, 0, f"=AND(ISNUMBER({change}6),ROUND({change}6,3){sign}0)")
            rule.Font.Color = rgb(colour)

    shape, ch = chart(ws, 65, ws.Range("B11:N20"), [(BEFORE, "$B$11:$B$22", "$D$11:$D$22", GREY), (NOW, "$B$11:$B$22", "$C$11:$C$22", BLUE)])
    shape.Name = "Sales by month"
    shape.AlternativeText = "Net sales by month: the last 12 months against the 12 before. The numbers are in the Numbers sheet."
    before, now = ch.SeriesCollection(1), ch.SeriesCollection(2)
    before.Format.Line.Weight, now.Format.Line.Weight = 1.5, 2.5
    before.MarkerStyle, now.MarkerStyle, now.MarkerSize = -4142, 8, 6
    now.MarkerBackgroundColor = now.MarkerForegroundColor = rgb(BLUE)
    months, pounds = ch.Axes(1), ch.Axes(2)
    months.CategoryType = 2
    months.TickLabels.NumberFormat = "mmm"
    months.Format.Line.ForeColor.RGB = rgb(IDLE)
    months.MajorTickMark = -4142
    pounds.TickLabels.NumberFormat, pounds.MinimumScale = AXIS, 0
    pounds.Format.Line.Visible = False
    pounds.HasMajorGridlines = True
    pounds.MajorGridlines.Format.Line.ForeColor.RGB = rgb(LINE)

    bars(ws, ws.Range("B24:G37"), 26, "Best sellers", "The ten products with the highest net sales in the last 12 months.", False)
    bars(ws, ws.Range("I24:N37"), 40, "Countries", "The ten countries outside the UK with the highest net sales in the last 12 months.", True)

    slicer_style(wb)
    side, caches = ws.Range("P5"), {}
    for field, top, bottom in (("Market", ws.Range("P5").Top, ws.Range("P8").Top), ("Country", ws.Range("P9").Top, ws.Range("P38").Top)):
        cache = wb.SlicerCaches.Add2(pivots["months"], field)
        for name in ("totals", "visible", "products"):
            cache.PivotTables.AddPivotTable(pivots[name])
        slicer = cache.Slicers.Add(ws, MISSING, field, field)
        slicer.Style, slicer.RowHeight = "Report", 17
        box = slicer.Shape
        box.Placement = 1
        box.Left, box.Top, box.Width, box.Height = side.Left, top, side.Width, bottom - top
        box.AlternativeText = f"Filter the page by {field.lower()}"
        caches[field] = cache
    return caches


# ---------------------------------------------------------------- checks

def check(numbers, caches, truth) -> int:
    """Click every filter and compare the page with SQL."""
    def compare(name):
        now, before, orders, orders_before, returned = (float(v or 0) for v in truth[name])
        seen = [numbers.Range(c).Value for c in ("B4", "C4", "B5", "C5", "B7")]
        sold = now + returned
        real = [now, before, orders, orders_before, returned / sold if sold else 0]
        assert all(abs(a - b) < 0.005 for a, b in zip(seen, real)), f"{name}: the page says {seen}, SQL says {real}"
        months = numbers.Range("C11:D22").Value
        assert abs(sum(m[0] for m in months) - now) < 0.005 and abs(sum(m[1] for m in months) - before) < 0.005, f"{name}: the months do not add up"

    compare("All")
    done = 1
    for field, cache in caches.items():
        items = list(cache.SlicerItems)
        for item in items[1:]:
            item.Selected = False
        for n, item in enumerate(items):  # one at a time: choose the next, let go of the one before
            item.Selected = True
            if n:
                items[n - 1].Selected = False
            compare(item.Name)
            done += 1
        cache.ClearManualFilter()
    compare("All")
    return done


def strip_paths(path: Path) -> None:
    """Excel writes the folder of whoever saved the file inside it. Take it out."""
    copy = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as source, zipfile.ZipFile(copy, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as target:
        for entry in source.infolist():
            data = source.read(entry)
            if entry.filename == "xl/workbook.xml":
                data = re.sub(rb"<mc:AlternateContent[^>]*>(?:(?!</mc:AlternateContent>).)*absPath.*?</mc:AlternateContent>", b"", data, flags=re.S)
            target.writestr(entry, data)
    copy.replace(path)


def main() -> None:
    con = duckdb.connect()
    data, orders, cleaning = (con.execute(q).fetchall() for q in (DATA, ORDERS, CLEANING))
    truth = {row[0]: row[1:] for row in con.execute(TRUTH).fetchall()}

    xl = win32com.client.DispatchEx("Excel.Application")
    try:
        xl.Visible = xl.DisplayAlerts = xl.ScreenUpdating = False
        wb = xl.Workbooks.Add(-4167)
        wb.Styles("Normal").Font.Name, wb.Styles("Normal").Font.Size = FONT, 10
        page = wb.Worksheets(1)
        sheets = [page]
        for _ in range(5):
            sheets.append(wb.Worksheets.Add(None, sheets[-1]))
        page, clean, data_sheet, orders_sheet, pivots_sheet, numbers = sheets

        page.Name = "Dashboard"
        page.Range("P3").Value = serial(date(2011, 11, 1))
        wb.Names.Add("LastMonth", "=Dashboard!$P$3")
        fill_sheet(data_sheet, "Data", ["Month", "Market", "Country", "Product", "Units", "Net sales", "Returned"], data,
                   {1: "mmm yyyy", 5: "#,##0", 6: "#,##0.00", 7: "#,##0.00"},
                   {"Period": f'=IF([@Month]>LastMonth,"Later",IF([@Month]>EDATE(LastMonth,-12),"{NOW}",IF([@Month]>EDATE(LastMonth,-24),"{BEFORE}","Earlier")))',
                    "Month no.": "=MOD(MONTH([@Month])-MONTH(LastMonth)-1,12)+1"})
        fill_sheet(orders_sheet, "Orders", ["Month", "Country", "Orders"], orders, {1: "mmm yyyy", 3: "#,##0"})
        build_cleaning(wb, clean, cleaning)
        pivots = build_pivots(wb, pivots_sheet)
        build_numbers(numbers)
        caches = build_page(wb, page, pivots)
        xl.Calculate()
        print(f"{len(data):,} rows of data. {check(numbers, caches, truth)} filters compared with SQL: all equal")

        for ws in sheets[1:]:
            ws.Activate()
            ws.Range("A1").Select()
            if ws.Name in ("Data", "Orders"):
                xl.ActiveWindow.SplitRow = 1
                xl.ActiveWindow.FreezePanes = True
            else:
                xl.ActiveWindow.DisplayGridlines = False
        page.Activate()
        xl.ActiveWindow.DisplayGridlines = xl.ActiveWindow.DisplayHeadings = False
        page.Range("A1").Select()
        setup = page.PageSetup
        setup.PrintArea, setup.Orientation, setup.Zoom = "$A$1:$Q$40", 2, False
        setup.FitToPagesWide = setup.FitToPagesTall = 1
        setup.CenterHorizontally = setup.CenterVertically = True
        wb.BuiltinDocumentProperties("Title").Value = "Retail sales dashboard"
        wb.RemovePersonalInformation = True
        OUT.unlink(missing_ok=True)
        wb.SaveAs(str(OUT), 51)
        wb.Close(False)
    finally:
        xl.Quit()
    strip_paths(OUT)
    print(f"{OUT.name}: {OUT.stat().st_size / 1e6:.1f} MB")


if __name__ == "__main__":
    main()
