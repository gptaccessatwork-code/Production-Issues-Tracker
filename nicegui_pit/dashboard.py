"""Native Excel dashboard for the rolling three-month SPS export."""

from collections import Counter
from math import ceil

from openpyxl.chart import BarChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.data_source import AxDataSource, NumData, NumVal, StrData, StrRef, StrVal
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.drawing.text import CharacterProperties, Font as DrawingFont, Paragraph, ParagraphProperties
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


TEAL = "007C98"
BLUE = "185A91"
INK = "163C60"
PALE = "E8F1F8"
WHITE = "FFFFFF"
MONTH_COLORS = ("185A91", "007C98", "66A9CA")
SHORT_CATEGORIES = {
    "BOM Error": "BOM", "Document Discrepancy": "Doc disc.", "Document Error": "Doc err.",
    "Missing Document": "Missing", "Design Error": "Design", "Request for Deviation": "Deviation",
}


def _style(cell, fill=WHITE, color=INK, *, size=10, bold=False, center=False, wrap=False):
    cell.font = Font(name="Verdana", size=size, color=color, bold=bold)
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.alignment = Alignment(horizontal="center" if center else "left", vertical="center", wrap_text=wrap)


def _band(ws, first, last, value, **style):
    ws.merge_cells(f"{first}:{last}")
    for row in ws[f"{first}:{last}"]:
        for cell in row:
            _style(cell, **style)
    ws[first] = value


def _text(cell, value):
    cell.value = value
    cell.data_type = "s"


def _chart_text():
    font = CharacterProperties(latin=DrawingFont(typeface="Verdana"), sz=1000)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=font), endParaRPr=font)])


def _add_chart(ws, title, chart_type, anchor, labels_column, first_row, labels, series_specs):
    chart = BarChart(barDir=chart_type, grouping="clustered", gapWidth=100, overlap=0)
    chart.title = title
    chart.title.overlay = False
    chart.title.txPr = _chart_text()
    chart.visible_cells_only = False  # Chart sources are hidden to keep the dashboard compact.
    chart.x_axis.delete = chart.y_axis.delete = False
    chart.x_axis.tickLblPos = chart.y_axis.tickLblPos = "nextTo"
    chart.x_axis.tickLblSkip = 1
    chart.x_axis.txPr, chart.y_axis.txPr = _chart_text(), _chart_text()
    chart.y_axis.scaling.min = 0
    chart.y_axis.numFmt = "0"
    chart.y_axis.majorUnit = max(1, ceil(max(max(values) for _, _, values, _ in series_specs) / 6))
    chart.y_axis.crossBetween = "between"
    gridline = GraphicalProperties()
    gridline.line.solidFill = "D9E3ED"
    chart.y_axis.majorGridlines = ChartLines(spPr=gridline)
    chart.legend = chart.legend if len(series_specs) > 1 else None
    if chart.legend:
        chart.legend.position = "b"
        chart.legend.overlay = False
        chart.legend.txPr = _chart_text()
    if chart_type == "bar":
        chart.x_axis.axPos, chart.y_axis.axPos = "l", "b"
        chart.x_axis.scaling.orientation = "maxMin"
        chart.y_axis.crosses = "max"
    else:
        chart.x_axis.axPos, chart.y_axis.axPos = "b", "l"
    last_row = first_row + len(labels) - 1
    category_ref = Reference(ws, min_col=labels_column, min_row=first_row, max_row=last_row)
    categories = AxDataSource(strRef=StrRef(f=str(category_ref), strCache=StrData(
        ptCount=len(labels), pt=[StrVal(idx=i, v=label) for i, label in enumerate(labels)],
    )))
    for i, (name, column, values, color) in enumerate(series_specs):
        chart.add_data(Reference(ws, min_col=column, min_row=first_row, max_row=last_row))
        series = chart.series[i]
        series.title = SeriesLabel(v=name)
        series.cat = categories
        series.val.numRef.numCache = NumData(
            formatCode="0", ptCount=len(values), pt=[NumVal(idx=j, v=value) for j, value in enumerate(values)],
        )
        series.graphicalProperties.solidFill = color
        series.graphicalProperties.line.noFill = True
    left, top, right, bottom = anchor
    chart.anchor = TwoCellAnchor(_from=AnchorMarker(col=left, row=top), to=AnchorMarker(col=right, row=bottom))
    ws.add_chart(chart)


def add_sps_dashboard(wb, months, today, counts, known_families, known_categories):
    combined = Counter()
    for tracker_counts in counts.values():
        combined.update(tracker_counts)
    families = sorted(set(known_families) | {family for _, family, _ in combined})
    categories = [*known_categories, *sorted({category for _, _, category in combined} - set(known_categories))]
    keys = [month.strftime("%Y-%m") for month in months]
    labels = [month.strftime("%b %Y") for month in months]
    labels[-1] += " MTD"
    end_column = 9 + len(categories)
    end_letter = get_column_letter(end_column)
    total_row = 27 + len(families)
    observations_row = total_row + 3
    last_row = observations_row + 3
    tracker_row = total_row + 2
    tracker_cell = f"M{tracker_row}"
    tracker_reference = f"$M${tracker_row}"

    ws = wb.create_sheet("Dashboard")
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.print_options.horizontalCentered = True
    ws.print_area = f"A1:{end_letter}{last_row}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
    for column in range(1, end_column + 1):
        ws.column_dimensions[get_column_letter(column)].width = 11
    for row in range(1, last_row + 1):
        ws.row_dimensions[row].height = 17
    ws.row_dimensions[26].height = 31
    _band(ws, "A1", f"{end_letter}2", "Ichor SPS - 3-month trend", fill=TEAL, color=WHITE, size=16, bold=True)
    _band(ws, "A3", f"{end_letter}3",
          f"{months[0]:%b %Y} – {months[-1]:%b %Y}  |  {months[-1]:%B} MTD through {today:%d %b}",
          fill=PALE)
    _band(ws, f"I{tracker_row}", f"L{tracker_row}", "Tracker view", bold=True)
    _band(ws, tracker_cell, f"{end_letter}{tracker_row}", "Both", fill=PALE, center=True)
    scope = DataValidation(type="list", formula1='"Both,' + ",".join(counts) + '"', showErrorMessage=True)
    scope.error = "Select a tracker from the list."
    ws.add_data_validation(scope)
    scope.add(tracker_cell)

    helpers = end_column + 2
    raw = helpers + 9
    raw_total = raw + 3 + len(categories)
    for column in range(end_column + 1, raw_total + 1):
        ws.column_dimensions[get_column_letter(column)].hidden = True
    first_raw_row = 2
    raw_row = first_raw_row
    for tracker, tracker_counts in counts.items():
        for family_id, family in enumerate(families, 1):
            for month_key in keys:
                ws.cell(raw_row, raw, tracker)
                ws.cell(raw_row, raw + 1, family_id)
                ws.cell(raw_row, raw + 2, month_key)
                for column, category in enumerate(categories, raw + 3):
                    ws.cell(raw_row, column, tracker_counts.get((month_key, family, category), 0))
                ws.cell(raw_row, raw_total, f"=SUM({get_column_letter(raw + 3)}{raw_row}:{get_column_letter(raw_total - 1)}{raw_row})")
                raw_row += 1

    def source(column):
        letter = get_column_letter(column)
        return f"${letter}${first_raw_row}:${letter}${raw_row - 1}"

    def total_for(column, *filters):
        args = [source(column), source(raw), f'IF({tracker_reference}="Both","*",{tracker_reference})']
        for filter_column, value in filters:
            args.extend((source(filter_column), value))
        return f"=SUMIFS({','.join(args)})"

    monthly_totals = [sum(combined[month_key, family, category] for family in families for category in categories)
                      for month_key in keys]
    for row, (label, month_key) in enumerate(zip(labels, keys), 2):
        ws.cell(row, helpers, label)
        ws.cell(row, helpers + 1, total_for(raw_total, (raw + 2, f'"{month_key}"')))
    month_values = get_column_letter(helpers + 1)
    for left, right, title, formula in [
        ("A", "D", "TOTAL SPS", f"=SUM({month_values}2:{month_values}4)"),
        ("E", "H", months[0].strftime("%B").upper(), f"={month_values}2"),
        ("I", "L", months[1].strftime("%B").upper(), f"={month_values}3"),
        ("M", end_letter, months[2].strftime("%B").upper() + " MTD", f"={month_values}4"),
    ]:
        _band(ws, f"{left}5", f"{right}5", title, fill=BLUE, color=WHITE, bold=True)
        _band(ws, f"{left}6", f"{right}8", formula, fill=PALE, size=24, bold=True, center=True)

    _band(ws, "I25", f"{end_letter}25", "ISSUE CONCENTRATION | 3 MONTHS", fill=BLUE, color=WHITE, bold=True)
    for column, heading in enumerate(["Family", *(SHORT_CATEGORIES.get(x, x) for x in categories)], 9):
        cell = ws.cell(26, column)
        _text(cell, heading)
        _style(cell, PALE, bold=True, wrap=True, center=column > 9)
    family_counts = [[] for _ in keys]
    for i, family in enumerate(families):
        chart_row = i + 2
        family_cell = ws.cell(i + 27, 9)
        _text(family_cell, family)
        _style(family_cell, wrap=True)
        if len(family) > 10:
            ws.row_dimensions[i + 27].height = 28
        _text(ws.cell(chart_row, helpers + 2), family)
        family_id = str(i + 1)
        for month_index, month_key in enumerate(keys):
            ws.cell(chart_row, helpers + 3 + month_index,
                    total_for(raw_total, (raw + 1, family_id), (raw + 2, f'"{month_key}"')))
            family_counts[month_index].append(sum(combined[month_key, family, category] for category in categories))
        for column, _ in enumerate(categories):
            cell = ws.cell(i + 27, column + 10, total_for(raw + 3 + column, (raw + 1, family_id)))
            _style(cell, center=True)

    ws.conditional_formatting.add(
        f"J27:{end_letter}{total_row - 1}",
        ColorScaleRule(start_type="min", start_color=WHITE, mid_type="percentile", mid_value=50,
                       mid_color="B5D2EA", end_type="max", end_color="7EAED4"),
    )
    ws.cell(total_row, 9, "Total")
    ws.cell(total_row + 1, 9, "Share")
    issue_totals = []
    for i, category in enumerate(categories):
        column = i + 10
        letter = get_column_letter(column)
        ws.cell(total_row, column, f"=SUM({letter}27:{letter}{total_row - 1})")
        ws.cell(total_row + 1, column, f"=IFERROR({letter}{total_row}/$A$6,0)").number_format = "0.0%"
        chart_row = i + 2
        _text(ws.cell(chart_row, helpers + 6), category)
        ws.cell(chart_row, helpers + 7, f"={letter}{total_row}")
        issue_totals.append(sum(combined[key, family, category] for key in keys for family in families))
    for row in (total_row, total_row + 1):
        for column in range(9, end_column + 1):
            _style(ws.cell(row, column), PALE, bold=row == total_row, center=column > 9)

    _band(ws, f"I{observations_row}", f"{end_letter}{observations_row}", "KEY OBSERVATIONS",
          fill=TEAL, color=WHITE, bold=True)
    previous, latest_complete = months[:2]
    obs = [
        f'="BOM errors: "&J{total_row}&" of "&A6&" SPS ("&TEXT(J{total_row + 1},"0.0%")&")"',
        f'=IF(E6=0,"{latest_complete:%B} vs {previous:%B}: no baseline",'
        f'"{latest_complete:%B} vs {previous:%B}: "&TEXT((I6-E6)/E6,"+0.0%;-0.0%;0.0%"))',
        f"{months[-1]:%B} is month-to-date.",
    ]
    for row, value in enumerate(obs, observations_row + 1):
        _band(ws, f"I{row}", f"{end_letter}{row}", value, fill=PALE, wrap=True)
    _add_chart(ws, "Overall monthly SPS trend", "col", (0, 9, 8, 24), helpers, 2, labels,
               [("SPS", helpers + 1, monthly_totals, TEAL)])
    _add_chart(ws, "SPS by product family", "col", (8, 9, end_column, 24), helpers + 2, 2, families,
               [(label, helpers + 3 + i, family_counts[i], MONTH_COLORS[i]) for i, label in enumerate(labels)])
    _add_chart(ws, "SPS by issue type", "bar", (0, 24, 8, last_row), helpers + 6, 2, categories,
               [("SPS", helpers + 7, issue_totals, BLUE)])
