"""Three-tab Excel dashboard. KPIs are live formulas over the Cleaned_Orders tab."""

import math
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, Cell
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.text import (
    CharacterProperties,
    Paragraph,
    ParagraphProperties,
)
from openpyxl.drawing.text import Font as DrawingFont
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import cm_to_EMU
from openpyxl.worksheet.worksheet import Worksheet

from ops_reporter import theme
from ops_reporter.analytics import (
    METRIC_DEFINITIONS,
    METRIC_LABELS,
    NON_REVENUE_STATUSES,
    Report,
)
from ops_reporter.config import ReportError

KPI_TAB = "Executive_KPIs"
ANOMALY_TAB = "Anomalies_Action_List"
ORDERS_TAB = "Cleaned_Orders"

MONEY = '"$"#,##0.00;-"$"#,##0.00'
COUNT = "#,##0"
PERCENT = "0.0%"
CHANGE = "+0.0%;-0.0%;0.0%"
ISO_DATE = "yyyy-mm-dd"

ORDER_HEADERS = [
    "period",
    "order_id",
    "order_date",
    "customer",
    "sku",
    "product",
    "category",
    "amount",
    "status",
]
ANOMALY_HEADERS = [
    "severity",
    "anomaly_type",
    "order_id",
    "period",
    "order_date",
    "customer",
    "amount",
    "status",
    "details",
    "recommended_action",
]

# Whole columns, so rows pasted below the table are counted too.
PERIOD = f"{ORDERS_TAB}!$A:$A"
CATEGORY = f"{ORDERS_TAB}!$G:$G"
AMOUNT = f"{ORDERS_TAB}!$H:$H"
STATUS = f"{ORDERS_TAB}!$I:$I"
COUNTS_AS_REVENUE = ",".join(f'{STATUS},"<>{status}"' for status in NON_REVENUE_STATUSES)

KPI_HEADER_ROW = 5
KPI_FIRST_ROW = KPI_HEADER_ROW + 1
WRAPPED_WIDTH = 46
DEFINITION_WIDTH = 72
LINE_HEIGHT = 15.5
WRAPPED_COLUMNS = {"customer", "details", "recommended_action"}

HAIRLINE = Side(style="thin", color=theme.RULE)
HEADER_FILL = PatternFill("solid", fgColor=theme.ACCENT)
TOTAL_FILL = PatternFill("solid", fgColor=theme.PANEL)


def write_workbook(report: Report, path: Path) -> None:
    workbook = Workbook()
    workbook.properties.creator = "Weekly Ops Reporter"
    workbook.properties.title = f"Weekly operations report, {report.as_of.isoformat()}"
    workbook.calculation.fullCalcOnLoad = True

    kpi_sheet = workbook.active
    kpi_sheet.title = KPI_TAB
    anomaly_sheet = workbook.create_sheet(ANOMALY_TAB)
    orders_sheet = workbook.create_sheet(ORDERS_TAB)

    _fill_orders(orders_sheet, report)
    _fill_anomalies(anomaly_sheet, report)
    _fill_kpis(kpi_sheet, report)

    for sheet in workbook:
        sheet.sheet_view.showGridLines = False
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToHeight = 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True

    try:
        workbook.save(path)
    except PermissionError:
        raise ReportError(f"{path} could not be written. Close it in Excel and retry.") from None


def _fill_kpis(sheet: Worksheet, report: Report) -> None:
    last_kpi_row = _fill_metrics(sheet, report)
    category_header_row = last_kpi_row + 2
    total_row = _fill_categories(sheet, report, category_header_row)
    last_audit_row = _fill_audit(sheet, report, total_row + 2)

    _autofit(sheet, first_row=KPI_HEADER_ROW)
    sheet.column_dimensions["E"].width = DEFINITION_WIDTH
    for row in range(KPI_FIRST_ROW, last_kpi_row + 1):
        _fit_row_height(sheet, row)
    sheet.freeze_panes = f"A{KPI_FIRST_ROW}"

    if report.categories:
        chart = _category_chart(sheet, category_header_row, total_row - 1)
        height = cm_to_EMU((last_audit_row - category_header_row + 1) * 0.55)
        chart.anchor = OneCellAnchor(
            _from=AnchorMarker(col=4, row=category_header_row - 1, colOff=cm_to_EMU(0.5)),
            ext=XDRPositiveSize2D(cm_to_EMU(13.5), height),
        )
        sheet.add_chart(chart)


def _fill_metrics(sheet: Worksheet, report: Report) -> int:
    first = KPI_FIRST_ROW
    sheet["A1"] = "Weekly operations report"
    sheet["A1"].font = _font(size=20, bold=True, color=theme.ACCENT)
    sheet.row_dimensions[1].height = 28
    sheet["A2"] = f"As of {report.as_of.isoformat()}"
    sheet["A2"].font = _font(color=theme.MUTED)
    sheet["A3"] = _headline_formula(f"$D${first}")
    sheet["A3"].font = _font(size=14, bold=True)
    sheet.row_dimensions[3].height = 22

    headers = ["Metric", "This week", "Previous week", "WoW change", "How it is calculated"]
    _write_header(sheet, KPI_HEADER_ROW, headers, right_aligned={2, 3, 4})
    formulas = {
        "total_revenue": ('=SUMIFS({amount},{period},"{week}",{counts})', MONEY),
        "order_count": ('=COUNTIFS({period},"{week}")', COUNT),
        "avg_order_value": (
            '=IFERROR(AVERAGEIFS({amount},{period},"{week}",{counts}),0)',
            MONEY,
        ),
        "fulfillment_rate_pct": (
            '=IFERROR(COUNTIFS({period},"{week}",{status},"SHIPPED")'
            '/COUNTIFS({period},"{week}"),0)',
            PERCENT,
        ),
    }
    for row, (metric, (formula, number_format)) in enumerate(formulas.items(), start=first):
        _write(sheet, row, 1, METRIC_LABELS[metric], bold=True)
        for column, week in ((2, "current"), (3, "previous")):
            cell = _write_formula(
                sheet,
                row,
                column,
                formula.format(
                    amount=AMOUNT,
                    period=PERIOD,
                    status=STATUS,
                    counts=COUNTS_AS_REVENUE,
                    week=week,
                ),
                number_format,
            )
            cell.font = _font(bold=column == 2)
        _write_formula(sheet, row, 4, _change_formula(row), CHANGE)
        _write(sheet, row, 5, METRIC_DEFINITIONS[metric], color=theme.MUTED, wrap=True)

    limit = report.revenue_drop_threshold_pct / 100
    sheet.conditional_formatting.add(
        f"D{first}",
        FormulaRule(
            formula=[f"AND(ISNUMBER($D${first}),$D${first}<-{limit})"],
            font=Font(color=theme.CAUTION, bold=True),
            fill=PatternFill("solid", bgColor=theme.CAUTION_TINT),
        ),
    )
    return first + len(formulas) - 1


def _fill_categories(sheet: Worksheet, report: Report, header_row: int) -> int:
    headers = ["Revenue by category", "This week", "Previous week", "WoW change"]
    _write_header(sheet, header_row, headers, right_aligned={2, 3, 4})
    first = header_row + 1
    for row, item in enumerate(report.categories, start=first):
        _write(sheet, row, 1, item.category)
        for column, week in ((2, "current"), (3, "previous")):
            formula = (
                f'=SUMIFS({AMOUNT},{PERIOD},"{week}",{CATEGORY},"="&$A{row},{COUNTS_AS_REVENUE})'
            )
            _write_formula(sheet, row, column, formula, MONEY)
        _write_formula(sheet, row, 4, _change_formula(row), CHANGE)

    total_row = first + len(report.categories)
    _write(sheet, total_row, 1, "Total", bold=True)
    for column in (2, 3):
        letter = get_column_letter(column)
        # With no categories the range would include the total itself.
        formula = f"=SUM({letter}{first}:{letter}{total_row - 1})" if report.categories else "=0"
        _write_formula(sheet, total_row, column, formula, MONEY).font = _font(bold=True)
    _write_formula(sheet, total_row, 4, _change_formula(total_row), CHANGE).font = _font(bold=True)
    for column in range(1, 5):
        sheet.cell(total_row, column).fill = TOTAL_FILL
    return total_row


def _fill_audit(sheet: Worksheet, report: Report, header_row: int) -> int:
    _write_header(sheet, header_row, ["Cleaning audit", "Rows"], right_aligned={2})
    audit = report.audit
    first = header_row + 1
    counts = [
        ("Rows read from both exports", audit.raw_rows),
        ("Blank rows dropped", audit.blank_rows_dropped),
        ("Duplicates removed", audit.duplicates_removed),
        ("Invalid rows quarantined", audit.invalid_rows_quarantined),
    ]
    for row, (label, value) in enumerate(counts, start=first):
        _write(sheet, row, 1, label)
        _write(sheet, row, 2, value, number_format=COUNT)

    clean_row = first + len(counts)
    _write(sheet, clean_row, 1, "Clean orders", bold=True)
    clean = _write_formula(sheet, clean_row, 2, f"=COUNTA({ORDERS_TAB}!$B:$B)-1", COUNT)
    clean.font = _font(bold=True)
    check_row = clean_row + 1
    _write(sheet, check_row, 1, "Every row accounted for")
    check = f'=IF(B{first}-SUM(B{first + 1}:B{clean_row - 1})=B{clean_row},"Yes","No")'
    _write_formula(sheet, check_row, 2, check, "General")
    return check_row


def _fill_anomalies(sheet: Worksheet, report: Report) -> None:
    _write_header(sheet, 1, ANOMALY_HEADERS, right_aligned={7})
    for row, item in enumerate(report.anomalies, start=2):
        for column, header in enumerate(ANOMALY_HEADERS, start=1):
            value = getattr(item, header)
            if header == "order_date":
                value = _as_date(value)
            _write(sheet, row, column, value, wrap=header in WRAPPED_COLUMNS)
        sheet.cell(row, 7).number_format = MONEY
        sheet.cell(row, 7).alignment = Alignment(horizontal="right", vertical="top", indent=1)
        color, tint = theme.SEVERITY_COLORS[item.severity]
        for column in (1, 2):
            sheet.cell(row, column).fill = PatternFill("solid", fgColor=tint)
            sheet.cell(row, column).font = _font(bold=True, color=color)
    if not report.anomalies:
        _write(sheet, 2, 1, "No anomalies this week.")
    _autofit(sheet)
    for row in range(2, sheet.max_row + 1):
        _fit_row_height(sheet, row)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.print_title_rows = "1:1"


def _fill_orders(sheet: Worksheet, report: Report) -> None:
    _write_header(sheet, 1, ORDER_HEADERS, right_aligned={8})
    for row, order in enumerate(report.orders.itertuples(index=False), start=2):
        for column, header in enumerate(ORDER_HEADERS, start=1):
            value = getattr(order, header)
            _write(sheet, row, column, _as_date(value) if header == "order_date" else value)
        sheet.cell(row, 8).number_format = MONEY
    _autofit(sheet)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.print_title_rows = "1:1"


def _headline_formula(delta: str) -> str:
    """The same sentence as Report.headline, kept live."""
    severity = f"{ANOMALY_TAB}!$A:$A"
    count = f'(COUNTIF({severity},"HIGH")+COUNTIF({severity},"MEDIUM"))'
    return (
        f'=IF(ISNUMBER({delta}),IF({delta}=0,"Revenue is level with the previous week",'
        f'"Revenue is "&IF({delta}<0,"down ","up ")&TEXT(ABS({delta}),"0.0%")'
        '&" on the previous week"),"Revenue has no previous week to compare with")'
        f'&". "&IF({count}=1,"1 item needs",IF({count}=0,"No",{count})&" items need")'
        '&" attention."'
    )


def _change_formula(row: int) -> str:
    return f'=IF(C{row}=0,"n/a",B{row}/C{row}-1)'


def _category_chart(sheet: Worksheet, header_row: int, last_row: int) -> BarChart:
    chart = BarChart()
    chart.type = "bar"
    chart.title = "Revenue by category"
    chart.title.overlay = False
    chart.title.tx.rich.p[0].pPr = ParagraphProperties(
        defRPr=_chart_text(size=1200, bold=True, color=theme.INK)
    )
    chart.roundedCorners = False
    chart.gapWidth = 55
    chart.overlap = 0
    chart.add_data(
        Reference(sheet, min_col=2, max_col=3, min_row=header_row, max_row=last_row),
        titles_from_data=True,
    )
    chart.set_categories(Reference(sheet, min_col=1, min_row=header_row + 1, max_row=last_row))
    for series, color in zip(chart.series, (theme.ACCENT, theme.BASELINE)):
        series.graphicalProperties = GraphicalProperties(solidFill=color)
        series.graphicalProperties.line.noFill = True

    labels = DataLabelList(numFmt='"$"#,##0', showVal=True)
    labels.showSerName = labels.showCatName = labels.showLegendKey = labels.showPercent = False
    labels.txPr = _chart_text_block(theme.INK)
    chart.series[0].dLbls = labels

    # Largest category at the top, value axis still at the bottom.
    chart.x_axis.scaling.orientation = "maxMin"
    chart.y_axis.crosses = "max"
    chart.y_axis.scaling.min = 0
    chart.y_axis.number_format = '"$"#,##0'
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=theme.RULE))
    for axis in (chart.x_axis, chart.y_axis):
        axis.delete = False
        axis.majorTickMark = "none"
        axis.txPr = _chart_text_block(theme.INK if axis is chart.x_axis else theme.MUTED)
        axis.spPr = GraphicalProperties(ln=LineProperties(solidFill=theme.RULE))
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.legend.txPr = _chart_text_block(theme.INK)
    chart.graphical_properties = GraphicalProperties(ln=LineProperties(solidFill=theme.RULE))
    return chart


def _chart_text(size: int = 1000, bold: bool = False, color: str = theme.INK):
    return CharacterProperties(
        sz=size, b=bold, solidFill=color, latin=DrawingFont(typeface=theme.FONT)
    )


def _chart_text_block(color: str) -> RichText:
    text = _chart_text(color=color)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=text), endParaRPr=text)])


def _write_header(sheet: Worksheet, row: int, headers: list[str], right_aligned: set[int]) -> None:
    for column, header in enumerate(headers, start=1):
        cell = sheet.cell(row, column, header)
        cell.font = _font(bold=True, color=theme.SURFACE)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(
            horizontal="right" if column in right_aligned else "left",
            vertical="center",
            indent=1,
        )
    sheet.row_dimensions[row].height = 20


def _write(
    sheet: Worksheet,
    row: int,
    column: int,
    value,
    *,
    bold: bool = False,
    color: str = theme.INK,
    wrap: bool = False,
    number_format: str | None = None,
) -> Cell:
    """Write a plain value. Source text can never turn into a formula."""
    cell = sheet.cell(row, column)
    if isinstance(value, str):
        cell.value = ILLEGAL_CHARACTERS_RE.sub("", value)
        if cell.value:
            cell.data_type = "s"
            cell.quotePrefix = value.startswith(("=", "+", "-", "@"))
    else:
        cell.value = value
    if isinstance(value, date):
        number_format = ISO_DATE
        cell.alignment = Alignment(horizontal="left", vertical="top", indent=1)
    else:
        side = "left" if isinstance(value, str) else "right"
        cell.alignment = Alignment(horizontal=side, vertical="top", wrap_text=wrap, indent=1)
    if number_format:
        cell.number_format = number_format
    cell.font = _font(bold=bold, color=color)
    cell.border = Border(bottom=HAIRLINE)
    return cell


def _write_formula(
    sheet: Worksheet, row: int, column: int, formula: str, number_format: str
) -> Cell:
    cell = sheet.cell(row, column, formula)
    cell.number_format = number_format
    cell.font = _font()
    cell.alignment = Alignment(horizontal="right", vertical="top", indent=1)
    cell.border = Border(bottom=HAIRLINE)
    return cell


def _font(size: int = 11, bold: bool = False, color: str = theme.INK) -> Font:
    return Font(name=theme.FONT, size=size, bold=bold, color=color)


def _as_date(text: str) -> date | str:
    """Quarantined rows can hold a date nobody could read. That stays text."""
    try:
        return date.fromisoformat(text)
    except ValueError:
        return text


def _autofit(sheet: Worksheet, first_row: int = 1) -> None:
    has_filter_buttons = first_row == 1
    for cells in sheet.iter_cols(min_row=first_row):
        width = max(_display_length(cell) for cell in cells)
        if has_filter_buttons:
            width = max(width, len(str(cells[0].value)) + 3)
        letter = get_column_letter(cells[0].column)
        limit = WRAPPED_WIDTH if any(cell.alignment.wrap_text for cell in cells) else 255
        sheet.column_dimensions[letter].width = min(width + 5, limit)


def _display_length(cell: Cell) -> int:
    if cell.value is None:
        return 0
    if cell.data_type == "f":
        return 12
    if isinstance(cell.value, date):
        return 10
    if cell.number_format == MONEY and not isinstance(cell.value, str):
        return len(f"{cell.value:,.2f}") + 1
    text = str(cell.value)
    # Capitals are wider than the digits that Excel measures column widths in.
    return len(text) + math.ceil(sum(char.isupper() for char in text) / 4)


def _fit_row_height(sheet: Worksheet, row: int) -> None:
    """Openpyxl cannot ask Excel to fit wrapped rows, so estimate the line count."""
    lines = 1
    for cell in sheet[row]:
        if cell.alignment.wrap_text and isinstance(cell.value, str):
            width = sheet.column_dimensions[cell.column_letter].width
            lines = max(lines, math.ceil(len(cell.value) / (1.1 * width)))
    sheet.row_dimensions[row].height = lines * LINE_HEIGHT + 3
