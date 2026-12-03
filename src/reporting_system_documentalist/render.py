"""Generate and independently reopen the two artifacts of a board edition."""

import json
import re
from hashlib import sha256
from importlib.resources import files
from io import BytesIO
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from jsonschema import Draft202012Validator
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.util import Inches, Pt

SCHEMA = json.loads(files(__package__).joinpath("handoffs.schema.json").read_text())
INPUT = Draft202012Validator({**SCHEMA, "$ref": "#/$defs/DocumentalistInput"})
NAVY = "17344B"
TEAL = "00796E"
BLUE = "5B7796"
MEASURES = {
    "net_revenue_pln": "Net revenue",
    "production_cost_pln": "Production cost",
    "investment_pln": "Total investment",
    "net_units": "Net units sold",
    "good_units": "Good units produced",
    "unit_cost_pln": "Cost per good unit",
}


def window_text(window):
    return f"{window['from_month']} to {window['through_month']}"


def short(value, limit):
    return value if len(value) <= limit else value[: limit - 1].rstrip() + "…"


def formatted(value):
    return "—" if value is None else f"{value:,.2f}".removesuffix(".00")


def board_rows(metrics):
    rows = []
    for key, name in MEASURES.items():
        current = metrics.get("period/" + key)
        prior = metrics.get("comparison/" + key)
        if current or prior:
            selected = current or prior
            rows.append((name, selected["unit"], current and current["value"], prior and prior["value"]))
    if not rows:
        rows = [(short(m["label"], 42), m["unit"], m["value"], None) for m in list(metrics.values())[:6]]
    return rows


def chart_data(rows):
    comparable = [r for r in rows if r[2] is not None and r[3] is not None]
    candidates = comparable or [r for r in rows if r[2] is not None]
    if not candidates:
        return [], []
    unit = "PLN" if any(r[1] == "PLN" for r in candidates) else candidates[0][1]
    selected = [r for r in candidates if r[1] == unit]
    series = [("Period", [r[2] for r in selected])]
    if comparable:
        series.append(("Comparison", [r[3] for r in selected]))
    return [(r[0], unit) for r in selected], series


def append(sheet, row):
    cells = []
    for value in row:
        if isinstance(value, str):
            cell = WriteOnlyCell(sheet, value=value)
            cell.data_type = "s"  # Force source text to remain literal, including an initial equals sign.
            cells.append(cell)
        else:
            cells.append(value)
    sheet.append(cells)


def make_workbook(report, edition, revision, rows, categories, series):
    book = Workbook()
    summary = book.active
    summary.title = "Summary"
    for row in [
        ("Board reporting", edition),
        ("Revision", revision),
        ("Run", report["run_id"]),
        ("Period", window_text(report["period"])),
        ("Comparison", window_text(report["comparison"])),
        ("Measure", "Unit", "Period", "Comparison"),
        *rows,
    ]:
        append(summary, row)
    data = book.create_sheet("Chart data")
    append(data, ["Measure", *[name for name, _ in series]])
    for i, (label, _) in enumerate(categories):
        append(data, [label, *[values[i] for _, values in series]])
    if series:
        chart = BarChart()
        chart.title = f"Board measures ({categories[0][1]})"
        chart.add_data(
            Reference(data, min_col=2, max_col=len(series) + 1, min_row=1, max_row=len(categories) + 1),
            titles_from_data=True,
        )
        chart.set_categories(Reference(data, min_col=1, min_row=2, max_row=len(categories) + 1))
        summary.add_chart(chart, "A16")
    metrics = book.create_sheet("Metrics")
    append(metrics, ("Metric ID", "Label", "Value", "Unit"))
    evidence = book.create_sheet("Evidence")
    append(evidence, ("Owner", "ID", "Blob", "Version", "Worksheet", "Row ID"))
    findings = book.create_sheet("Findings")
    append(findings, ("Finding", "Classification", "Text"))
    links = book.create_sheet("Finding metrics")
    append(links, ("Finding", "Metric ID"))
    for m in report["metrics"]:
        append(metrics, (m["metric_id"], m["label"], m["value"], m["unit"]))
        for src in m["evidence"]:
            append(evidence, ("Metric", m["metric_id"], *[src[k] for k in ("blob", "version_id", "sheet", "row_id")]))
    for i, f in enumerate(report["findings"], 1):
        append(findings, (i, f["classification"], f["text"]))
        for mid in f["metric_ids"]:
            append(links, (i, mid))
        for src in f["evidence"]:
            append(evidence, ("Finding", i, *[src[k] for k in ("blob", "version_id", "sheet", "row_id")]))
    for sheet in book:
        header = 6 if sheet == summary else 1
        for cell in sheet[header]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor=NAVY)
        sheet.freeze_panes = f"A{header + 1}"
        if sheet != summary:
            sheet.auto_filter.ref = sheet.dimensions
        for col in sheet.columns:
            width = max(len(str(cell.value or "")) for cell in col)
            sheet.column_dimensions[get_column_letter(col[0].column)].width = min(75, max(14, width + 2))
    buf = BytesIO()
    book.save(buf)
    return buf.getvalue()


def box(slide, key, text, x, y, w, h, size=20, color=NAVY, bold=False):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    shape.name = key
    frame = shape.text_frame
    frame.word_wrap = True
    frame.text = text
    for p in frame.paragraphs:
        p.font.name = "Aptos"
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = RGBColor.from_string(color)
    return shape


def make_deck(report, edition, revision, rows, categories, series):
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)
    period = window_text(report["period"])
    compare = window_text(report["comparison"])
    footer = f"{short(edition, 55)}   ·   Revision {revision}   ·   {period}   /   {compare}"

    def slide(title):
        page = deck.slides.add_slide(deck.slide_layouts[6])
        box(page, "title", title, 0.6, 0.45, 12.1, 0.8, 34, bold=True)
        box(page, "edition", footer, 0.6, 6.85, 12.1, 0.43, 13, BLUE)
        return page

    page = slide("Sales and production")
    box(page, "subtitle", "Board financial report", 0.65, 1.65, 11.5, 0.8, 30, TEAL)
    box(page, "period", period, 0.65, 2.85, 12, 0.85, 36, bold=True)
    box(page, "comparison", "Compared with " + compare, 0.65, 3.95, 12, 0.65, 23)
    page = slide("Board measures")
    if rows:
        table = page.shapes.add_table(
            len(rows) + 1, 4, Inches(0.7), Inches(1.55), Inches(12), Inches(0.62 * (len(rows) + 1))
        ).table
        for col, width in zip(table.columns, (4.7, 1.6, 2.8, 2.9), strict=True):
            col.width = Inches(width)
        for i, row in enumerate(
            [("Measure", "Unit", "Period", "Comparison"), *[(a, b, formatted(c), formatted(d)) for a, b, c, d in rows]]
        ):
            for j, value in enumerate(row):
                cell = table.cell(i, j)
                cell.text = value
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(NAVY if not i else "F1F6F7")
                p = cell.text_frame.paragraphs[0]
                p.font.size = Pt(17)
                p.font.color.rgb = RGBColor.from_string("FFFFFF" if not i else NAVY)
    else:
        box(page, "empty", "No evidenced metrics in these reporting windows.", 0.7, 2.1, 11, 0.8)
    if series:
        page = slide(f"Financial comparison ({categories[0][1]})")
        values = CategoryChartData()
        values.categories = [c[0] for c in categories]
        for name, numbers in series:
            values.add_series(name, numbers)
        chart = page.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.8), Inches(1.55), Inches(11.9), Inches(4.95), values
        ).chart
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        for item, color in zip(chart.series, (TEAL, BLUE), strict=False):
            item.format.fill.solid()
            item.format.fill.fore_color.rgb = RGBColor.from_string(color)
    page = slide("Findings for the board")
    for i, f in enumerate(report["findings"][:3]):
        y = 1.45 + 1.65 * i
        box(page, f"class-{i}", f["classification"].replace("_", " ").upper(), 0.7, y, 11.9, 0.4, 14, TEAL, True)
        box(page, f"finding-{i}", short(f["text"], 140), 0.7, y + 0.4, 11.9, 1.15, 20)
    if not report["findings"]:
        box(page, "empty", "No findings supplied for this edition.", 0.7, 2.1, 11, 0.8)
    page = slide("Source workbooks")
    sources = sorted(
        {(s["blob"], s["version_id"]) for m in [*report["metrics"], *report["findings"]] for s in m["evidence"]}
    )
    for i, (blob, version) in enumerate(sources[:5]):
        box(page, f"source-{i}", short(f"{blob}   ·   {version}", 86), 0.7, 1.5 + 0.7 * i, 11.9, 0.65, 17)
    box(
        page,
        "source-index",
        f"{len(sources)} pinned workbooks. Open the Evidence worksheet for every metric and source row.",
        0.7,
        5.65,
        11.9,
        0.85,
        19,
        TEAL,
    )
    buf = BytesIO()
    deck.save(buf)
    return buf.getvalue()


def verify(report, edition, revision, rows, categories, series, xlsx, pptx):
    book = load_workbook(BytesIO(xlsx))
    deck = Presentation(BytesIO(pptx))
    summary = list(book["Summary"].values)
    metadata = [edition, revision, report["run_id"], window_text(report["period"]), window_text(report["comparison"])]
    if [r[1] for r in summary[:5]] != metadata or summary[6:] != rows:
        raise ValueError("Workbook edition or summary values differ")
    expected = [(m["metric_id"], m["label"], m["value"], m["unit"]) for m in report["metrics"]]
    if list(book["Metrics"].values)[1:] != expected:
        raise ValueError("Workbook metrics differ")
    expected_findings = [(i, f["classification"], f["text"]) for i, f in enumerate(report["findings"], 1)]
    if list(book["Findings"].values)[1:] != expected_findings:
        raise ValueError("Workbook findings differ")
    expected_links = [(i, mid) for i, f in enumerate(report["findings"], 1) for mid in f["metric_ids"]]
    if list(book["Finding metrics"].values)[1:] != expected_links:
        raise ValueError("Workbook finding links differ")
    expected_sources = [
        (owner, key, src["blob"], src["version_id"], src["sheet"], src["row_id"])
        for owner, records in (
            ("Metric", [(m["metric_id"], m) for m in report["metrics"]]),
            ("Finding", list(enumerate(report["findings"], 1))),
        )
        for key, record in records
        for src in record["evidence"]
    ]
    if list(book["Evidence"].values)[1:] != expected_sources:
        raise ValueError("Workbook sources differ")
    chart_cells = list(book["Chart data"].values)[1:]
    expected_cells = [(cat[0], *[v[i] for _, v in series]) for i, cat in enumerate(categories)]
    if chart_cells != expected_cells or len(book["Summary"]._charts) != int(bool(series)):
        raise ValueError("Workbook chart differs")
    if series:
        chart = book["Summary"]._charts[0]
        if len(chart.series) != len(series):
            raise ValueError("Workbook chart series count differs")
        for i, item in enumerate(chart.series, 2):
            col = get_column_letter(i)
            if item.val.numRef.f != f"'Chart data'!${col}$2:${col}${len(categories) + 1}" and not (
                len(categories) == 1 and item.val.numRef.f == f"'Chart data'!${col}$2"
            ):
                raise ValueError("Workbook chart range differs")
    footers = [s.text for p in deck.slides for s in p.shapes if s.name == "edition"]
    expected_footer = (
        f"{short(edition, 55)}   ·   Revision {revision}   ·   {window_text(report['period'])}"
        f"   /   {window_text(report['comparison'])}"
    )
    if footers != [expected_footer] * len(deck.slides):
        raise ValueError("Deck edition differs")
    tables = [s.table for p in deck.slides for s in p.shapes if s.has_table]
    if rows:
        matrix = [[c.text for c in row.cells] for row in tables[0].rows][1:]
        if matrix != [[a, b, formatted(c), formatted(d)] for a, b, c, d in rows]:
            raise ValueError("Deck headline values differ")
    charts = [s.chart for p in deck.slides for s in p.shapes if s.has_chart]
    if len(charts) != int(bool(series)):
        raise ValueError("Deck chart missing or unexpected")
    if charts:
        chart = charts[0]
        if [c.label for c in chart.plots[0].categories] != [c[0] for c in categories]:
            raise ValueError("Deck chart labels differ")
        if [(s.name, list(s.values)) for s in chart.series] != series:
            raise ValueError("Deck chart values differ")
    findings = [s.text for p in deck.slides for s in p.shapes if s.name.startswith("finding-")]
    if findings != [short(f["text"], 140) for f in report["findings"][:3]]:
        raise ValueError("Deck findings differ")
    book.close()


def stable_office_zip(raw):
    """Normalize writer timestamps, including the workbook embedded in a PowerPoint chart."""
    buf = BytesIO()
    with ZipFile(BytesIO(raw)) as src, ZipFile(buf, "w") as dst:
        for name in sorted(src.namelist()):
            data = src.read(name)
            if name == "docProps/core.xml":
                data = re.sub(
                    rb"(<dcterms:(?:created|modified)\b[^>]*>)[^<]*(</dcterms:(?:created|modified)>)",
                    rb"\g<1>2000-01-01T00:00:00Z\g<2>",
                    data,
                )
            elif name.endswith(".xlsx"):
                data = stable_office_zip(data)
            dst.writestr(ZipInfo(name), data, compress_type=ZIP_DEFLATED)
    return buf.getvalue()


def render(report, edition, revision):
    """Return verified XLSX and PPTX bytes for the same approved FinanceOutput."""
    INPUT.validate(report)
    if not isinstance(edition, str) or not edition.strip() or type(revision) is not int or revision < 1:
        raise ValueError("A named edition and positive integer revision are required")
    metrics = {m["metric_id"]: m for m in report["metrics"]}
    if len(metrics) != len(report["metrics"]) or any(set(f["metric_ids"]) - metrics.keys() for f in report["findings"]):
        raise ValueError("Duplicate or unknown metric ID")
    rows = board_rows(metrics)
    categories, series = chart_data(rows)
    xlsx = stable_office_zip(make_workbook(report, edition, revision, rows, categories, series))
    pptx = stable_office_zip(make_deck(report, edition, revision, rows, categories, series))
    verify(report, edition, revision, rows, categories, series, xlsx, pptx)
    return {"xlsx": xlsx, "pptx": pptx}


def digest(payload):
    return sha256(payload).hexdigest()
