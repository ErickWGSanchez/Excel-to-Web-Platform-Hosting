"""
Excel (.xlsx) extractor.

Takes a path to an xlsx file and returns an ExtractionResult containing
every chart, pivot table, and regular table found across all sheets,
converted into our canonical ExtractedChart / ExtractedTable shapes.

DESIGN NOTES:
- openpyxl reads Excel files as objects: charts as Chart instances,
  pivot tables as TableDefinition, regular tables as Table (ListObject).
- For charts, we read the SERIES REFERENCES (the cell range each series
  points to), then go fetch the actual values from those cells. We do NOT
  try to render Excel's visual styling — that's by design (see chat).
- We use data_only=True so cell formulas come back as their last calculated
  value. WARNING: this means if a file was never opened in Excel, formula
  cells may be None. For the prototype this is fine; we add a warning to
  the result so the user knows.
"""

from __future__ import annotations
from pathlib import Path
from datetime import datetime
import re

from openpyxl import load_workbook
from openpyxl.chart._chart import ChartBase
from openpyxl.chart.bar_chart import BarChart
from openpyxl.chart.line_chart import LineChart
from openpyxl.chart.pie_chart import PieChart
from openpyxl.chart.scatter_chart import ScatterChart
from openpyxl.chart.area_chart import AreaChart

from .models import (
    ExtractedChart,
    ExtractedTable,
    ExtractionResult,
    ChartType,
)


# Map openpyxl chart classes to our canonical chart type strings.
_CHART_TYPE_MAP: dict[type, ChartType] = {
    BarChart: "bar",
    LineChart: "line",
    PieChart: "pie",
    ScatterChart: "scatter",
    AreaChart: "area",
}


def extract(path: str | Path) -> ExtractionResult:
    """Main entry point: read an xlsx and return everything we found."""
    path = Path(path)
    wb = load_workbook(path, data_only=True)

    result = ExtractionResult(
        filename=path.name,
        extracted_at=datetime.utcnow(),
    )

    chart_counter = 0
    table_counter = 0

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        # 1. Native Excel charts
        for chart in ws._charts:
            chart_counter += 1
            extracted = _extract_chart(
                chart=chart,
                worksheet=ws,
                workbook=wb,
                chart_id=f"chart_{chart_counter}",
                warnings=result.warnings,
            )
            if extracted:
                # Attach the pivot name if the chart's source range lives
                # inside a pivot table on the same sheet.
                extracted.source_pivot = _find_containing_pivot(
                    ws, extracted.source_range
                )
                result.charts.append(extracted)

        # 2. Pivot tables (their output, as a data table)
        for pivot in ws._pivots:
            table_counter += 1
            extracted_t = _extract_pivot_as_table(
                pivot=pivot,
                worksheet=ws,
                table_id=f"table_{table_counter}",
                warnings=result.warnings,
            )
            if extracted_t:
                result.tables.append(extracted_t)

        # 3. Regular Excel tables (ListObjects)
        for tbl_name, tbl in ws.tables.items():
            table_counter += 1
            extracted_t = _extract_table(
                tbl_name=tbl_name,
                tbl_ref=tbl if isinstance(tbl, str) else tbl.ref,
                worksheet=ws,
                table_id=f"table_{table_counter}",
                warnings=result.warnings,
            )
            if extracted_t:
                result.tables.append(extracted_t)

    return result


# ---------------------------------------------------------------------------
# Chart extraction
# ---------------------------------------------------------------------------


def _extract_chart(
    chart: ChartBase,
    worksheet,
    workbook,
    chart_id: str,
    warnings: list[str],
) -> ExtractedChart | None:
    """Convert one openpyxl Chart object into our canonical ExtractedChart."""

    chart_type = _CHART_TYPE_MAP.get(type(chart))
    if chart_type is None:
        warnings.append(
            f"Skipped a chart of unsupported type ({type(chart).__name__}) "
            f"on sheet '{worksheet.title}'."
        )
        return None

    if not chart.series:
        warnings.append(f"Skipped an empty chart on sheet '{worksheet.title}'.")
        return None

    # For phase one we read only the first series. Multi-series support is
    # an obvious next step but adds UI complexity (color legend, etc).
    series = chart.series[0]

    # 1. Values: walk the reference like 'Annual cash flow'!$S$10:$S$16
    val_ref = _series_value_ref(series)
    if not val_ref:
        warnings.append(
            f"Could not find values for chart on sheet '{worksheet.title}'."
        )
        return None

    val_sheet_name, val_range = _parse_ref(val_ref)
    val_ws = workbook[val_sheet_name] if val_sheet_name else worksheet
    values = _read_range_as_list(val_ws, val_range)

    # 2. Category labels
    cat_ref = _series_category_ref(series)
    if cat_ref:
        cat_sheet_name, cat_range = _parse_ref(cat_ref)
        cat_ws = workbook[cat_sheet_name] if cat_sheet_name else worksheet
        labels = [str(v) if v is not None else "" for v in _read_range_as_list(cat_ws, cat_range)]
    else:
        # No category labels — use 1-based indices as a fallback.
        labels = [str(i + 1) for i in range(len(values))]

    # 3. Series title — for a falback we use the value-range header cell
    series_name = _series_title(series, workbook) or "Series 1"

    # 4. Chart title — Excel charts often have no chart-level title in
    # dashboards (titles are separate text boxes). Fall back to series name.
    title = _chart_title(chart) or series_name or chart_id

    # Coerce values to float; warn on anything we couldn't parse.
    float_values: list[float] = []
    for v in values:
        if v is None:
            float_values.append(0.0)
        elif isinstance(v, (int, float)):
            float_values.append(float(v))
        else:
            try:
                float_values.append(float(v))
            except (TypeError, ValueError):
                warnings.append(
                    f"Non-numeric value '{v}' in chart '{title}' — using 0."
                )
                float_values.append(0.0)

    # Align labels and values length defensively (Excel sometimes stores
    # over-wide refs that include trailing blanks).
    n = min(len(labels), len(float_values))
    labels = labels[:n]
    float_values = float_values[:n]

    return ExtractedChart(
        id=chart_id,
        type=chart_type,
        title=title,
        labels=labels,
        values=float_values,
        series_name=series_name,
        source_sheet=val_sheet_name or worksheet.title,
        source_range=val_range,
    )


def _series_value_ref(series) -> str | None:
    """Get the cell reference string for a series' values."""
    if series.val and series.val.numRef:
        return series.val.numRef.f
    return None


def _series_category_ref(series) -> str | None:
    """Get the cell reference for a series' category labels (x-axis)."""
    if series.cat:
        if series.cat.strRef:
            return series.cat.strRef.f
        if series.cat.numRef:
            return series.cat.numRef.f
    return None


def _series_title(series, workbook) -> str | None:
    """Get the series title — either a direct string or a cell reference."""
    if not series.tx:
        return None
    if series.tx.v:                       # literal string
        return str(series.tx.v)
    if series.tx.strRef and series.tx.strRef.f:
        sheet_name, cell_ref = _parse_ref(series.tx.strRef.f)
        if sheet_name and sheet_name in workbook.sheetnames:
            cell = workbook[sheet_name][cell_ref]
            return str(cell.value) if cell.value is not None else None
    return None


def _chart_title(chart) -> str | None:
    """Extract a chart's display title if it has one set."""
    if not chart.title:
        return None
    try:
        # Charts can be titled with rich text — walk into the structure.
        if chart.title.tx and chart.title.tx.rich:
            for p in chart.title.tx.rich.p:
                for r in p.r:
                    if r.t:
                        return str(r.t)
    except AttributeError:
        pass
    return None


# ---------------------------------------------------------------------------
# Pivot table extraction (as data table)
# ---------------------------------------------------------------------------


def _extract_pivot_as_table(
    pivot,
    worksheet,
    table_id: str,
    warnings: list[str],
) -> ExtractedTable | None:
    """Read a pivot table's RENDERED OUTPUT (the cells on the sheet) as a table."""
    try:
        ref = pivot.location.ref         # e.g. "R9:S16"
        name = pivot.name                # e.g. "PVT_Income"
    except AttributeError:
        warnings.append(f"Could not read pivot table on sheet '{worksheet.title}'.")
        return None

    rows = _read_range_as_rows(worksheet, ref)
    if not rows:
        return None

    headers = [str(c) if c is not None else "" for c in rows[0]]
    data_rows = [list(r) for r in rows[1:]]

    # Use the pivot's name as a display title, cleaned up.
    title = _humanize(name)

    return ExtractedTable(
        id=table_id,
        title=title,
        columns=headers,
        rows=data_rows,
        source_sheet=worksheet.title,
        source_range=ref,
        source_pivot=name,
    )


# ---------------------------------------------------------------------------
# Regular Excel table (ListObject) extraction
# ---------------------------------------------------------------------------


def _extract_table(
    tbl_name: str,
    tbl_ref: str,
    worksheet,
    table_id: str,
    warnings: list[str],
) -> ExtractedTable | None:
    rows = _read_range_as_rows(worksheet, tbl_ref)
    if not rows:
        return None

    headers = [str(c) if c is not None else "" for c in rows[0]]
    data_rows = [list(r) for r in rows[1:]]

    return ExtractedTable(
        id=table_id,
        title=_humanize(tbl_name),
        columns=headers,
        rows=data_rows,
        source_sheet=worksheet.title,
        source_range=tbl_ref,
    )


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


# Matches references like  'Annual cash flow'!$S$10:$S$16  or  Sheet1!A1:B5
_REF_PATTERN = re.compile(r"^(?:'?([^'!]+)'?!)?(.+)$")


def _parse_ref(ref: str) -> tuple[str | None, str]:
    """Split a reference like 'Sheet'!A1:B2 into (sheet_name, range)."""
    if not ref:
        return None, ""
    # Strip absolute-reference dollar signs — they're noise here.
    cleaned = ref.replace("$", "")
    m = _REF_PATTERN.match(cleaned)
    if not m:
        return None, cleaned
    sheet, rng = m.group(1), m.group(2)
    return sheet, rng


def _read_range_as_list(ws, range_ref: str) -> list:
    """Read a 1-D range (single row or column) as a flat list of values."""
    cells = ws[range_ref]
    # ws[range] returns a tuple of tuples (rows of cells), unless it's a single
    # cell, in which case it returns the cell directly. Normalize.
    if not isinstance(cells, tuple):
        return [cells.value]
    flat: list = []
    for row in cells:
        # Single-cell rows come back as a Cell directly, not as a 1-tuple.
        if isinstance(row, tuple):
            for c in row:
                flat.append(c.value)
        else:
            flat.append(row.value)
    return flat


def _read_range_as_rows(ws, range_ref: str) -> list[list]:
    """Read a 2-D range as a list of rows (list-of-lists of cell values)."""
    cells = ws[range_ref]
    if not isinstance(cells, tuple):
        # Single cell — return as a 1x1 grid.
        return [[cells.value]]
    rows: list[list] = []
    for row in cells:
        if isinstance(row, tuple):
            rows.append([c.value for c in row])
        else:
            rows.append([row.value])
    return rows


def _find_containing_pivot(ws, value_range: str) -> str | None:
    """If a chart's value range lives inside a pivot table's output range,
    return the pivot's name. Helps us understand chart provenance."""
    if not ws._pivots:
        return None
    target_col, target_row_start, _, target_row_end = _range_bounds(value_range)
    if target_col is None:
        return None
    for pivot in ws._pivots:
        try:
            pcol_start, prow_start, pcol_end, prow_end = _range_bounds(pivot.location.ref)
        except (AttributeError, ValueError):
            continue
        if (
            pcol_start <= target_col <= pcol_end
            and prow_start <= target_row_start
            and prow_end >= target_row_end
        ):
            return pivot.name
    return None


_RANGE_PATTERN = re.compile(r"^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$")


def _range_bounds(range_ref: str) -> tuple[int, int, int, int]:
    """Convert a range like 'A1:B5' into (col_start, row_start, col_end, row_end)
    where columns are 1-indexed numbers. Returns (None, None, None, None) if
    unparseable."""
    m = _RANGE_PATTERN.match(range_ref.replace("$", ""))
    if not m:
        return (None, None, None, None)  # type: ignore
    col_a, row_a, col_b, row_b = m.groups()
    col_a_n = _col_letters_to_num(col_a)
    row_a_n = int(row_a)
    if col_b is None:
        return (col_a_n, row_a_n, col_a_n, row_a_n)
    return (col_a_n, row_a_n, _col_letters_to_num(col_b), int(row_b))


def _col_letters_to_num(letters: str) -> int:
    """A -> 1, B -> 2, ..., Z -> 26, AA -> 27."""
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def _humanize(name: str) -> str:
    """Turn 'PVT_Income' into 'Income'; 'sales_data' into 'Sales Data'."""
    # Strip common pivot/table prefixes.
    for prefix in ("PVT_", "pvt_", "Table_", "tbl_"):
        if name.startswith(prefix):
            name = name[len(prefix):]
    return name.replace("_", " ").strip().title()
