"""
Canonical internal data models for the platform.

THE BIG IDEA:
Every visual on the platform — whether it came from an Excel native chart,
a pivot table, or a regular table — is converted into one of these two
classes. The rest of the application (storage, rendering, the canvas)
only ever deals with these classes. It never knows or cares what Excel
construct produced them. This is what lets us add new data sources later
(Google Sheets, CSV, direct DB connections) without rewriting anything
downstream — we just add a new extractor that outputs these same shapes.
"""

from dataclasses import dataclass, field, asdict
from typing import Literal, Any
from datetime import datetime


# Chart types we support. Maps to Plotly chart types in the frontend.
ChartType = Literal["bar", "line", "pie", "scatter", "area"]


@dataclass
class ExtractedChart:
    """A chart extracted from a source file, in our canonical format."""
    id: str                          # Unique within a single upload, e.g. "chart_1"
    type: ChartType                  # bar, line, pie, etc.
    title: str                       # Display title (we fall back if Excel didn't set one)
    labels: list[str]                # X-axis categories: ["Salary", "Other 1", ...]
    values: list[float]              # Y-axis values: [90000, 30000, ...]
    series_name: str                 # The name of the data series, e.g. "Annual Income"

    # Provenance — where in the source did this come from? Useful for the
    # update flow: when the file is re-uploaded, we match by source_ref.
    source_sheet: str                # e.g. "Annual cash flow"
    source_range: str                # e.g. "S10:S16" — the values range
    source_pivot: str | None = None  # If driven by a pivot, the pivot's name

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class ExtractedTable:
    """A table (or pivot table output) extracted from a source file."""
    id: str                          # Unique within a single upload, e.g. "table_1"
    title: str                       # Display title
    columns: list[str]               # Column headers
    rows: list[list[Any]]            # Row data — each row is a list of cell values

    source_sheet: str
    source_range: str
    source_pivot: str | None = None  # If this IS a pivot table output

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class ExtractionResult:
    """The full result of ingesting one uploaded file."""
    filename: str
    extracted_at: datetime
    charts: list[ExtractedChart] = field(default_factory=list)
    tables: list[ExtractedTable] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)  # Non-fatal issues

    def to_dict(self) -> dict[str, Any]:
        return {
            "filename": self.filename,
            "extracted_at": self.extracted_at.isoformat(),
            "charts": [c.to_dict() for c in self.charts],
            "tables": [t.to_dict() for t in self.tables],
            "warnings": self.warnings,
        }
