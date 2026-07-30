"""Parse an AMSA-generated HTML report into structured per-test records.

The report contains an HTML table whose columns mirror the in-app results grid
(``Test Nr``, ``Test Name``, ``LSL``, ``HSL``, ``Unit``, ``GrR`` ...). Because AMSA
builds differ slightly in header wording, columns are matched by fuzzy header names and
the parser tolerates missing optional columns. The in-app results grid (via
:func:`records_from_grid`) is the authoritative *all-tests* source, because the HTML
report only details a handful of notable tests.
"""
from __future__ import annotations

import re
import time
from dataclasses import dataclass
from pathlib import Path

from bs4 import BeautifulSoup

from . import config


@dataclass
class TestRecord:
    """One test row harvested from the HTML report or the results grid."""

    number: int
    name: str
    grr: float | None
    lsl: float | None = None
    hsl: float | None = None
    unit: str = ""


# Header aliases -> canonical field.
_HEADER_ALIASES = {
    "test nr": "number", "test number": "number", "testnr": "number",
    "test name": "name", "testname": "name", "name": "name",
    "lsl": "lsl", "hsl": "hsl", "usl": "hsl", "unit": "unit",
    "grr": "grr", "gr&r": "grr", "gr & r": "grr", "gr/r": "grr",
}

# results-grid column indices (RESULTS_HEADERS order).
_GRID_NAME_COL = 2
_GRID_LSL_COL = 3
_GRID_HSL_COL = 4
_GRID_UNIT_COL = 5


def _to_float(text: str | None) -> float | None:
    if text is None:
        return None
    cleaned = text.strip().replace("%", "").replace(",", "")
    if not cleaned or cleaned.lower() in {"n/a", "na", "-", "--"}:
        return None
    match = re.search(r"[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?", cleaned)
    return float(match.group()) if match else None


def _to_int(text: str | None) -> int | None:
    match = re.search(r"\d+", text or "")
    return int(match.group()) if match else None


def _canonical(header: str) -> str | None:
    key = re.sub(r"\s+", " ", header.strip().lower())
    return _HEADER_ALIASES.get(key)


def _find_results_table(soup: BeautifulSoup):
    """Return ``(table, header_row)`` whose header holds both Test Nr and GrR columns."""
    best = None
    best_score = 0
    for table in soup.find_all("table"):
        rows = table.find_all("tr")
        if not rows:
            continue
        for header_row in rows[:3]:
            headers = [c.get_text(" ", strip=True) for c in header_row.find_all(["th", "td"])]
            mapped = {_canonical(h) for h in headers}
            if "number" in mapped and "grr" in mapped:
                score = len(mapped)
                if score > best_score:
                    best, best_score = (table, header_row), score
            break
    return best


def _read_text_retry(path: Path, attempts: int = 10, delay: float = 0.5) -> str:
    """Read a text file, retrying on PermissionError.

    AMSA briefly holds a viewer lock on the freshly generated ``.htm``; short retries let
    that clear rather than failing the whole run on a transient race.
    """
    last: OSError | None = None
    for _ in range(max(1, attempts)):
        try:
            return path.read_text(encoding="utf-8", errors="replace")
        except PermissionError as exc:
            last = exc
            time.sleep(delay)
    raise last if last else PermissionError(str(path))


def parse_report(html_path: Path) -> list[TestRecord]:
    """Parse ``html_path`` and return every test row that has a numeric Test Nr."""
    html = _read_text_retry(Path(html_path))
    soup = BeautifulSoup(html, "html.parser")
    found = _find_results_table(soup)
    if not found:
        raise ValueError(
            f"Could not locate a results table (with 'Test Nr' and 'GrR' columns) "
            f"in {html_path}."
        )
    table, header_row = found
    headers = [c.get_text(" ", strip=True) for c in header_row.find_all(["th", "td"])]
    col_map: dict[str, int] = {}
    for idx, header in enumerate(headers):
        field_name = _canonical(header)
        if field_name and field_name not in col_map:
            col_map[field_name] = idx

    records: list[TestRecord] = []
    for row in table.find_all("tr"):
        cells = [c.get_text(" ", strip=True) for c in row.find_all(["td", "th"])]
        if len(cells) < len(headers) or "number" not in col_map:
            continue
        number = _to_int(cells[col_map["number"]])
        if number is None:
            continue  # header or non-data row
        records.append(
            TestRecord(
                number=number,
                name=cells[col_map["name"]] if "name" in col_map else "",
                grr=_to_float(cells[col_map["grr"]]) if "grr" in col_map else None,
                lsl=_to_float(cells[col_map["lsl"]]) if "lsl" in col_map else None,
                hsl=_to_float(cells[col_map["hsl"]]) if "hsl" in col_map else None,
                unit=cells[col_map["unit"]] if "unit" in col_map else "",
            )
        )
    return records


def records_from_grid(rows: list[list[str]]) -> list[TestRecord]:
    """Build :class:`TestRecord` objects from the raw AMSA results-grid rows.

    Unlike the HTML report (which only details a handful of notable tests), the in-app
    results grid contains *every* test, so this is the authoritative "all tests" source.
    """
    ti = config.RESULTS_FIELD_TESTNR
    gri = config.RESULTS_FIELD_GRR
    records: list[TestRecord] = []
    for row in rows:
        if len(row) <= max(ti, gri):
            continue
        number = _to_int(row[ti])
        if number is None:
            continue
        records.append(
            TestRecord(
                number=number,
                name=row[_GRID_NAME_COL].strip() if len(row) > _GRID_NAME_COL else "",
                grr=_to_float(row[gri]),
                lsl=_to_float(row[_GRID_LSL_COL]) if len(row) > _GRID_LSL_COL else None,
                hsl=_to_float(row[_GRID_HSL_COL]) if len(row) > _GRID_HSL_COL else None,
                unit=row[_GRID_UNIT_COL].strip() if len(row) > _GRID_UNIT_COL else "",
            )
        )
    return records


def high_grr_tests(records: list[TestRecord]) -> list[TestRecord]:
    """Tests with GrR >= the plot threshold, sorted by GrR descending."""
    hits = [r for r in records if r.grr is not None and r.grr >= config.GRR_PLOT_THRESHOLD]
    return sorted(hits, key=lambda r: r.grr or 0.0, reverse=True)


def drop_excluded(
    records: list[TestRecord], exclude_nrs: list[int] | None = None
) -> list[TestRecord]:
    """Remove records whose test number is excluded.

    Excluded tests are only *flagged* by AMSA (status 'x') but still appear in the grid
    with their GrR, so they must be filtered out before marking or building the PPT.
    """
    excluded = set(config.EXCLUDE_TEST_NRS if exclude_nrs is None else exclude_nrs)
    return [r for r in records if r.number not in excluded]


def bucketed_summary(records: list[TestRecord]) -> tuple[list[TestRecord], list[TestRecord]]:
    """Split high-GrR tests into (> HIGH threshold) and [PLOT..HIGH] buckets."""
    high = [r for r in records if r.grr is not None and r.grr > config.GRR_HIGH_THRESHOLD]
    mid = [
        r for r in records
        if r.grr is not None
        and config.GRR_PLOT_THRESHOLD <= r.grr <= config.GRR_HIGH_THRESHOLD
    ]
    high.sort(key=lambda r: r.grr or 0.0, reverse=True)
    mid.sort(key=lambda r: r.grr or 0.0, reverse=True)
    return high, mid
