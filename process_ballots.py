"""Build one proxy-voting report from a folder of per-meeting Excel ballots.

Each ballot workbook is named ``COMPANY_YYYY-MM-DD.xlsx`` and contains:

* a **Meeting Info** sheet with label/value pairs in columns A and B
  (``Company:``, ``Meeting Date:``, ``Proxy Link:``, ``CUSIP:``, ...), and
* one or more **ballot** sheets (``Ballot`` / ``FINAL APPROVED Ballot``) with
  columns such as ID, Proposal, MGMT, Vote, Rationale and Comments.

The script reads every workbook, attaches the meeting info to each proposal
row, removes routine proposals whose text matches a phrase list and writes a
single Excel report with a ``Report`` sheet and an ``Issues`` sheet.

Example::

    python process_ballots.py \
        --input-dirs sample_data/2023-2024 sample_data/2024-2025 \
        --output output/REPORT.xlsx
"""

from __future__ import annotations

import argparse
import logging
import os
import re
import sys
import zipfile
from collections.abc import Sequence
from concurrent.futures import ProcessPoolExecutor
from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

import pandas as pd
from dotenv import load_dotenv
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

LOGGER = logging.getLogger("process_ballots")

PROJECT_DIR = Path(__file__).resolve().parent
DEFAULT_PHRASES_FILE = PROJECT_DIR / "config" / "negative_phrases.txt"
DEFAULT_OUTPUT = Path("output") / "REPORT.xlsx"

NA = "NA"
MAX_EXTRA_FIELDS = 10
DIRECTOR_KEYWORD = "election of director"
META_SHEET_NAME = "meeting info"
# Compared after strip() + lower(); reviewer drafts such as "Ballot Draft 1" or "XX Ballot" are ignored.
BALLOT_SHEET_NAMES = frozenset({"ballot", "final approved ballot", "final approved"})

STANDARD_COLUMNS: tuple[str, ...] = ("ID", "Proposal", "MGMT", "Vote", "Rationale", "Comments")
COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    "ID": ("ID", "Proposal ID", "Taxonomy"),
    "Proposal": ("Proposal", "Proposal Title"),
    "MGMT": ("MGMT",),
    "Vote": ("Vote",),
    "Rationale": ("Rationale",),
    "Comments": ("Comments",),
}
# Meeting Info label (lower-case, without the trailing colon) -> report column.
META_LABELS: dict[str, str] = {
    "company": "Meeting Company",
    "meeting date": "Meeting Date",
    "proxy link": "Proxy URL",
    "cusip": "CUSIP",
}
LEADING_COLUMNS: tuple[str, ...] = ("Company", "Filing Date", *META_LABELS.values(), *STANDARD_COLUMNS)
TRAILING_COLUMNS: tuple[str, ...] = ("Source File", "Sheet", "Row", "Flags")

# "NAME - Copy.xlsx", "NAME - Copy livy edits.xlsx", "NAME - CopyMF.xlsx", "Copy of NAME.xlsx"
COPY_MARKER = re.compile(r"^copy of\s|\s-\s*copy", re.IGNORECASE)
# Greedy company so the *last* date wins; dates may use "-" or "_" separators.
FILENAME_PATTERN = re.compile(r"^(?P<company>.+)_\s*(?P<date>\d{4}[-_]\d{1,2}[-_]\d{1,2})(?P<rest>.*)$")
DATE_PREFIX = re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})")
URL_PATTERN = re.compile(r"(?<!<)\bhttps?://[^\s<>]+")
TRAILING_PUNCTUATION = ".,;:)]'\""


@dataclass(frozen=True)
class FilenameInfo:
    """Company and filing date parsed from a ballot file name."""

    company: str
    filing_date: str
    flags: tuple[str, ...] = ()


@dataclass
class FileResult:
    """Rows extracted from one workbook plus any problems found while reading it."""

    source: str
    rows: list[dict[str, Any]] = field(default_factory=list)
    issues: list[str] = field(default_factory=list)


# --------------------------------------------------------------------------- #
# Small value helpers
# --------------------------------------------------------------------------- #
def normalize_date(raw: str) -> tuple[str, str | None]:
    """Return ``(iso_date, flag)`` for a ``YYYY-MM-DD``-like string.

    A date whose month is out of range but whose day/month swap is valid
    (e.g. ``2024-14-03``) is swapped and flagged. Anything unparseable becomes
    ``NA`` with an ``invalid_filing_date`` flag.
    """
    text = raw.strip()
    match = DATE_PREFIX.match(text)
    if not match:
        return NA, "invalid_filing_date"
    year, first, second = (int(part) for part in match.groups())
    try:
        parsed = date(year, first, second)
    except ValueError:
        try:
            swapped = date(year, second, first)
        except ValueError:
            return NA, "invalid_filing_date"
        return swapped.isoformat(), "filing_date_day_month_swapped"
    iso = parsed.isoformat()
    return iso, (None if text == iso else "filing_date_cleaned")


def parse_filename(filename: str) -> FilenameInfo:
    """Split ``COMPANY_YYYY-MM-DD.xlsx`` into an upper-case company and an ISO date.

    Also accepts ``COMPANY_YYYY_MM_DD`` and trailing text after the date
    (``..._2024-03-28_OLD``); both are flagged. A name without any date keeps
    the whole stem as the company.
    """
    stem = Path(filename).stem.strip()
    match = FILENAME_PATTERN.match(stem)
    if not match:
        return FilenameInfo(stem.upper(), NA, ("no_filing_date_in_name",))
    raw_date = match["date"]
    filing_date, flag = normalize_date(raw_date.replace("_", "-"))
    flags = [flag] if flag else []
    if "_" in raw_date and "filing_date_cleaned" not in flags and filing_date != NA:
        flags.append("filing_date_cleaned")
    if match["rest"].strip(" -_"):
        flags.append("extra_text_after_date")
    return FilenameInfo(match["company"].strip().upper(), filing_date, tuple(flags))


def is_copy_file(path: Path) -> bool:
    """True for manual duplicates (``NAME - Copy*.xlsx``, ``Copy of NAME.xlsx``)."""
    return bool(COPY_MARKER.search(path.stem))


def clean_value(value: Any) -> str:
    """Convert a cell value to trimmed text; empty/whitespace becomes ``NA``."""
    if value is None:
        return NA
    if isinstance(value, datetime):
        return value.date().isoformat() if value.time() == time() else value.isoformat(sep=" ")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    return text or NA


def wrap_urls(text: str) -> str:
    """Wrap bare URLs as ``<url>``; already-wrapped URLs are left unchanged."""

    def _wrap(match: re.Match[str]) -> str:
        url = match.group(0)
        stripped = url.rstrip(TRAILING_PUNCTUATION)
        return f"<{stripped}>{url[len(stripped):]}"

    return URL_PATTERN.sub(_wrap, text)


def hyperlink_target(cell: Cell) -> str | None:
    """Return the external hyperlink target of a cell, if any."""
    link = cell.hyperlink
    return link.target if link is not None and link.target else None


def cell_text(cell: Cell) -> str:
    """Cell text with its hyperlink (if any) appended, URLs wrapped as ``<url>``."""
    text = clean_value(cell.value)
    target = hyperlink_target(cell)
    if target and target not in text:
        text = target if text == NA else f"{text} {target}"
    return text if text == NA else wrap_urls(text)


def cell_url(cell: Cell) -> str:
    """The URL a cell points to: its hyperlink target, else the first URL in its text."""
    target = hyperlink_target(cell)
    if target:
        return target
    found = URL_PATTERN.search(clean_value(cell.value))
    return found.group(0).rstrip(TRAILING_PUNCTUATION) if found else NA


# --------------------------------------------------------------------------- #
# Workbook readers
# --------------------------------------------------------------------------- #
def read_meeting_info(workbook: Workbook) -> tuple[dict[str, str], list[str]]:
    """Read Meeting Info by label (column A) so no row is ever treated as a header.

    Returns the meeting fields and a list of flags (``no_meeting_info_sheet``
    when the workbook has no such sheet; the caller still processes its ballots).
    """
    info = {column: NA for column in META_LABELS.values()}
    sheet = next(
        (ws for ws in workbook.worksheets if ws.title.strip().lower() == META_SHEET_NAME), None
    )
    if sheet is None:
        return info, ["no_meeting_info_sheet"]
    for label_cell, value_cell in sheet.iter_rows(min_col=1, max_col=2):
        label = clean_value(label_cell.value).lower().rstrip(":").strip()
        column = META_LABELS.get(label)
        if column is None:
            continue
        info[column] = cell_url(value_cell) if column == "Proxy URL" else clean_value(value_cell.value)
    return info, []


def find_ballot_sheets(workbook: Workbook) -> list[Worksheet]:
    """All final ballot sheets (``Ballot``, ``FINAL APPROVED Ballot``...), in workbook order."""
    return [ws for ws in workbook.worksheets if ws.title.strip().lower() in BALLOT_SHEET_NAMES]


def map_header(header: Sequence[Cell]) -> tuple[dict[str, int], list[int]]:
    """Map standard column names to positions; return them plus the other positions."""
    names = [clean_value(cell.value).lower() for cell in header]
    positions: dict[str, int] = {}
    for column, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            idx = names.index(alias.lower()) if alias.lower() in names else -1
            if idx >= 0 and idx not in positions.values():
                positions[column] = idx
                break
    others = [idx for idx in range(len(names)) if idx not in positions.values()]
    return positions, others


def is_director_row(record: dict[str, Any]) -> bool:
    """True when any field mentions an election of director."""
    return any(DIRECTOR_KEYWORD in str(value).lower() for value in record.values())


def read_ballot_sheet(sheet: Worksheet, director_only: bool = False) -> tuple[list[dict[str, Any]], list[str]]:
    """Read one ballot sheet into records, keeping each value tied to its own sheet row.

    Hyperlinks are read from the same cell as the value, so filtering rows can
    never shift a link onto a different proposal.
    """
    rows = list(sheet.iter_rows())
    if not rows:
        return [], []
    positions, other_positions = map_header(rows[0])
    # A real ballot line has an ID or a management recommendation. Free-text notes
    # below the table (e.g. a "Not on ballot:" list of names) have neither.
    key_positions = [positions[column] for column in ("ID", "MGMT") if column in positions]

    def is_ballot_line(row: Sequence[Cell]) -> bool:
        if not key_positions:
            return any(clean_value(cell.value) != NA for cell in row)
        return any(clean_value(row[idx].value) != NA for idx in key_positions)

    data_rows = [row for row in rows[1:] if is_ballot_line(row)]

    def has_content(idx: int) -> bool:
        return clean_value(rows[0][idx].value) != NA or any(clean_value(row[idx].value) != NA for row in data_rows)

    extra_positions = [idx for idx in other_positions if has_content(idx)]
    issues: list[str] = []
    if len(extra_positions) > MAX_EXTRA_FIELDS:
        issues.append(
            f"sheet '{sheet.title.strip()}': {len(extra_positions)} extra columns, "
            f"only the first {MAX_EXTRA_FIELDS} kept"
        )
        extra_positions = extra_positions[:MAX_EXTRA_FIELDS]

    records: list[dict[str, Any]] = []
    for row in data_rows:
        record: dict[str, Any] = {
            column: cell_text(row[positions[column]]) if column in positions else NA
            for column in STANDARD_COLUMNS
        }
        for number, idx in enumerate(extra_positions, start=1):
            record[f"extra {number}"] = cell_text(row[idx])
        if director_only and not is_director_row(record):
            continue
        record["Sheet"] = sheet.title.strip()
        record["Row"] = row[0].row
        records.append(record)
    return records, issues


def process_file(path: Path, source: str, director_only: bool = False) -> FileResult:
    """Extract all proposal rows (with meeting info attached) from one workbook."""
    result = FileResult(source=source)
    name_info = parse_filename(path.name)
    try:
        workbook = load_workbook(path, data_only=True)
    except (InvalidFileException, zipfile.BadZipFile, KeyError, OSError) as exc:
        result.issues.append(f"unreadable workbook: {type(exc).__name__}: {exc}")
        return result

    try:
        meeting, meta_flags = read_meeting_info(workbook)
        if meeting["Meeting Company"] == NA:
            meeting["Meeting Company"] = name_info.company
        flags = [*name_info.flags, *meta_flags]
        result.issues.extend(f"flag: {flag}" for flag in flags)

        sheets = find_ballot_sheets(workbook)
        if not sheets:
            found = ", ".join(repr(ws.title) for ws in workbook.worksheets)
            result.issues.append(f"no final ballot sheet; file skipped (sheets: {found})")

        for sheet in sheets:
            records, sheet_issues = read_ballot_sheet(sheet, director_only)
            result.issues.extend(sheet_issues)
            for record in records:
                result.rows.append(
                    {
                        "Company": name_info.company,
                        "Filing Date": name_info.filing_date,
                        **meeting,
                        **record,
                        "Source File": source,
                        "Flags": ";".join(flags),
                    }
                )
    finally:
        workbook.close()
    return result


def _process_job(job: tuple[str, str, bool]) -> FileResult:
    """Picklable wrapper for :func:`process_file` used by the process pool."""
    path, source, director_only = job
    return process_file(Path(path), source, director_only)


# --------------------------------------------------------------------------- #
# Folder-level pipeline
# --------------------------------------------------------------------------- #
def collect_files(input_dirs: Sequence[Path]) -> tuple[list[tuple[Path, str]], list[tuple[str, str]]]:
    """List ballot workbooks under ``input_dirs``.

    Returns ``(files, skipped)`` where each file is ``(path, source_label)`` and
    ``skipped`` holds ``(source_label, reason)`` for copies and Excel lock files.
    """
    files: list[tuple[Path, str]] = []
    skipped: list[tuple[str, str]] = []
    for directory in input_dirs:
        if not directory.is_dir():
            raise FileNotFoundError(f"Input directory not found: {directory}")
        for path in sorted(directory.rglob("*.xlsx")):
            if not path.is_file():
                continue
            label = f"{directory.name}/{path.relative_to(directory).as_posix()}"
            if path.name.startswith("~$"):
                skipped.append((label, "Excel lock file skipped"))
            elif is_copy_file(path):
                skipped.append((label, "manual copy of another ballot file skipped"))
            else:
                files.append((path, label))
    return files, skipped


def load_phrases(path: Path) -> list[str]:
    """Read one phrase per line, ignoring blanks and ``#`` comments."""
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line.strip() for line in lines if line.strip() and not line.lstrip().startswith("#")]


def build_exclusion_pattern(phrases: Sequence[str]) -> re.Pattern[str] | None:
    """One case-insensitive, whole-word regex for all phrases (``None`` if empty)."""
    unique = sorted({phrase.strip() for phrase in phrases if phrase.strip()}, key=len, reverse=True)
    if not unique:
        return None
    alternation = "|".join(re.escape(phrase) for phrase in unique)
    return re.compile(rf"(?<!\w)(?:{alternation})(?!\w)", re.IGNORECASE)


def filter_proposals(report: pd.DataFrame, pattern: re.Pattern[str] | None) -> pd.DataFrame:
    """Drop rows without proposal text and rows whose proposal matches ``pattern``."""
    keep = report["Proposal"] != NA
    if pattern is not None:
        keep &= report["Proposal"].map(lambda text: pattern.search(text) is None)
    return report[keep].reset_index(drop=True)


def order_columns(report: pd.DataFrame) -> pd.DataFrame:
    """Fixed column order: identity, meeting info, ballot fields, extras, provenance."""
    extras = sorted(
        (column for column in report.columns if column.startswith("extra ")),
        key=lambda column: int(column.split()[1]),
    )
    return report.reindex(columns=[*LEADING_COLUMNS, *extras, *TRAILING_COLUMNS])


def build_report(
    input_dirs: Sequence[Path],
    phrases_file: Path = DEFAULT_PHRASES_FILE,
    director_only: bool = False,
    workers: int = 1,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Process every workbook and return ``(report, issues)`` DataFrames."""
    files, skipped = collect_files(input_dirs)
    LOGGER.info("Found %d workbook(s); %d skipped", len(files), len(skipped))
    jobs = [(str(path), label, director_only) for path, label in files]

    workers = min(workers, len(jobs))
    if workers > 1:
        with ProcessPoolExecutor(max_workers=workers) as pool:
            results = list(pool.map(_process_job, jobs, chunksize=8))
    else:
        results = [_process_job(job) for job in jobs]

    rows = [row for result in results for row in result.rows]
    issues = [*skipped, *((result.source, issue) for result in results for issue in result.issues)]
    for source, issue in issues:
        LOGGER.warning("%s: %s", source, issue)

    report = order_columns(pd.DataFrame(rows)).fillna(NA)
    pattern = build_exclusion_pattern(load_phrases(phrases_file))
    filtered = filter_proposals(report, pattern)
    LOGGER.info("Kept %d of %d proposal rows after phrase filtering", len(filtered), len(report))
    return filtered, pd.DataFrame(issues, columns=["Source File", "Issue"])


def write_report(report: pd.DataFrame, issues: pd.DataFrame, output: Path) -> Path:
    """Write the ``Report`` and ``Issues`` sheets to ``output`` and return its path."""
    output.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        report.to_excel(writer, sheet_name="Report", index=False)
        issues.to_excel(writer, sheet_name="Issues", index=False)
    return output


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    """Parse CLI arguments; environment variables (or a ``.env`` file) supply defaults."""
    env_dirs = [Path(p) for p in os.getenv("BALLOT_INPUT_DIRS", "").split(os.pathsep) if p.strip()]
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument(
        "--input-dirs", nargs="+", type=Path, default=env_dirs or None,
        help="Folders containing ballot .xlsx files (env: BALLOT_INPUT_DIRS, os.pathsep-separated).",
    )
    parser.add_argument(
        "--output", type=Path, default=Path(os.getenv("BALLOT_OUTPUT", str(DEFAULT_OUTPUT))),
        help="Report path (env: BALLOT_OUTPUT; default: %(default)s).",
    )
    parser.add_argument(
        "--phrases-file", type=Path,
        default=Path(os.getenv("BALLOT_PHRASES_FILE", str(DEFAULT_PHRASES_FILE))),
        help="Phrase list used to drop routine proposals (env: BALLOT_PHRASES_FILE).",
    )
    parser.add_argument(
        "--director-only", action="store_true",
        help="Keep only rows that mention 'election of director' before phrase filtering.",
    )
    parser.add_argument(
        "--workers", type=int, default=max(1, (os.cpu_count() or 2) - 1),
        help="Worker processes (default: CPU count - 1; use 1 to run serially).",
    )
    parser.add_argument("--log-level", default="INFO", choices=["DEBUG", "INFO", "WARNING", "ERROR"])
    args = parser.parse_args(argv)
    if not args.input_dirs:
        parser.error("--input-dirs is required (or set BALLOT_INPUT_DIRS)")
    if args.workers < 1:
        parser.error("--workers must be at least 1")
    return args


def main(argv: Sequence[str] | None = None) -> int:
    """Entry point: build the report and return a process exit code."""
    load_dotenv()
    args = parse_args(argv)
    logging.basicConfig(level=args.log_level, format="%(levelname)s %(message)s")
    try:
        report, issues = build_report(args.input_dirs, args.phrases_file, args.director_only, args.workers)
    except FileNotFoundError as exc:
        LOGGER.error("%s", exc)
        return 1
    output = write_report(report, issues, args.output)
    LOGGER.info("Wrote %d rows and %d issue(s) to %s", len(report), len(issues), output)
    return 0


if __name__ == "__main__":
    sys.exit(main())
