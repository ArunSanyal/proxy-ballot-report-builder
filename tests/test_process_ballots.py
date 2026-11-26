"""Tests for process_ballots.py. Workbooks are generated in tmp_path; the
end-to-end tests also run on the committed sample_data/ folder."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

import process_ballots as pb

SAMPLE_DIR = Path(__file__).resolve().parents[1] / "sample_data"
HEADER = ["ID", "Proposal", "MGMT", "Vote", "Rationale", "Comments", None]
META_ROWS = [
    ["Company:", "ACME CORP"],
    ["Meeting Date:", "2025-05-01"],
    ["Proxy Link:", "Proxy"],
    ["CUSIP:", "123456789"],
    ["Broadridge ID:", "999"],
]


def make_workbook(
    path: Path,
    sheets: dict[str, list[list[Any]]],
    links: dict[tuple[str, str], str] | None = None,
) -> Path:
    """Write a workbook with the given sheets; ``links`` maps (sheet, cell) -> URL."""
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name, rows in sheets.items():
        sheet = workbook.create_sheet(name)
        for row in rows:
            sheet.append(row)
    for (sheet_name, coordinate), url in (links or {}).items():
        workbook[sheet_name][coordinate].hyperlink = url
    workbook.save(path)
    return path


# --------------------------------------------------------------------------- #
# File names and dates
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("2024-05-14", ("2024-05-14", None)),
        ("2024-14-03", ("2024-03-14", "filing_date_day_month_swapped")),
        ("2024-04-24-", ("2024-04-24", "filing_date_cleaned")),
        ("2024-14-14", (pb.NA, "invalid_filing_date")),
        ("not-a-date", (pb.NA, "invalid_filing_date")),
    ],
)
def test_normalize_date(raw: str, expected: tuple[str, str | None]) -> None:
    assert pb.normalize_date(raw) == expected


def test_parse_filename_uses_last_underscore() -> None:
    info = pb.parse_filename("Ex._AGAINST Vote_Acme, Inc._2024-07-16.xlsx")
    assert info == pb.FilenameInfo("EX._AGAINST VOTE_ACME, INC.", "2024-07-16")


def test_parse_filename_without_date() -> None:
    assert pb.parse_filename("ACME.xlsx").flags == ("no_filing_date_in_name",)


@pytest.mark.parametrize(
    ("name", "expected"),
    [
        ("ACME CORP_2024_04_24.xlsx", pb.FilenameInfo("ACME CORP", "2024-04-24", ("filing_date_cleaned",))),
        ("ACME CORP_2024-03-28_OLD.xlsx", pb.FilenameInfo("ACME CORP", "2024-03-28", ("extra_text_after_date",))),
        ("ACME CORP _2024-04-25.xlsx", pb.FilenameInfo("ACME CORP", "2024-04-25")),
        ("ACME CORP_2024-04-24-.xlsx", pb.FilenameInfo("ACME CORP", "2024-04-24")),
    ],
)
def test_parse_filename_irregular_names(name: str, expected: pb.FilenameInfo) -> None:
    assert pb.parse_filename(name) == expected


@pytest.mark.parametrize(
    ("name", "is_copy"),
    [("AECOM_2025-02-28 - Copy.xlsx", True), ("AECOM_2025-02-28 - Copy (2).xlsx", True),
     ("ACME_2024-02-06 - Copy reviewer edits.xlsx", True), ("ACME_2024_02_01 - CopyMF.xlsx", True),
     ("Copy of ACME_2024_02_01.xlsx", True),
     ("AECOM_2025-02-28.xlsx", False), ("COPYRIGHT CO_2025-01-01.xlsx", False)],
)
def test_is_copy_file(name: str, is_copy: bool) -> None:
    assert pb.is_copy_file(Path(name)) is is_copy


# --------------------------------------------------------------------------- #
# Text helpers and phrase filter
# --------------------------------------------------------------------------- #
def test_wrap_urls_is_idempotent_and_keeps_punctuation() -> None:
    text = "See https://example.com/a. and <https://example.com/b>"
    once = pb.wrap_urls(text)
    assert once == "See <https://example.com/a>. and <https://example.com/b>"
    assert pb.wrap_urls(once) == once


def test_exclusion_pattern_matches_whole_words_only() -> None:
    pattern = pb.build_exclusion_pattern(["Comp", "Note:", "Advisory"])
    assert pattern is not None
    assert pattern.search("Approve Comp plan")
    assert pattern.search("NOTE: see proxy")
    assert pattern.search("advisory vote")
    assert not pattern.search("Election of Director of the Company")
    assert not pattern.search("Compensation committee chair")


def test_filter_proposals_drops_na_and_matches() -> None:
    frame = pd.DataFrame({"Proposal": ["Election of Director: A", pb.NA, "Advisory vote on pay"]})
    result = pb.filter_proposals(frame, pb.build_exclusion_pattern(["Advisory"]))
    assert result["Proposal"].tolist() == ["Election of Director: A"]


def test_load_phrases_ignores_comments(tmp_path: Path) -> None:
    phrases = tmp_path / "phrases.txt"
    phrases.write_text("# comment\n\nComp\n  Note:  \n", encoding="utf-8")
    assert pb.load_phrases(phrases) == ["Comp", "Note:"]


# --------------------------------------------------------------------------- #
# Workbook reading (the original bugs)
# --------------------------------------------------------------------------- #
def test_meeting_info_is_not_shifted(tmp_path: Path) -> None:
    path = make_workbook(
        tmp_path / "ACME CORP_2025-05-01.xlsx",
        {"Meeting Info": META_ROWS, "Ballot": [HEADER, ["1", "Election of Director: A", "FOR", "FOR"]]},
        links={("Meeting Info", "B3"): "https://www.sec.gov/acme.htm"},
    )
    info, flags = pb.read_meeting_info(load_workbook(path))
    assert flags == []
    assert info == {
        "Meeting Company": "ACME CORP",
        "Meeting Date": "2025-05-01",
        "Proxy URL": "https://www.sec.gov/acme.htm",
        "CUSIP": "123456789",
    }


def test_file_without_meeting_info_is_processed(tmp_path: Path) -> None:
    path = make_workbook(
        tmp_path / "ACME CORP_2025-05-01.xlsx",
        {"Ballot": [HEADER, ["1", "Election of Director: A", "FOR", "FOR"]], "Notes": [["x"]]},
    )
    result = pb.process_file(path, "x.xlsx")
    assert len(result.rows) == 1
    assert result.rows[0]["Meeting Company"] == "ACME CORP"
    assert result.rows[0]["Flags"] == "no_meeting_info_sheet"


def test_all_ballot_sheets_are_kept(tmp_path: Path) -> None:
    path = make_workbook(
        tmp_path / "ACME CORP_2025-05-01.xlsx",
        {
            "Meeting Info": META_ROWS,
            "Ballot": [HEADER, ["1", "Election of Director: A", "FOR", "FOR"]],
            "FINAL APPROVED Ballot ": [HEADER, ["2", "Election of Director: B", "FOR", "AGAINST"]],
            "Ballot Draft 1": [HEADER, ["3", "Reviewer draft", "FOR", "FOR"]],
        },
    )
    rows = pb.process_file(path, "x.xlsx").rows
    assert [(row["Sheet"], row["Proposal"]) for row in rows] == [
        ("Ballot", "Election of Director: A"),
        ("FINAL APPROVED Ballot", "Election of Director: B"),
    ]


def test_hyperlinks_stay_on_their_own_row_with_director_filter(tmp_path: Path) -> None:
    path = make_workbook(
        tmp_path / "ACME CORP_2025-05-01.xlsx",
        {
            "Meeting Info": META_ROWS,
            "Ballot": [
                HEADER,
                ["1", "Ratify auditors", "FOR", "FOR", None, None, "Auditor link"],
                ["2", "Election of Director: B", "FOR", "AGAINST", None, None, "Report"],
            ],
        },
        links={("Ballot", "G2"): "https://example.com/auditor", ("Ballot", "G3"): "https://example.com/report"},
    )
    rows = pb.process_file(path, "x.xlsx", director_only=True).rows
    assert len(rows) == 1
    assert rows[0]["Row"] == 3
    assert rows[0]["extra 1"] == "Report <https://example.com/report>"


def test_notes_below_table_are_not_proposals(tmp_path: Path) -> None:
    path = make_workbook(
        tmp_path / "ACME CORP_2025-05-01.xlsx",
        {
            "Meeting Info": META_ROWS,
            "Ballot": [
                HEADER,
                ["1", "Election of Director: A", "FOR", "FOR"],
                [None] * 7,
                ["2", "Election of Director: B", "FOR", "FOR"],
                [None, "Not on ballot: Jane Doe"],
            ],
        },
    )
    proposals = [row["Proposal"] for row in pb.process_file(path, "x.xlsx").rows]
    assert proposals == ["Election of Director: A", "Election of Director: B"]


def test_copies_are_skipped_and_reported(tmp_path: Path) -> None:
    sheets: dict[str, list[list[Any]]] = {
        "Meeting Info": META_ROWS,
        "Ballot": [HEADER, ["1", "Election of Director: A", "FOR", "FOR"]],
    }
    make_workbook(tmp_path / "ACME CORP_2025-05-01.xlsx", sheets)
    make_workbook(tmp_path / "ACME CORP_2025-05-01 - Copy.xlsx", sheets)
    files, skipped = pb.collect_files([tmp_path])
    assert [path.name for path, _ in files] == ["ACME CORP_2025-05-01.xlsx"]
    assert skipped[0][1] == "manual copy of another ballot file skipped"


# --------------------------------------------------------------------------- #
# End to end on sample_data/
# --------------------------------------------------------------------------- #
def test_build_report_on_sample_data() -> None:
    report, issues = pb.build_report(
        [SAMPLE_DIR / "2023-2024", SAMPLE_DIR / "2024-2025"], director_only=False, workers=1
    )
    assert len(report) == 9
    assert set(report["Company"]) == {"AGILENT TECHNOLOGIES, INC.", "WOODWARD, INC.", "UFP INDUSTRIES, INC."}
    assert report["Proposal"].str.contains("Election of Director", case=False).all()

    agilent = report[report["Company"] == "AGILENT TECHNOLOGIES, INC."].iloc[0]
    assert agilent["Filing Date"] == "2024-03-14"
    assert agilent["Meeting Date"] == "2024-03-14"
    assert agilent["Proxy URL"].startswith("https://www.sec.gov/")
    assert agilent["Flags"] == "filing_date_day_month_swapped"

    assert set(report.loc[report["Company"] == "UFP INDUSTRIES, INC.", "Sheet"]) == {"FINAL APPROVED Ballot"}
    assert any("no final ballot sheet" in issue for issue in issues["Issue"])


def test_cli_writes_report(tmp_path: Path) -> None:
    output = tmp_path / "out" / "REPORT.xlsx"
    exit_code = pb.main(
        ["--input-dirs", str(SAMPLE_DIR / "2023-2024"), "--output", str(output), "--workers", "1"]
    )
    assert exit_code == 0
    sheets = pd.read_excel(output, sheet_name=None, keep_default_na=False)
    assert set(sheets) == {"Report", "Issues"}
    assert len(sheets["Report"]) == 7


def test_cli_missing_input_dir_returns_error(tmp_path: Path) -> None:
    assert pb.main(["--input-dirs", str(tmp_path / "missing"), "--workers", "1"]) == 1
