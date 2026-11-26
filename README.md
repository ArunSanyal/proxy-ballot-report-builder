# Proxy Ballot Report Builder

Combines hundreds of per-meeting proxy-voting ballots (one Excel file per
company meeting) into **one clean Excel report**. Each proposal row carries
its meeting details, and routine items (auditor ratification, say-on-pay,
amendments...) are filtered out. What remains is mostly director elections.

## Why it exists

Ballot research was saved as one workbook per meeting, in two slightly
different layouts (2023-24 and 2024-25), with reviewer draft sheets, odd file
names and hand-made copies. Reviewing votes across companies meant opening
each file. This script turns ~2,800 workbooks into one sortable table in under
a minute. It also lists every file it could not handle cleanly instead of
silently dropping it.

## How it works

```
 sample_data/<season>/COMPANY_YYYY-MM-DD.xlsx
              │
              ▼
 collect_files ──► skip "- Copy" / "Copy of" duplicates and ~$ lock files ──► Issues
              │
              ▼   (one process per CPU core)
 process_file
   ├─ parse_filename      company + filing date (fixes 2024-14-03, 2024_04_24, ..._OLD)
   ├─ read_meeting_info   Meeting Info sheet read by label: Company / Meeting Date /
   │                      Proxy URL (hyperlink target) / CUSIP
   ├─ find_ballot_sheets  "Ballot", "FINAL APPROVED Ballot" (reviewer drafts ignored)
   └─ read_ballot_sheet   standardise columns, keep hyperlinks on their own row,
                          drop note rows that have no ID and no MGMT
              │
              ▼
 filter_proposals  drop empty proposals + whole-word match on config/negative_phrases.txt
              │
              ▼
 REPORT.xlsx   ├─ Report sheet (one row per proposal)
               └─ Issues sheet (skipped files, odd dates, missing sheets)
```

## Setup

Requires Python 3.10+ (tested on 3.12.10).

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate    macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
```

Optional: copy `.env.example` to `.env` to set default folders. Command-line
flags always override it. The project needs no API keys or credentials.

## Run on the sample data

```bash
python process_ballots.py --input-dirs sample_data/2023-2024 sample_data/2024-2025 --output output/REPORT.xlsx
```

| Flag | Default | Meaning |
|---|---|---|
| `--input-dirs` | `BALLOT_INPUT_DIRS` env var | One or more folders of ballot `.xlsx` files (searched recursively) |
| `--output` | `output/REPORT.xlsx` | Where to write the report |
| `--phrases-file` | `config/negative_phrases.txt` | Phrases that mark a proposal as routine |
| `--director-only` | off | Keep only rows mentioning "election of director" |
| `--workers` | CPU count − 1 | Parallel processes; `1` runs serially |
| `--log-level` | `INFO` | `DEBUG`, `INFO`, `WARNING`, `ERROR` |

Run the tests:

```bash
python -m pytest
```

## Example output

Console:

```
INFO Found 4 workbook(s); 0 skipped
WARNING 2023-2024/AGILENT TECHNOLOGIES, INC._2024-14-03.xlsx: flag: filing_date_day_month_swapped
WARNING 2024-2025/CARLISLE COMPANIES INCORPORATED_2025-04-30.xlsx: no final ballot sheet; file skipped (sheets: 'Meeting Info', 'Ballot Draft 1', 'Ballot Draft 2')
INFO Kept 9 of 16 proposal rows after phrase filtering
INFO Wrote 9 rows and 2 issue(s) to output/REPORT.xlsx
```

`Report` sheet (selected columns; the full file is in `sample_output/REPORT.xlsx`):

| Company | Filing Date | Meeting Date | Proposal | MGMT | Vote | Sheet | Row | Flags |
|---|---|---|---|---|---|---|---|---|
| AGILENT TECHNOLOGIES, INC. | 2024-03-14 | 2024-03-14 | Election of Director for a three-year term: Mala Anand | FOR | FOR | Ballot | 2 | filing_date_day_month_swapped |
| AGILENT TECHNOLOGIES, INC. | 2024-03-14 | 2024-03-14 | Election of Director for a three-year term: Koh Boon Hwee | FOR | AGAINST | Ballot | 3 | filing_date_day_month_swapped |
| WOODWARD, INC. | 2024-01-24 | 2024-01-24 | Election of Director to serve for a term of three years: Daniel G. Korte | FOR | AGAINST | Ballot | 4 | |
| UFP INDUSTRIES, INC. | 2025-04-23 | 2025-04-23 | Election of Director to serve until 2028: Joan A. Budden | FOR | FOR | FINAL APPROVED Ballot | 2 | |

All report columns: `Company, Filing Date, Meeting Company, Meeting Date,
Proxy URL, CUSIP, ID, Proposal, MGMT, Vote, Rationale, Comments, extra 1..10,
Source File, Sheet, Row, Flags`. Hyperlinks inside cells are kept as
`text <url>`.

## Project structure

```
.
├── process_ballots.py          # the whole pipeline + CLI
├── config/
│   └── negative_phrases.txt    # routine-proposal phrases (one per line)
├── sample_data/
│   ├── 2023-2024/              # 2 ballots, older layout
│   └── 2024-2025/              # 2 ballots, newer layout
├── sample_output/
│   └── REPORT.xlsx             # report generated from sample_data/
├── tests/
│   └── test_process_ballots.py
├── requirements.txt
├── pyproject.toml              # pytest settings
├── .env.example
├── .gitignore
└── .gitattributes
```

## Sample data: what was kept and why

The original project had ~2,800 workbooks plus two zip archives (~43 MB).
Only four ballots are kept, each chosen to exercise a specific code path:

| File | Why it is here |
|---|---|
| `2023-2024/WOODWARD, INC._2024-01-24.xlsx` | Standard older layout (`ID, Proposal, MGMT...`), director elections, a hyperlink in an extra column, routine items that the phrase filter removes |
| `2023-2024/AGILENT TECHNOLOGIES, INC._2024-14-03.xlsx` | Invalid file-name date (month 14) that gets swapped and flagged; proxy link stored as hyperlinked text "Proxy" |
| `2024-2025/UFP INDUSTRIES, INC._2025-04-23.xlsx` | Newer layout (`Proposal ID, Taxonomy, ...`), a `FINAL APPROVED Ballot` sheet next to a reviewer draft (`Ballot Draft 1`), and a "Not on ballot:" notes block that must not become proposals |
| `2024-2025/CARLISLE COMPANIES INCORPORATED_2025-04-30.xlsx` | Odd layout: only reviewer draft sheets (`Ballot Draft 1`, `Ballot Draft 2`), so the file is reported in the Issues sheet instead of silently skipped |

The sample workbooks are copies of the originals with these changes, and no
others, made to remove personal information:

- **Meeting Info:** the reviewer values next to `Researched:`, `Reviewed:` and
  `Pre-Approved:` were blanked (they held reviewers' initials).
- **Draft sheets:** reviewer draft sheets were originally named after the
  reviewer's initials (`XX Ballot`). They were renamed `Ballot Draft 1` and
  `Ballot Draft 2`. The script still ignores them, because only `Ballot` and
  `FINAL APPROVED Ballot` count as final ballot sheets.
- **Proponent name:** in the Agilent `Ballot` sheet, cell F8, the shareholder
  proponent's name was replaced with `[proponent]`.
- **Hidden column:** column A (`Proposal ID`) was hidden in the 2024-25
  ballot sheets. It is now visible; the data is unchanged.
- **Metadata:** author, last-modified-by and SharePoint/OneDrive document
  properties were stripped.

Director names and proxy links come from public SEC filings and were kept.
The vote rationales and comments are unchanged apart from the proponent name. Edge cases with no suitable real sample (a missing Meeting Info sheet,
files with both `Ballot` and `FINAL APPROVED Ballot`, `- Copy` duplicates,
`YYYY_MM_DD` dates) are covered by workbooks generated inside the tests.

## Known limitations

- **Phrase filtering is a heuristic.** Matching is whole-word, so `Comp` no
  longer removes "Company", but plurals are not matched either (`AMENDMENT`
  does not match "AMENDMENTS"). On the full dataset, about 9.5k of 22.7k kept
  rows literally say "Election of Director". The rest are mostly bare director
  names (newer layout) plus some non-routine items the list does not cover.
  `--director-only` is stricter but drops bare-name rows.
- **Reviewer-only files are skipped.** Workbooks that contain only draft sheets
  such as `Ballot Draft 1` / `Ballot Draft 2` (18 files in the full dataset) are listed
  in the Issues sheet, not merged. The script cannot tell which draft is final.
- **Note rows are detected by missing ID and MGMT.** On the full dataset this
  removed 828 note rows and no director elections. A real proposal missing
  both fields would be dropped.
- **Bad header cells.** A few sheets have junk in the first header cell (e.g.
  `Agai`, `f`). For those the ID ends up in an `extra` column.
- **At most 10 extra columns** are kept per sheet. Truncation is reported in
  the Issues sheet.
- **Reading is fast but not streamed.** Workbooks are opened in full
  openpyxl mode so hyperlinks can be read. That is fine for ~3k small files,
  but not tuned for very large workbooks.
