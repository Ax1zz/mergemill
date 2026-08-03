# mergemill — Specification

## One line

Turn a spreadsheet and a Word template into hundreds of finished documents — and catch the
mistakes *before* generating them, not after.

## Why this exists

Word Mail Merge is free and installed on nearly every office desktop, yet people routinely pay
freelancers $60–$600 to write bespoke VBA macros that do "mail merge, but actually usable".
That gap is the product.

Three things Mail Merge cannot do, documented verbatim by real users:

- **Save one file per record.** "How can I get this document to save as 20 individual record
  files?" — [learn.microsoft.com/answers #5053938](https://learn.microsoft.com/en-us/answers/questions/5053938/mail-merge-into-individual-files)
- **Name files from the data.** "I found a macro that lets me split the merged document after
  it's made, but it names the documents 1, 2, 3 etc. I have hundreds of documents I need to
  make, and renaming them manually is not workable." —
  [superuser.com/q/842306](https://superuser.com/questions/842306)
- **Export one PDF per record.** "I just can not export each pages to a pdf file separated. Is
  there any way ... Preferential using some Merge Field as file name?" —
  [superuser.com/q/1220625](https://superuser.com/questions/1220625)

And a fourth, the one people give up on entirely — **many-to-one**: one document per customer
containing all of that customer's line items. "I'd like to use my Excel data to merge with Word
to produce a letter for each ID which summarises each individual exam activity in tabular form"
— [learn.microsoft.com/answers #4800820](https://learn.microsoft.com/en-us/answers/questions/4800820/mail-merge-from-an-excel-spreadsheet-containing-du)

## Who it is for

| User | Job to be done |
| --- | --- |
| Legal / paralegal | Engagement letters, contracts, exhibit cover sheets from a matter list |
| HR | Offer letters, contract amendments, certificates from a roster |
| Education | Certificates, transcripts, per-student reports |
| Finance / ops | Invoices, statements, compliance forms per customer |
| Developers | A scriptable, CI-friendly document step with no Word and no cloud API |

Two distinct audiences, two interfaces: a CLI/library for technical users, and a local web UI
for the office user who will never open a terminal.

## The differentiating feature: preflight

The expensive failure is not a crash. It is generating 500 documents that are silently wrong —
a placeholder that never matched a column, two rows that produced the same filename and
overwrote each other, a blank cell that printed `None` into a contract.

`mergemill check` refuses to guess. It reports, before writing anything:

| Code | Severity | Check |
| --- | --- | --- |
| E001 | error | Template has a Jinja syntax error |
| E002 | error | Template placeholder has no matching column (with did-you-mean) |
| E003 | error | Filename pattern references an unknown field |
| E004 | error | Two or more rows produce the same output filename |
| E005 | error | Output filename is illegal on Windows or macOS |
| E006 | error | Data source has no rows |
| E007 | error | Two columns normalise to the same identifier |
| E008 | error | `--group-by` field does not exist |
| W101 | warning | Column present in data but never used by the template |
| W102 | warning | Blank cells in a column the template actually prints |
| W103 | warning | Template contains no placeholders at all |
| W104 | warning | Output directory already contains files that will be overwritten |
| W105 | warning | Group produces a single row — `--group-by` may be unnecessary |
| W106 | warning | Filename needed automatic fixing (illegal characters, length) |
| W107 | warning | A data column is shadowed by a built-in name and is unreachable |

Exit codes: `0` clean, `1` warnings only (with `--strict`, warnings become errors), `2` errors.

## Scope — in

- Input data: `.xlsx`, `.xlsm`, `.csv` (encoding + delimiter auto-detected, incl. UTF-8 BOM and CP1251)
- Template: `.docx` with Jinja2 syntax (docxtpl dialect), including headers and footers
- Output: `.docx`, and `.pdf` with no Word and no LibreOffice installed
- Filename patterns templated from row data, with safe sanitisation
- `--group-by` for many-to-one documents
- `--filter` expression for selecting rows
- `--dry-run`, `--limit`, `--skip-existing`
- A JSON manifest mapping every output file back to its source rows
- Header normalisation: `Client Name` in the sheet resolves to `client_name` in the template
- Unicode-safe throughout: Cyrillic, CJK and accented headers work as identifiers
- Sensible value rendering: blank cells render empty (never `None`), dates never print `00:00:00`
- Local web UI (`mergemill ui`) built on the standard library only

## Scope — explicitly out

Deliberately excluded so the tool does one thing well:

- Sending email. This generates files; your mail client sends them.
- Cloud storage / Google Sheets connectors. Point it at a downloaded file.
- Legacy `.doc` binary templates. Convert to `.docx` first.
- A template editor. Word is the template editor.
- Databases as a data source in v1.
- `.xls` (pre-2007 binary).
- Digital signatures, DRM, or document merging/splitting.

## Architecture

```
data.py       load xlsx/csv -> Dataset(columns, rows) with normalised unicode-safe keys
context.py    build the per-document context; shared so preflight and run cannot diverge
template.py   inspect .docx -> placeholders, raw tags, syntax errors (no rendering)
naming.py     render filename pattern -> sanitise for Win/macOS -> detect collisions
preflight.py  pure functions: (Dataset, TemplateInfo, Options) -> [Finding]
render.py     build a RenderPlan, execute it, isolate per-row failures, write manifest
jinjaenv.py   shared Jinja environment: finalize + date/number/currency filters
report.py     terminal formatting, ANSI colour, NO_COLOR aware
cli.py        argparse front end: init / inspect / check / run / ui
webui.py      stdlib http.server + embedded single-page UI, localhost only
```

Core rule: `preflight.py` is pure and side-effect free, so every rule is unit-testable without
touching the filesystem.

## Non-functional requirements

- Python 3.9+; runtime dependencies limited to `docxtpl` and `openpyxl` (PDF is an optional extra)
- No network access at runtime, ever. Documents may contain confidential data.
- A failing row must not abort the batch; failures are collected and reported, exit code non-zero
- Documents are built in a scratch directory and moved into place only when complete, so a
  failure never leaves a half-written file that looks finished
- Deterministic output ordering for reproducible runs
- The web UI binds to `127.0.0.1` only and never uploads anything
