"""Loading tabular data from .xlsx / .xlsm / .csv into a normalised Dataset.

Design notes
------------
*Header normalisation.* Spreadsheet headers are written for humans: ``Client Name``,
``Сумма, руб.``, ``Start date``. Jinja needs identifiers. Every column therefore gets
a normalised key (``client_name``, ``сумма_руб``, ``start_date``) while the original
text is retained for error messages. Both forms resolve in templates, so a user can
write whichever they expect.

*Unicode.* Normalisation preserves letters in any script, so Cyrillic, Greek and CJK
headers become usable identifiers rather than being stripped to nothing.

*Encoding.* CSV files in the wild are UTF-8, UTF-8-with-BOM or a legacy codepage
(CP1251 is still common for Russian-language exports). Encodings are tried in order
and the first that decodes cleanly wins.
"""

import csv
import io
import os
import re
import unicodedata

from .errors import DataError

#: Encodings attempted, in order, when reading a CSV file.
CSV_ENCODINGS = ("utf-8-sig", "utf-8", "cp1251", "cp1252", "latin-1")

#: Extensions understood by :func:`load`.
EXCEL_SUFFIXES = (".xlsx", ".xlsm")
CSV_SUFFIXES = (".csv", ".tsv", ".txt")

_NON_IDENT = re.compile(r"[^\w]+", re.UNICODE)
_UNDERSCORES = re.compile(r"_{2,}")


def normalise_key(header, position=0):
    """Turn a human column header into a Jinja-safe identifier.

    >>> normalise_key("Client Name")
    'client_name'
    >>> normalise_key("Amount, USD")
    'amount_usd'
    >>> normalise_key("  ")
    'column_1'
    """
    text = "" if header is None else str(header)
    # Normalise compatibility forms so full-width and accented text behave.
    text = unicodedata.normalize("NFKC", text).strip().lower()
    text = _NON_IDENT.sub("_", text)
    text = _UNDERSCORES.sub("_", text).strip("_")
    if not text:
        return "column_{0}".format(position + 1)
    if text[0].isdigit():
        text = "col_" + text
    return text


class Column(object):
    """A single spreadsheet column."""

    __slots__ = ("original", "key", "index")

    def __init__(self, original, key, index):
        self.original = original
        self.key = key
        self.index = index

    def __repr__(self):
        return "Column(original={0!r}, key={1!r}, index={2})".format(
            self.original, self.key, self.index
        )

    def __eq__(self, other):
        return (
            isinstance(other, Column)
            and self.original == other.original
            and self.key == other.key
            and self.index == other.index
        )


class Dataset(object):
    """Rows of data plus the column metadata needed for good error messages."""

    def __init__(self, columns, rows, row_numbers, source, sheet=None,
                 duplicate_keys=None):
        self.columns = columns
        self.rows = rows
        #: 1-based spreadsheet line number for each row, for user-facing messages.
        self.row_numbers = row_numbers
        self.source = source
        self.sheet = sheet
        #: {normalised_key: [original headers]} for keys claimed by 2+ columns.
        self.duplicate_keys = duplicate_keys or {}

    def __len__(self):
        return len(self.rows)

    @property
    def keys(self):
        return [c.key for c in self.columns]

    @property
    def originals(self):
        return [c.original for c in self.columns]

    def label_for(self, key):
        """Original header text for a normalised key, falling back to the key."""
        for column in self.columns:
            if column.key == key:
                return column.original
        return key

    def column_values(self, key):
        return [row.get(key) for row in self.rows]


def _blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def _build_columns(raw_headers):
    """Create Column objects and detect keys claimed by more than one header."""
    columns = []
    seen = {}
    duplicates = {}
    for index, raw in enumerate(raw_headers):
        key = normalise_key(raw, index)
        original = "" if raw is None else str(raw).strip()
        if not original:
            original = "(column {0})".format(index + 1)
        if key in seen:
            duplicates.setdefault(key, [seen[key]]).append(original)
            # Keep the column addressable rather than silently dropping data.
            key = "{0}_{1}".format(key, index + 1)
        else:
            seen[key] = original
        columns.append(Column(original, key, index))
    return columns, duplicates


def _rows_from_matrix(columns, matrix, first_data_line):
    """Convert a list-of-lists into row dicts, skipping fully blank rows."""
    rows = []
    numbers = []
    width = len(columns)
    for offset, raw_row in enumerate(matrix):
        if all(_blank(cell) for cell in raw_row):
            continue
        record = {}
        for column in columns:
            value = raw_row[column.index] if column.index < len(raw_row) else None
            if isinstance(value, str):
                value = value.strip()
            record[column.key] = value
        # Aliases under the original header let a template use either spelling.
        for column in columns:
            original = column.original
            if original and original not in record:
                record[original] = record[column.key]
        rows.append(record)
        numbers.append(first_data_line + offset)
    if width == 0:
        raise DataError("The data source has no columns.")
    return rows, numbers


def _load_excel(path, sheet_name=None):
    try:
        from openpyxl import load_workbook
    except ImportError as exc:  # pragma: no cover - dependency is declared
        raise DataError("openpyxl is required to read Excel files: {0}".format(exc))

    try:
        # data_only=True yields cached formula results rather than "=A1*B1".
        workbook = load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        raise DataError(
            "Could not open {0} as an Excel workbook.\n  {1}\n"
            "  If this is a legacy .xls file, re-save it as .xlsx first.".format(
                path, exc
            )
        )

    try:
        if sheet_name is not None:
            if sheet_name not in workbook.sheetnames:
                raise DataError(
                    "Sheet {0!r} not found in {1}.\n  Available sheets: {2}".format(
                        sheet_name, path, ", ".join(workbook.sheetnames) or "(none)"
                    )
                )
            worksheet = workbook[sheet_name]
        else:
            worksheet = workbook[workbook.sheetnames[0]]

        matrix = [list(row) for row in worksheet.iter_rows(values_only=True)]
    finally:
        workbook.close()

    # Skip leading blank rows so a title row above the header does not break things.
    start = 0
    while start < len(matrix) and all(_blank(c) for c in matrix[start]):
        start += 1
    if start >= len(matrix):
        raise DataError("Sheet {0!r} in {1} is empty.".format(worksheet.title, path))

    headers = matrix[start]
    # Trim trailing all-empty columns that Excel often reports.
    while headers and _blank(headers[-1]):
        headers = headers[:-1]
    columns, duplicates = _build_columns(headers)
    rows, numbers = _rows_from_matrix(columns, matrix[start + 1:], start + 2)
    return Dataset(columns, rows, numbers, str(path), worksheet.title, duplicates)


def _decode_csv_bytes(raw, path):
    last_error = None
    for encoding in CSV_ENCODINGS:
        try:
            text = raw.decode(encoding)
        except (UnicodeDecodeError, LookupError) as exc:
            last_error = exc
            continue
        # A stray replacement char usually means we guessed wrong; keep looking.
        if "�" in text and encoding != CSV_ENCODINGS[-1]:
            last_error = "replacement characters present"
            continue
        return text, encoding
    raise DataError(
        "Could not decode {0} as text (tried {1}). Last error: {2}".format(
            path, ", ".join(CSV_ENCODINGS), last_error
        )
    )


def _sniff_delimiter(sample, path):
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        # Sniffer is unreliable on short or single-column files; count instead.
        first_line = sample.splitlines()[0] if sample.splitlines() else ""
        counts = {d: first_line.count(d) for d in (",", ";", "\t", "|")}
        best = max(counts, key=lambda d: counts[d])
        return best if counts[best] > 0 else ","


def _load_csv(path, delimiter=None):
    try:
        with open(path, "rb") as handle:
            raw = handle.read()
    except OSError as exc:
        raise DataError("Could not read {0}: {1}".format(path, exc))

    if not raw.strip():
        raise DataError("{0} is empty.".format(path))

    text, _encoding = _decode_csv_bytes(raw, path)
    if delimiter is None:
        delimiter = _sniff_delimiter(text[:8192], path)

    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    matrix = [row for row in reader]
    start = 0
    while start < len(matrix) and all(_blank(c) for c in matrix[start]):
        start += 1
    if start >= len(matrix):
        raise DataError("{0} contains no usable rows.".format(path))

    headers = matrix[start]
    while headers and _blank(headers[-1]):
        headers = headers[:-1]
    columns, duplicates = _build_columns(headers)
    rows, numbers = _rows_from_matrix(columns, matrix[start + 1:], start + 2)
    return Dataset(columns, rows, numbers, str(path), None, duplicates)


def load(path, sheet=None, delimiter=None):
    """Load a data source, dispatching on file extension.

    Raises :class:`~mergemill.errors.DataError` with an actionable message for
    anything the user can fix.
    """
    path = str(path)
    if not os.path.exists(path):
        raise DataError("Data file not found: {0}".format(path))
    if os.path.isdir(path):
        raise DataError("{0} is a directory, not a data file.".format(path))

    suffix = os.path.splitext(path)[1].lower()
    if suffix in EXCEL_SUFFIXES:
        return _load_excel(path, sheet)
    if suffix in CSV_SUFFIXES:
        if suffix == ".tsv" and delimiter is None:
            delimiter = "\t"
        return _load_csv(path, delimiter)
    if suffix == ".xls":
        raise DataError(
            "Legacy .xls files are not supported. Open it and 'Save As' .xlsx, "
            "then try again."
        )
    raise DataError(
        "Unsupported data format {0!r}. Supported: {1}".format(
            suffix or "(no extension)",
            ", ".join(EXCEL_SUFFIXES + CSV_SUFFIXES),
        )
    )


def group_rows(dataset, group_key):
    """Group rows by a column value for many-to-one document generation.

    Returns a list of ``(group_value, [row, ...], [row_number, ...])`` preserving
    first-appearance order so output is deterministic.
    """
    if group_key not in dataset.keys:
        raise DataError(
            "Cannot group by {0!r}: no such column. Available: {1}".format(
                group_key, ", ".join(dataset.keys)
            )
        )
    order = []
    buckets = {}
    for row, number in zip(dataset.rows, dataset.row_numbers):
        raw = row.get(group_key)
        value = "" if raw is None else str(raw).strip()
        if value not in buckets:
            buckets[value] = ([], [])
            order.append(value)
        buckets[value][0].append(row)
        buckets[value][1].append(number)
    return [(value, buckets[value][0], buckets[value][1]) for value in order]
