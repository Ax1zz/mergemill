"""Shared fixtures: builders for real .docx templates and .xlsx workbooks.

Tests use genuine Office files rather than mocks. The whole product is about
correctly handling real OOXML, so testing against fakes would test nothing.
"""

import pytest
from docx import Document
from openpyxl import Workbook


@pytest.fixture
def make_docx(tmp_path):
    """Create a .docx containing the given paragraphs."""

    def _make(paragraphs, name="template.docx", header=None, table_rows=None):
        document = Document()
        for text in paragraphs:
            document.add_paragraph(text)
        if header:
            document.sections[0].header.paragraphs[0].text = header
        if table_rows:
            table = document.add_table(rows=len(table_rows),
                                       cols=max(len(r) for r in table_rows))
            for row_index, row in enumerate(table_rows):
                for col_index, cell_text in enumerate(row):
                    table.rows[row_index].cells[col_index].text = cell_text
        path = tmp_path / name
        document.save(str(path))
        return str(path)

    return _make


@pytest.fixture
def make_xlsx(tmp_path):
    """Create an .xlsx from a header row plus data rows."""

    def _make(headers, rows, name="data.xlsx", sheet="Sheet1"):
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = sheet
        worksheet.append(list(headers))
        for row in rows:
            worksheet.append(list(row))
        path = tmp_path / name
        workbook.save(str(path))
        return str(path)

    return _make


@pytest.fixture
def make_csv(tmp_path):
    """Write raw bytes as a .csv so encoding handling can be tested."""

    def _make(content, name="data.csv", encoding="utf-8"):
        path = tmp_path / name
        payload = content.encode(encoding) if isinstance(content, str) else content
        path.write_bytes(payload)
        return str(path)

    return _make
