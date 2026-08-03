"""Generate a runnable example so a first-time user succeeds in under a minute.

Two scenarios are produced, because they exercise the two halves of the tool:

* ``letter.docx`` + ``clients.xlsx`` - one document per row, the classic case
  Word Mail Merge half-solves.
* ``invoice.docx`` + ``line-items.xlsx`` - one document per *group*, each
  containing many rows. This is the many-to-one merge Word cannot do at all.
"""

import datetime
import os


def _styled(document):
    """Apply a restrained, professional look so the output is not Word default."""
    from docx.shared import Pt, RGBColor

    normal = document.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    for level, size in (("Title", 22), ("Heading 1", 14), ("Heading 2", 11.5)):
        try:
            style = document.styles[level]
        except KeyError:  # pragma: no cover - style set varies by python-docx version
            continue
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
        style.font.name = "Calibri"
    return document


def _build_letter_template(path):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    document = _styled(Document())
    header = document.sections[0].header.paragraphs[0]
    header.text = "{{ firm_name }}"
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    document.add_paragraph("{{ generated_on }}").alignment = WD_ALIGN_PARAGRAPH.RIGHT
    document.add_paragraph()
    document.add_paragraph("{{ client_name }}")
    document.add_paragraph("{{ address }}")
    document.add_paragraph("{{ city }}, {{ country }}")
    document.add_paragraph()
    document.add_heading("Engagement Letter — {{ matter }}", level=1)
    document.add_paragraph(
        "Dear {{ contact_first_name }},"
    )
    document.add_paragraph(
        "Thank you for instructing {{ firm_name }} in connection with {{ matter }}. "
        "This letter confirms the terms on which we will act."
    )
    document.add_paragraph(
        "Our fee for this matter is {{ fee | num(2) }} {{ currency }}, payable within "
        "{{ payment_terms }} days of invoice. Work will commence on {{ start_date }}."
    )
    document.add_paragraph(
        "{% if retainer %}A retainer of {{ retainer | num(2) }} {{ currency }} is "
        "payable before work begins.{% endif %}"
    )
    document.add_paragraph(
        "{% if priority %}This matter has been marked PRIORITY and will be allocated "
        "to a senior fee earner.{% endif %}"
    )
    document.add_paragraph()
    document.add_paragraph("Yours sincerely,")
    document.add_paragraph()
    document.add_paragraph("{{ fee_earner }}")
    document.add_paragraph("{{ firm_name }}")
    document.save(path)
    return path


def _build_invoice_template(path):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    document = _styled(Document())
    title = document.add_heading("INVOICE", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    document.add_paragraph("Invoice number: {{ group_value }}")
    document.add_paragraph("Client: {{ client_name }}")
    document.add_paragraph("Date: {{ invoice_date }}")
    document.add_paragraph()

    table = document.add_table(rows=4, cols=4)
    table.style = "Light Grid Accent 1"
    headers = ("Description", "Qty", "Unit price", "Line total")
    for index, text in enumerate(headers):
        table.rows[0].cells[index].text = text
    # Row-loop tags must sit in their own rows; the rows between them repeat.
    table.rows[1].cells[0].text = "{%tr for line in rows %}"
    table.rows[2].cells[0].text = "{{ line.description }}"
    table.rows[2].cells[1].text = "{{ line.quantity }}"
    table.rows[2].cells[2].text = "{{ line.unit_price | num(2) }}"
    table.rows[2].cells[3].text = "{{ (line.quantity * line.unit_price) | num(2) }}"
    table.rows[3].cells[0].text = "{%tr endfor %}"

    document.add_paragraph()
    total = document.add_paragraph(
        "Total: {{ rows | sum(attribute='line_total') | num(2) }} {{ currency }}"
    )
    total.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    document.add_paragraph(
        "{{ group_count }} line item(s) on this invoice."
    ).alignment = WD_ALIGN_PARAGRAPH.RIGHT
    document.save(path)
    return path


def _build_clients_workbook(path):
    from openpyxl import Workbook

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Clients"
    sheet.append([
        "Client Name", "Contact First Name", "Address", "City", "Country",
        "Matter", "Fee", "Currency", "Payment Terms", "Start Date",
        "Retainer", "Priority", "Fee Earner", "Firm Name",
    ])
    today = datetime.date.today()
    rows = [
        ["Northwind Trading Ltd", "Alice", "42 Dock Road", "Bristol", "United Kingdom",
         "Supply agreement review", 2400, "GBP", 14, today, 500, True,
         "R. Okonkwo", "Fenwick & Hale"],
        ["Blaumeise GmbH", "Jonas", "Hauptstraße 8", "Leipzig", "Germany",
         "Distribution contract", 3150.5, "GBP", 30, today, 0, False,
         "R. Okonkwo", "Fenwick & Hale"],
        ["Studio Marchetti", "Elena", "Via Roma 17", "Bologna", "Italy",
         "Trade mark opposition", 1875, "GBP", 30, today, 0, True,
         "S. Bakker", "Fenwick & Hale"],
        ["Aurora Foods Inc", "Marcus", "900 Lakeshore Dr", "Chicago", "United States",
         "Supplier dispute", 5400, "GBP", 21, today, 1000, False,
         "S. Bakker", "Fenwick & Hale"],
        ["Кедр ООО", "Ирина", "ул. Лесная, 4", "Новосибирск", "Russia",
         "Лицензионное соглашение", 2100, "GBP", 30, today, 0, False,
         "R. Okonkwo", "Fenwick & Hale"],
    ]
    for row in rows:
        sheet.append(row)
    for column, width in zip("ABCDEFGHIJKLMN",
                             [24, 18, 20, 14, 16, 26, 10, 10, 14, 12, 10, 9, 14, 18]):
        sheet.column_dimensions[column].width = width
    workbook.save(path)
    return path


def _build_line_items_workbook(path):
    from openpyxl import Workbook

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Lines"
    sheet.append([
        "Invoice No", "Client Name", "Invoice Date", "Description",
        "Quantity", "Unit Price", "Line Total", "Currency",
    ])
    today = datetime.date.today()
    rows = [
        ["INV-1001", "Northwind Trading Ltd", today, "Contract review", 4, 180, 720, "GBP"],
        ["INV-1001", "Northwind Trading Ltd", today, "Client call", 2, 180, 360, "GBP"],
        ["INV-1001", "Northwind Trading Ltd", today, "Drafting amendments", 6, 180, 1080, "GBP"],
        ["INV-1002", "Blaumeise GmbH", today, "Distribution advice", 3, 210, 630, "GBP"],
        ["INV-1002", "Blaumeise GmbH", today, "Translation review", 1.5, 210, 315, "GBP"],
        ["INV-1003", "Studio Marchetti", today, "Opposition filing", 5, 175, 875, "GBP"],
        ["INV-1003", "Studio Marchetti", today, "Evidence bundle", 2, 175, 350, "GBP"],
        ["INV-1003", "Studio Marchetti", today, "Hearing preparation", 8, 175, 1400, "GBP"],
    ]
    for row in rows:
        sheet.append(row)
    for column, width in zip("ABCDEFGH", [12, 24, 14, 26, 10, 12, 12, 10]):
        sheet.column_dimensions[column].width = width
    workbook.save(path)
    return path


README_TEXT = """# mergemill example

Two scenarios, both runnable straight away.

## 1. One document per row

    mergemill check letter.docx clients.xlsx --name "{{ client_name }}"
    mergemill run   letter.docx clients.xlsx -o out --name "{{ client_name }}"

## 2. One document per group (many-to-one)

Each invoice collects every line item belonging to it. Word Mail Merge cannot
do this at all.

    mergemill run invoice.docx line-items.xlsx -o out \\
        --group-by invoice_no --name "{{ group_value }}"

## Try breaking it on purpose

Point the name pattern at a column that repeats and preflight will refuse to
run rather than silently overwrite files:

    mergemill check invoice.docx line-items.xlsx --name "{{ client_name }}"
"""


def write_example(directory):
    """Create the example files, returning the paths in a sensible order."""
    directory = str(directory)
    os.makedirs(directory, exist_ok=True)

    letter = os.path.join(directory, "letter.docx")
    clients = os.path.join(directory, "clients.xlsx")
    invoice = os.path.join(directory, "invoice.docx")
    lines = os.path.join(directory, "line-items.xlsx")
    readme = os.path.join(directory, "README.md")

    _build_letter_template(letter)
    _build_clients_workbook(clients)
    _build_invoice_template(invoice)
    _build_line_items_workbook(lines)
    with open(readme, "w", encoding="utf-8") as handle:
        handle.write(README_TEXT)

    return [letter, clients, invoice, lines, readme]
