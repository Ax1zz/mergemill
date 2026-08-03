"""Loading spreadsheets and CSVs, and normalising headers."""

import datetime

import pytest

from mergemill import data
from mergemill.errors import DataError


class TestNormaliseKey:
    @pytest.mark.parametrize("header,expected", [
        ("Client Name", "client_name"),
        ("  Spaced  Out  ", "spaced_out"),
        ("Amount, USD", "amount_usd"),
        ("E-mail Address", "e_mail_address"),
        ("already_ok", "already_ok"),
        ("UPPER", "upper"),
        ("Total (net)", "total_net"),
        ("a//b", "a_b"),
    ])
    def test_common_headers(self, header, expected):
        assert data.normalise_key(header) == expected

    def test_blank_header_gets_positional_name(self):
        assert data.normalise_key("", 0) == "column_1"
        assert data.normalise_key(None, 4) == "column_5"

    def test_leading_digit_is_prefixed(self):
        # Jinja cannot resolve a name starting with a digit.
        assert data.normalise_key("2024 Total") == "col_2024_total"

    def test_unicode_is_preserved_not_stripped(self):
        # Cyrillic headers must survive; stripping them would leave column_N.
        assert data.normalise_key("ФИО клиента") == "фио_клиента"
        assert data.normalise_key("Сумма, руб.") == "сумма_руб"
        assert data.normalise_key("お名前") == "お名前"

    def test_fullwidth_is_normalised(self):
        assert data.normalise_key("Ｎａｍｅ") == "name"


class TestLoadExcel:
    def test_reads_headers_and_rows(self, make_xlsx):
        path = make_xlsx(["Client Name", "Fee"], [["Acme", 100], ["Beta", 200]])
        dataset = data.load(path)
        assert dataset.keys == ["client_name", "fee"]
        assert len(dataset) == 2
        assert dataset.rows[0]["client_name"] == "Acme"
        assert dataset.rows[1]["fee"] == 200

    def test_original_header_is_also_addressable(self, make_xlsx):
        path = make_xlsx(["Client Name"], [["Acme"]])
        dataset = data.load(path)
        assert dataset.rows[0]["Client Name"] == "Acme"

    def test_row_numbers_match_the_spreadsheet(self, make_xlsx):
        path = make_xlsx(["A"], [["x"], ["y"]])
        dataset = data.load(path)
        # Header is line 1, so data starts at line 2.
        assert dataset.row_numbers == [2, 3]

    def test_fully_blank_rows_are_skipped(self, make_xlsx):
        path = make_xlsx(["A", "B"], [["x", 1], [None, None], ["y", 2]])
        dataset = data.load(path)
        assert len(dataset) == 2

    def test_blank_rows_do_not_break_row_numbering(self, make_xlsx):
        path = make_xlsx(["A"], [["x"], [None], ["y"]])
        dataset = data.load(path)
        assert dataset.row_numbers == [2, 4]

    def test_duplicate_headers_are_reported_not_silently_merged(self, make_xlsx):
        path = make_xlsx(["Name", "Name"], [["a", "b"]])
        dataset = data.load(path)
        assert "name" in dataset.duplicate_keys
        # Both columns stay reachable rather than one overwriting the other.
        assert dataset.rows[0]["name"] == "a"
        assert dataset.rows[0]["name_2"] == "b"

    def test_dates_stay_as_dates(self, make_xlsx):
        path = make_xlsx(["When"], [[datetime.datetime(2026, 6, 1)]])
        dataset = data.load(path)
        assert isinstance(dataset.rows[0]["when"], datetime.datetime)

    def test_named_sheet_is_selected(self, tmp_path):
        from openpyxl import Workbook
        workbook = Workbook()
        workbook.active.title = "First"
        workbook.active.append(["A"])
        workbook.active.append(["from-first"])
        second = workbook.create_sheet("Second")
        second.append(["B"])
        second.append(["from-second"])
        path = str(tmp_path / "multi.xlsx")
        workbook.save(path)

        assert data.load(path).keys == ["a"]
        assert data.load(path, sheet="Second").keys == ["b"]

    def test_missing_sheet_lists_what_is_available(self, make_xlsx):
        path = make_xlsx(["A"], [["x"]], sheet="Data")
        with pytest.raises(DataError) as excinfo:
            data.load(path, sheet="Nope")
        assert "Data" in str(excinfo.value)

    def test_leading_title_row_is_skipped(self, tmp_path):
        from openpyxl import Workbook
        workbook = Workbook()
        sheet = workbook.active
        sheet.append([None, None])
        sheet.append(["Name", "Fee"])
        sheet.append(["Acme", 10])
        path = str(tmp_path / "titled.xlsx")
        workbook.save(path)
        dataset = data.load(path)
        assert dataset.keys == ["name", "fee"]
        assert len(dataset) == 1

    def test_values_are_stripped(self, make_xlsx):
        path = make_xlsx(["A"], [["  padded  "]])
        assert data.load(make_xlsx(["A"], [["  padded  "]])).rows[0]["a"] == "padded"


class TestLoadCsv:
    def test_basic(self, make_csv):
        path = make_csv("Name,Fee\nAcme,100\nBeta,200\n")
        dataset = data.load(path)
        assert dataset.keys == ["name", "fee"]
        assert len(dataset) == 2

    def test_semicolon_delimiter_is_detected(self, make_csv):
        path = make_csv("Name;Fee\nAcme;100\nBeta;200\n")
        dataset = data.load(path)
        assert dataset.keys == ["name", "fee"]
        assert dataset.rows[0]["fee"] == "100"

    def test_utf8_bom_is_handled(self, make_csv):
        path = make_csv("Name,Fee\nAcme,1\n", encoding="utf-8-sig")
        # A mishandled BOM turns the first header into "﻿Name".
        assert data.load(path).keys == ["name", "fee"]

    def test_cp1251_russian_csv(self, make_csv):
        path = make_csv("Имя,Сумма\nКедр,100\n", encoding="cp1251")
        dataset = data.load(path)
        assert dataset.keys == ["имя", "сумма"]
        assert dataset.rows[0]["имя"] == "Кедр"

    def test_single_column_csv(self, make_csv):
        path = make_csv("Name\nAcme\nBeta\n")
        dataset = data.load(path)
        assert dataset.keys == ["name"]
        assert len(dataset) == 2

    def test_quoted_field_containing_delimiter(self, make_csv):
        path = make_csv('Name,Note\n"Acme, Inc",hello\n')
        dataset = data.load(path)
        assert dataset.rows[0]["name"] == "Acme, Inc"

    def test_empty_file_is_rejected(self, make_csv):
        with pytest.raises(DataError):
            data.load(make_csv(""))


class TestLoadErrors:
    def test_missing_file(self):
        with pytest.raises(DataError) as excinfo:
            data.load("/nonexistent/nope.xlsx")
        assert "not found" in str(excinfo.value).lower()

    def test_legacy_xls_gets_actionable_advice(self, tmp_path):
        path = tmp_path / "old.xls"
        path.write_bytes(b"\xd0\xcf\x11\xe0")
        with pytest.raises(DataError) as excinfo:
            data.load(str(path))
        assert "xlsx" in str(excinfo.value)

    def test_unsupported_extension(self, tmp_path):
        path = tmp_path / "data.json"
        path.write_text("{}")
        with pytest.raises(DataError):
            data.load(str(path))

    def test_directory_is_rejected(self, tmp_path):
        with pytest.raises(DataError):
            data.load(str(tmp_path))

    def test_corrupt_xlsx(self, tmp_path):
        path = tmp_path / "bad.xlsx"
        path.write_bytes(b"this is definitely not a zip archive")
        with pytest.raises(DataError):
            data.load(str(path))


class TestGrouping:
    def test_groups_preserve_first_appearance_order(self, make_xlsx):
        path = make_xlsx(
            ["Invoice", "Item"],
            [["B", "x"], ["A", "y"], ["B", "z"], ["A", "w"]],
        )
        dataset = data.load(path)
        groups = data.group_rows(dataset, "invoice")
        assert [value for value, _rows, _n in groups] == ["B", "A"]
        assert len(groups[0][1]) == 2

    def test_group_carries_source_row_numbers(self, make_xlsx):
        path = make_xlsx(["K", "V"], [["a", 1], ["b", 2], ["a", 3]])
        dataset = data.load(path)
        groups = dict((value, numbers) for value, _rows, numbers in
                      data.group_rows(dataset, "k"))
        assert groups["a"] == [2, 4]

    def test_unknown_group_column_raises(self, make_xlsx):
        dataset = data.load(make_xlsx(["A"], [["x"]]))
        with pytest.raises(DataError):
            data.group_rows(dataset, "nope")
