"""The preflight rules - the feature the product is built around."""

import pytest

from mergemill import data, preflight, template


def codes(result):
    return sorted(f.code for f in result.findings)


def find(result, code):
    for finding in result.findings:
        if finding.code == code:
            return finding
    return None


def check(template_path, data_path, pattern="{{ row_number }}", **kwargs):
    dataset = data.load(data_path)
    info = template.inspect(template_path)
    return preflight.run(dataset, info, pattern, **kwargs)


class TestCleanRun:
    def test_matching_template_and_data_produces_no_findings(self, make_docx, make_xlsx):
        tpl = make_docx(["Dear {{ name }}, your fee is {{ fee }}."])
        xlsx = make_xlsx(["Name", "Fee"], [["Acme", 10], ["Beta", 20]])
        result = check(tpl, xlsx, "{{ name }}")
        assert result.findings == []
        assert result.ok
        assert result.exit_code() == 0
        assert result.group_count == 2

    def test_original_header_spelling_also_resolves(self, make_docx, make_xlsx):
        tpl = make_docx(["Hello {{ Client Name }}"])
        xlsx = make_xlsx(["Client Name"], [["Acme"]])
        # Not valid Jinja as an identifier, but the normalised form must work.
        tpl2 = make_docx(["Hello {{ client_name }}"], name="t2.docx")
        assert check(tpl2, xlsx, "{{ client_name }}").ok


class TestE002MissingPlaceholder:
    def test_detected(self, make_docx, make_xlsx):
        tpl = make_docx(["Hello {{ custmer_name }}"])
        xlsx = make_xlsx(["Customer Name"], [["Acme"]])
        result = check(tpl, xlsx, "{{ customer_name }}")
        assert "E002" in codes(result)
        assert not result.ok

    def test_suggests_the_intended_column(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ custmer_name }}"])
        xlsx = make_xlsx(["Customer Name"], [["Acme"]])
        finding = find(check(tpl, xlsx, "{{ customer_name }}"), "E002")
        assert any("customer_name" in item for item in finding.items)

    def test_builtin_context_names_are_not_flagged(self, make_docx, make_xlsx):
        tpl = make_docx(["Row {{ row_number }} of {{ total_rows }} on {{ today }}"])
        xlsx = make_xlsx(["A"], [["x"]])
        assert "E002" not in codes(check(tpl, xlsx))

    def test_placeholder_in_header_is_checked_too(self, make_docx, make_xlsx):
        tpl = make_docx(["body"], header="{{ missing_thing }}")
        xlsx = make_xlsx(["A"], [["x"]])
        assert "E002" in codes(check(tpl, xlsx))


class TestE004Collisions:
    def test_duplicate_names_are_an_error(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"], ["Acme"]])
        result = check(tpl, xlsx, "{{ name }}")
        assert "E004" in codes(result)
        assert not result.ok

    def test_names_the_offending_rows(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"], ["Other"], ["Acme"]])
        finding = find(check(tpl, xlsx, "{{ name }}"), "E004")
        assert "2" in finding.items[0] and "4" in finding.items[0]

    def test_unique_names_pass(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"], ["Beta"]])
        assert "E004" not in codes(check(tpl, xlsx, "{{ name }}"))

    def test_case_only_difference_still_collides(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"], ["ACME"]])
        assert "E004" in codes(check(tpl, xlsx, "{{ name }}"))


class TestE003NameErrors:
    def test_unknown_field_in_pattern(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        result = check(tpl, xlsx, "{{ no_such_column }}")
        assert "E003" in codes(result)


class TestE005IllegalNames:
    def test_reserved_device_name(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["CON"]])
        assert "E005" in codes(check(tpl, xlsx, "{{ name }}"))

    def test_illegal_characters_are_a_warning_not_an_error(self, make_docx, make_xlsx):
        # They can be fixed automatically, so they should not block a run.
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["a/b"]])
        result = check(tpl, xlsx, "{{ name }}")
        assert "W106" in codes(result)
        assert result.ok


class TestE006AndE007:
    def test_no_rows(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [])
        result = check(tpl, xlsx, "{{ name }}")
        assert "E006" in codes(result)
        assert not result.ok

    def test_duplicate_headers(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name", "Name"], [["a", "b"]])
        assert "E007" in codes(check(tpl, xlsx, "{{ name }}"))


class TestWarnings:
    def test_w101_unused_column(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name", "Unused Extra"], [["Acme", "x"]])
        finding = find(check(tpl, xlsx, "{{ name }}"), "W101")
        assert finding is not None
        assert "Unused Extra" in finding.items

    def test_w102_blank_cells_in_a_printed_column(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }} {{ grade }}"])
        xlsx = make_xlsx(["Name", "Grade"], [["Acme", "A"], ["Beta", None]])
        finding = find(check(tpl, xlsx, "{{ name }}"), "W102")
        assert finding is not None
        assert "Grade" in finding.items[0]

    def test_blank_cells_in_unused_columns_are_ignored(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name", "Ignored"], [["Acme", None]])
        assert find(check(tpl, xlsx, "{{ name }}"), "W102") is None

    def test_w103_template_with_no_placeholders(self, make_docx, make_xlsx):
        tpl = make_docx(["Just some static text."])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        assert "W103" in codes(check(tpl, xlsx))

    def test_w104_existing_files_would_be_overwritten(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        outdir = tmp_path / "out"
        outdir.mkdir()
        (outdir / "Acme.docx").write_text("existing")
        result = check(tpl, xlsx, "{{ name }}", output_dir=str(outdir))
        assert "W104" in codes(result)

    def test_overwrite_suppresses_w104(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        outdir = tmp_path / "out"
        outdir.mkdir()
        (outdir / "Acme.docx").write_text("existing")
        result = check(tpl, xlsx, "{{ name }}",
                       output_dir=str(outdir), overwrite=True)
        assert "W104" not in codes(result)


class TestGroupBy:
    def test_e008_unknown_group_column(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        result = check(tpl, xlsx, "{{ name }}", group_by="nope")
        assert "E008" in codes(result)
        assert not result.ok

    def test_document_count_is_group_count(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ invoice }}"])
        xlsx = make_xlsx(["Invoice", "Item"],
                         [["A", "x"], ["A", "y"], ["B", "z"]])
        result = check(tpl, xlsx, "{{ invoice }}", group_by="invoice")
        assert result.group_count == 2

    def test_w105_when_grouping_has_no_effect(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ invoice }}"])
        xlsx = make_xlsx(["Invoice"], [["A"], ["B"]])
        result = check(tpl, xlsx, "{{ invoice }}", group_by="invoice")
        assert "W105" in codes(result)

    def test_group_column_is_not_reported_unused(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ group_value }}"])
        xlsx = make_xlsx(["Invoice", "Item"], [["A", "x"], ["A", "y"]])
        finding = find(check(tpl, xlsx, "{{ group_value }}", group_by="invoice"), "W101")
        assert finding is None or "Invoice" not in finding.items

    def test_columns_used_inside_a_loop_are_not_reported_unused(
            self, make_docx, make_xlsx):
        tpl = make_docx(
            ["Invoice {{ group_value }}"],
            table_rows=[["{%tr for line in rows %}"],
                        ["{{ line.item }}"],
                        ["{%tr endfor %}"]],
        )
        xlsx = make_xlsx(["Invoice", "Item"], [["A", "x"], ["A", "y"]])
        finding = find(check(tpl, xlsx, "{{ group_value }}", group_by="invoice"), "W101")
        assert finding is None, "columns read via {{ line.item }} must count as used"


class TestTemplateSyntax:
    def test_e001_on_broken_template(self, make_docx, make_xlsx):
        tpl = make_docx(["{% for x in items %} no end tag"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        result = check(tpl, xlsx, "{{ name }}")
        assert "E001" in codes(result)
        assert not result.ok

    def test_syntax_error_short_circuits_placeholder_checks(self, make_docx, make_xlsx):
        tpl = make_docx(["{% for x in items %}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        result = check(tpl, xlsx, "{{ name }}")
        assert "E002" not in codes(result)


class TestExitCodes:
    def test_clean_is_zero(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        assert check(tpl, xlsx, "{{ name }}").exit_code() == 0

    def test_warnings_alone_are_zero_by_default(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name", "Extra"], [["Acme", "x"]])
        result = check(tpl, xlsx, "{{ name }}")
        assert result.warnings and result.exit_code() == 0

    def test_strict_turns_warnings_into_failure(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name", "Extra"], [["Acme", "x"]])
        assert check(tpl, xlsx, "{{ name }}").exit_code(strict=True) == 2

    def test_errors_are_two(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ nope }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        assert check(tpl, xlsx, "{{ name }}").exit_code() == 2


class TestSerialisation:
    def test_to_dict_round_trips(self, make_docx, make_xlsx):
        import json
        tpl = make_docx(["{{ nope }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        payload = check(tpl, xlsx, "{{ name }}").to_dict()
        assert json.loads(json.dumps(payload))["ok"] is False


class TestW107ShadowedColumns:
    def test_column_named_like_a_builtin_is_flagged(self, make_docx, make_xlsx):
        # A column called "today" would be silently overwritten by the built-in.
        tpl = make_docx(["{{ name }} {{ today }}"])
        xlsx = make_xlsx(["Name", "Today"], [["Acme", "ignored"]])
        finding = find(check(tpl, xlsx, "{{ name }}"), "W107")
        assert finding is not None
        assert "Today" in finding.items[0]

    def test_group_only_names_are_free_when_not_grouping(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name", "Rows"], [["Acme", 3]])
        assert find(check(tpl, xlsx, "{{ name }}"), "W107") is None

    def test_group_only_names_are_shadowed_when_grouping(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name", "Rows"], [["Acme", 3], ["Acme", 4]])
        finding = find(check(tpl, xlsx, "{{ name }}", group_by="name"), "W107")
        assert finding is not None

    def test_ordinary_columns_are_not_flagged(self, make_docx, make_xlsx):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name", "Fee"], [["Acme", 1]])
        assert find(check(tpl, xlsx, "{{ name }}"), "W107") is None


class TestOutputExtensionAwareness:
    def test_pdf_run_checks_for_existing_pdfs_not_docx(
            self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        outdir = tmp_path / "out"
        outdir.mkdir()
        (outdir / "Acme.docx").write_text("unrelated")
        # Producing PDFs must not warn about an existing .docx.
        result = check(tpl, xlsx, "{{ name }}", output_dir=str(outdir),
                       extension=".pdf")
        assert "W104" not in codes(result)
        (outdir / "Acme.pdf").write_text("existing")
        result = check(tpl, xlsx, "{{ name }}", output_dir=str(outdir),
                       extension=".pdf")
        assert "W104" in codes(result)
