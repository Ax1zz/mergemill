"""End-to-end rendering: real .docx in, real .docx out, contents verified."""

import datetime
import json
import os

import pytest
from docx import Document

from mergemill import data, render, template
from mergemill.errors import RenderError


def read_text(path):
    """All visible text in a .docx: paragraphs, tables, headers."""
    document = Document(path)
    parts = [p.text for p in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            parts.extend(cell.text for cell in row.cells)
    for section in document.sections:
        parts.extend(p.text for p in section.header.paragraphs)
    return "\n".join(parts)


def run(tpl, xlsx, pattern, outdir, **kwargs):
    dataset = data.load(xlsx)
    info = template.inspect(tpl)
    plan = render.build_plan(dataset, info.path, pattern, str(outdir), **kwargs)
    return plan, render.execute(plan)


class TestBasicRendering:
    def test_one_file_per_row(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["Dear {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"], ["Beta"]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        assert len(result.written) == 2
        assert result.ok
        assert os.path.exists(str(tmp_path / "out" / "Acme.docx"))

    def test_values_are_substituted(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["Dear {{ name }}, fee {{ fee }}."])
        xlsx = make_xlsx(["Name", "Fee"], [["Acme", 250]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        text = read_text(result.written[0])
        assert "Dear Acme" in text and "250" in text
        assert "{{" not in text

    def test_header_placeholders_are_rendered(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["body"], header="{{ firm }}")
        xlsx = make_xlsx(["Firm"], [["Acme LLP"]])
        _plan, result = run(tpl, xlsx, "{{ firm }}", tmp_path / "out")
        assert "Acme LLP" in read_text(result.written[0])


class TestValueFormatting:
    def test_blank_cell_never_renders_as_none(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["Middle name: [{{ middle }}]"])
        xlsx = make_xlsx(["Name", "Middle"], [["Acme", None]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        text = read_text(result.written[0])
        assert "None" not in text
        assert "[]" in text

    def test_date_has_no_midnight_time_component(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["Starts {{ when }}"])
        xlsx = make_xlsx(["Name", "When"], [["Acme", datetime.datetime(2026, 6, 1)]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        text = read_text(result.written[0])
        assert "2026-06-01" in text
        assert "00:00" not in text

    def test_whole_float_loses_its_trailing_zero(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["Qty {{ qty }}"])
        xlsx = make_xlsx(["Name", "Qty"], [["Acme", 3.0]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        assert "Qty 3" in read_text(result.written[0])
        assert "3.0" not in read_text(result.written[0])

    def test_ampersand_does_not_corrupt_the_document(self, make_docx, make_xlsx, tmp_path):
        # A bare & in the data produces invalid OOXML unless it is escaped.
        # This is the single most common real-world failure of docx templating.
        tpl = make_docx(["Acting for {{ firm }}"])
        xlsx = make_xlsx(["Firm"], [["Fenwick & Hale"]])
        _plan, result = run(tpl, xlsx, "{{ firm }}", tmp_path / "out")
        assert result.ok, result.failed
        assert "Fenwick & Hale" in read_text(result.written[0])

    @pytest.mark.parametrize("value", ["A < B", "x > y", "Tom & Jerry", '"quoted"'])
    def test_xml_special_characters_survive(self, make_docx, make_xlsx, tmp_path, value):
        tpl = make_docx(["Value: {{ v }}"])
        xlsx = make_xlsx(["V"], [[value]])
        _plan, result = run(tpl, xlsx, "row", tmp_path / "out")
        assert result.ok, result.failed
        assert value in read_text(result.written[0])

    def test_unicode_content_and_filename(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["Клиент: {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Кедр ООО"]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        assert "Кедр ООО" in read_text(result.written[0])
        assert os.path.basename(result.written[0]) == "Кедр ООО.docx"

    def test_conditional_sections(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{% if vip %}PRIORITY{% endif %}Body"])
        xlsx = make_xlsx(["Name", "Vip"], [["A", True], ["B", False]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        by_name = {os.path.basename(p): read_text(p) for p in result.written}
        assert "PRIORITY" in by_name["A.docx"]
        assert "PRIORITY" not in by_name["B.docx"]

    def test_num_filter(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["Total {{ amount | num(2) }}"])
        xlsx = make_xlsx(["Name", "Amount"], [["A", 1234.5]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        assert "1234.50" in read_text(result.written[0])

    def test_blank_filter_substitutes_a_fallback(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["Grade: {{ grade | blank('N/A') }}"])
        xlsx = make_xlsx(["Name", "Grade"], [["A", None]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        assert "N/A" in read_text(result.written[0])


class TestGrouping:
    def test_one_document_per_group_with_all_rows(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(
            ["Invoice {{ group_value }} has {{ group_count }} lines"],
            table_rows=[["{%tr for line in rows %}"],
                        ["{{ line.item }}"],
                        ["{%tr endfor %}"]],
        )
        xlsx = make_xlsx(
            ["Invoice", "Item"],
            [["A", "first"], ["A", "second"], ["B", "third"]],
        )
        _plan, result = run(tpl, xlsx, "{{ group_value }}", tmp_path / "out",
                            group_by="invoice")
        assert len(result.written) == 2
        text_a = read_text(str(tmp_path / "out" / "A.docx"))
        assert "first" in text_a and "second" in text_a
        assert "third" not in text_a
        assert "2 lines" in text_a

    def test_group_totals_compute(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["Total: {{ rows | sum(attribute='amount') }}"])
        xlsx = make_xlsx(["Inv", "Amount"], [["A", 10], ["A", 15], ["B", 3]])
        _plan, result = run(tpl, xlsx, "{{ group_value }}", tmp_path / "out",
                            group_by="inv")
        assert "Total: 25" in read_text(str(tmp_path / "out" / "A.docx"))


class TestPlanOptions:
    def test_limit(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["A"], ["B"], ["C"]])
        plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out", limit=2)
        assert len(plan) == 2 and len(result.written) == 2

    def test_filter(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name", "Country"], [["A", "DE"], ["B", "FR"], ["C", "DE"]])
        plan, _result = run(tpl, xlsx, "{{ name }}", tmp_path / "out",
                            row_filter="country == 'DE'")
        assert [i.filename for i in plan.items] == ["A.docx", "C.docx"]

    def test_invalid_filter_is_reported_clearly(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["A"]])
        with pytest.raises(RenderError) as excinfo:
            run(tpl, xlsx, "{{ name }}", tmp_path / "out", row_filter="name ===")
        assert "--filter" in str(excinfo.value)

    def test_skip_existing_leaves_files_alone(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["A"], ["B"]])
        outdir = tmp_path / "out"
        outdir.mkdir()
        (outdir / "A.docx").write_text("original")
        _plan, result = run(tpl, xlsx, "{{ name }}", outdir, skip_existing=True)
        assert len(result.skipped) == 1 and len(result.written) == 1
        assert (outdir / "A.docx").read_text() == "original"

    def test_output_directory_is_created(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["A"]])
        target = tmp_path / "deep" / "nested"
        _plan, result = run(tpl, xlsx, "{{ name }}", target)
        assert os.path.isdir(str(target)) and len(result.written) == 1


class TestManifest:
    def test_records_every_document_and_its_source_rows(
            self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["A"], ["B"]])
        plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        path = str(tmp_path / "m.json")
        render.write_manifest(plan, result, path)
        with open(path, encoding="utf-8") as handle:
            manifest = json.load(handle)
        assert manifest["summary"]["written"] == 2
        assert len(manifest["documents"]) == 2
        assert manifest["documents"][0]["source_rows"] == [2]
        assert manifest["documents"][0]["status"] == "written"

    def test_manifest_is_valid_json_with_unicode(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ name }}"])
        xlsx = make_xlsx(["Name"], [["Кедр"]])
        plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        path = str(tmp_path / "m.json")
        render.write_manifest(plan, result, path)
        with open(path, encoding="utf-8") as handle:
            assert "Кедр" in json.load(handle)["documents"][0]["outputs"][0]


class TestFailureIsolation:
    def test_one_bad_row_does_not_abort_the_batch(self, make_docx, make_xlsx, tmp_path):
        # Dividing by a text value raises for that row only.
        tpl = make_docx(["Ratio {{ 100 / qty }}"])
        xlsx = make_xlsx(["Name", "Qty"], [["A", 5], ["B", "oops"], ["C", 10]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        assert len(result.written) == 2
        assert len(result.failed) == 1
        assert not result.ok

    def test_failed_rows_are_identified(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["{{ 1 / qty }}"])
        xlsx = make_xlsx(["Name", "Qty"], [["A", 1], ["B", 0]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out")
        item, _reason = result.failed[0]
        assert item.source_rows == [3]


class TestPdf:
    def test_pdf_output(self, make_docx, make_xlsx, tmp_path):
        pytest.importorskip("dxpdf")
        tpl = make_docx(["Hello {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out", fmt="pdf")
        assert len(result.pdf_written) == 1
        pdf = result.pdf_written[0]
        assert pdf.endswith(".pdf")
        with open(pdf, "rb") as handle:
            assert handle.read(5) == b"%PDF-"
        # docx was intermediate only and must not be left behind
        assert not os.path.exists(str(tmp_path / "out" / "Acme.docx"))

    def test_both_formats_keeps_docx_and_pdf(self, make_docx, make_xlsx, tmp_path):
        pytest.importorskip("dxpdf")
        tpl = make_docx(["Hello {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        _plan, result = run(tpl, xlsx, "{{ name }}", tmp_path / "out", fmt="both")
        assert len(result.written) == 1 and len(result.pdf_written) == 1


class TestNoPartialFiles:
    def test_a_failed_render_leaves_nothing_behind(self, make_docx, make_xlsx, tmp_path):
        # A half-written .docx in the output folder looks finished, and someone
        # will eventually email it to a client. There must be no trace.
        tpl = make_docx(["{{ 1 / qty }}"])
        xlsx = make_xlsx(["Name", "Qty"], [["Good", 1], ["Bad", 0]])
        out = tmp_path / "out"
        _plan, result = run(tpl, xlsx, "{{ name }}", out)
        assert len(result.failed) == 1
        assert (out / "Good.docx").exists()
        assert not (out / "Bad.docx").exists()
        assert sorted(p.name for p in out.iterdir()) == ["Good.docx"]

    def test_no_scratch_or_temp_files_survive(self, make_docx, make_xlsx, tmp_path):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["A"], ["B"]])
        out = tmp_path / "out"
        run(tpl, xlsx, "{{ name }}", out)
        assert all(not p.name.endswith(".tmp") for p in out.iterdir())
        assert sorted(p.name for p in out.iterdir()) == ["A.docx", "B.docx"]

    def test_pdf_failure_leaves_no_orphan_docx(self, make_docx, make_xlsx, tmp_path,
                                               monkeypatch):
        pytest.importorskip("dxpdf")
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["A"]])
        out = tmp_path / "out"

        def boom(_src, _dst):
            raise RenderError("simulated conversion failure")

        monkeypatch.setattr(render, "_convert_to_pdf", boom)
        _plan, result = run(tpl, xlsx, "{{ name }}", out, fmt="both")
        assert len(result.failed) == 1
        # The .docx rendered fine but the PDF did not, so neither is published.
        assert list(out.iterdir()) == []
