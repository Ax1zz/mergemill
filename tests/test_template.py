"""Template inspection: finding placeholders without rendering."""

import pytest

from mergemill import template
from mergemill.errors import TemplateError


class TestInspect:
    def test_finds_simple_placeholders(self, make_docx):
        info = template.inspect(make_docx(["Hello {{ name }} and {{ other }}"]))
        assert info.variables == {"name", "other"}
        assert info.ok

    def test_finds_placeholders_in_headers(self, make_docx):
        info = template.inspect(make_docx(["body"], header="{{ firm }}"))
        assert "firm" in info.variables

    def test_finds_placeholders_in_tables(self, make_docx):
        info = template.inspect(
            make_docx(["body"], table_rows=[["{{ a }}", "{{ b }}"]]))
        assert {"a", "b"} <= info.variables

    def test_records_statements(self, make_docx):
        info = template.inspect(make_docx(["{% if x %}yes{% endif %}"]))
        assert "if" in info.statements

    def test_loop_attributes_are_captured(self, make_docx):
        info = template.inspect(make_docx(
            ["x"],
            table_rows=[["{%tr for line in rows %}"],
                        ["{{ line.description }}"],
                        ["{%tr endfor %}"]],
        ))
        assert "description" in info.attributes
        assert "rows" in info.variables
        # the loop variable itself is not an undeclared variable
        assert "line" not in info.variables

    def test_no_placeholders(self, make_docx):
        info = template.inspect(make_docx(["Static text only."]))
        assert info.variables == set()
        assert not info.has_placeholders
        assert info.ok

    def test_syntax_error_is_captured_not_raised(self, make_docx):
        info = template.inspect(make_docx(["{% for x in y %} unterminated"]))
        assert not info.ok
        assert info.syntax_error is not None

    def test_placeholder_split_across_runs_is_still_found(self, tmp_path):
        # Word splits a run wherever formatting changes mid-typing, so a single
        # placeholder can be stored as several <w:r> elements.
        from docx import Document
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("{{ cli")
        run = paragraph.add_run("ent_")
        run.bold = True
        paragraph.add_run("name }}")
        path = str(tmp_path / "split.docx")
        document.save(path)
        assert "client_name" in template.inspect(path).variables


class TestValidation:
    def test_missing_file(self):
        with pytest.raises(TemplateError):
            template.inspect("/nonexistent/x.docx")

    def test_legacy_doc_gets_advice(self, tmp_path):
        path = tmp_path / "old.doc"
        path.write_bytes(b"\xd0\xcf\x11\xe0")
        with pytest.raises(TemplateError) as excinfo:
            template.inspect(str(path))
        assert "Save As" in str(excinfo.value)

    def test_wrong_extension(self, tmp_path):
        path = tmp_path / "x.txt"
        path.write_text("hi")
        with pytest.raises(TemplateError):
            template.inspect(str(path))

    def test_not_a_zip(self, tmp_path):
        path = tmp_path / "fake.docx"
        path.write_text("definitely not a zip")
        with pytest.raises(TemplateError) as excinfo:
            template.inspect(str(path))
        assert "zip" in str(excinfo.value).lower()

    def test_directory(self, tmp_path):
        with pytest.raises(TemplateError):
            template.inspect(str(tmp_path))


class TestSyntaxAdvice:
    def test_dangling_endfor_mentions_separate_rows(self, make_docx):
        info = template.inspect(make_docx(["{% endfor %}"]))
        message, hints = template.describe_syntax_error(info.syntax_error)
        assert any("SEPARATE rows" in h for h in hints)

    def test_always_includes_the_run_splitting_tip(self, make_docx):
        info = template.inspect(make_docx(["{% endif %}"]))
        _message, hints = template.describe_syntax_error(info.syntax_error)
        assert any("one go" in h for h in hints)
