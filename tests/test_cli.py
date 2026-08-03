"""CLI behaviour, especially exit codes and the refusal to generate broken output."""

import json
import os

import pytest

from mergemill.cli import main


def run_cli(args, capsys):
    code = main(args + ["--no-color"])
    captured = capsys.readouterr()
    return code, captured.out + captured.err


class TestInspectCommand:
    def test_lists_placeholders(self, make_docx, capsys):
        tpl = make_docx(["Hi {{ name }}"])
        code, out = run_cli(["inspect", tpl], capsys)
        assert code == 0 and "name" in out

    def test_json_output_is_parseable(self, make_docx, capsys):
        tpl = make_docx(["Hi {{ name }}"])
        main(["inspect", tpl, "--json"])
        payload = json.loads(capsys.readouterr().out)
        assert payload["variables"] == ["name"]

    def test_broken_template_exits_two(self, make_docx, capsys):
        tpl = make_docx(["{% for x in y %}"])
        code, _out = run_cli(["inspect", tpl], capsys)
        assert code == 2


class TestCheckCommand:
    def test_clean_exits_zero(self, make_docx, make_xlsx, capsys):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        code, out = run_cli(["check", tpl, xlsx, "--name", "{{ name }}"], capsys)
        assert code == 0 and "clean" in out.lower()

    def test_typo_exits_two_and_suggests(self, make_docx, make_xlsx, capsys):
        tpl = make_docx(["Hi {{ nmae }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        code, out = run_cli(["check", tpl, xlsx, "--name", "{{ name }}"], capsys)
        assert code == 2
        assert "E002" in out and "name" in out

    def test_strict_promotes_warnings(self, make_docx, make_xlsx, capsys):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name", "Unused"], [["Acme", "x"]])
        assert run_cli(["check", tpl, xlsx, "--name", "{{ name }}"], capsys)[0] == 0
        code, _out = run_cli(
            ["check", tpl, xlsx, "--name", "{{ name }}", "--strict"], capsys)
        assert code == 2

    def test_check_never_writes_files(self, make_docx, make_xlsx, capsys, tmp_path):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        outdir = tmp_path / "never"
        run_cli(["check", tpl, xlsx, "--name", "{{ name }}", "-o", str(outdir)], capsys)
        assert not outdir.exists()

    def test_json_mode(self, make_docx, make_xlsx, capsys):
        tpl = make_docx(["Hi {{ nmae }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        main(["check", tpl, xlsx, "--name", "{{ name }}", "--json"])
        payload = json.loads(capsys.readouterr().out)
        assert payload["ok"] is False
        assert any(f["code"] == "E002" for f in payload["findings"])


class TestRunCommand:
    def test_generates(self, make_docx, make_xlsx, capsys, tmp_path):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"], ["Beta"]])
        out = tmp_path / "out"
        code, _text = run_cli(
            ["run", tpl, xlsx, "-o", str(out), "--name", "{{ name }}"], capsys)
        assert code == 0
        assert (out / "Acme.docx").exists() and (out / "Beta.docx").exists()

    def test_refuses_to_generate_when_preflight_fails(
            self, make_docx, make_xlsx, capsys, tmp_path):
        # The entire point of the tool: do not produce 500 broken documents.
        tpl = make_docx(["Hi {{ nmae }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        out = tmp_path / "out"
        code, text = run_cli(
            ["run", tpl, xlsx, "-o", str(out), "--name", "{{ name }}"], capsys)
        assert code == 2
        assert not out.exists()
        assert "--force" in text

    def test_force_overrides_the_refusal(self, make_docx, make_xlsx, capsys, tmp_path):
        tpl = make_docx(["Hi {{ nmae }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        out = tmp_path / "out"
        code, _text = run_cli(
            ["run", tpl, xlsx, "-o", str(out), "--name", "{{ name }}", "--force"],
            capsys)
        assert code == 0 and (out / "Acme.docx").exists()

    def test_dry_run_writes_nothing(self, make_docx, make_xlsx, capsys, tmp_path):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        out = tmp_path / "out"
        code, text = run_cli(
            ["run", tpl, xlsx, "-o", str(out), "--name", "{{ name }}", "--dry-run"],
            capsys)
        assert code == 0
        assert "Acme.docx" in text
        assert not (out / "Acme.docx").exists()

    def test_manifest_is_written_by_default(self, make_docx, make_xlsx, capsys, tmp_path):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        out = tmp_path / "out"
        run_cli(["run", tpl, xlsx, "-o", str(out), "--name", "{{ name }}"], capsys)
        assert (out / "mergemill-manifest.json").exists()

    def test_auto_chosen_name_pattern_is_announced(
            self, make_docx, make_xlsx, capsys, tmp_path):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        code, text = run_cli(
            ["run", tpl, xlsx, "-o", str(tmp_path / "o")], capsys)
        assert code == 0 and "auto-chosen" in text

    def test_filter_limits_rows(self, make_docx, make_xlsx, capsys, tmp_path):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name", "Country"], [["A", "DE"], ["B", "FR"]])
        out = tmp_path / "out"
        run_cli(["run", tpl, xlsx, "-o", str(out), "--name", "{{ name }}",
                 "--filter", "country == 'DE'"], capsys)
        assert (out / "A.docx").exists() and not (out / "B.docx").exists()

    def test_everything_filtered_out_is_reported(
            self, make_docx, make_xlsx, capsys, tmp_path):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name", "Country"], [["A", "DE"]])
        code, text = run_cli(
            ["run", tpl, xlsx, "-o", str(tmp_path / "o"), "--name", "{{ name }}",
             "--filter", "country == 'ZZ'"], capsys)
        assert code == 1 and "filtered out" in text


class TestInitCommand:
    def test_creates_runnable_example(self, capsys, tmp_path):
        target = tmp_path / "example"
        code, _text = run_cli(["init", str(target)], capsys)
        assert code == 0
        for name in ("letter.docx", "clients.xlsx", "invoice.docx", "line-items.xlsx"):
            assert (target / name).exists()

    def test_the_generated_example_actually_passes_preflight(self, capsys, tmp_path):
        target = tmp_path / "example"
        run_cli(["init", str(target)], capsys)
        code, _text = run_cli(
            ["check", str(target / "letter.docx"), str(target / "clients.xlsx"),
             "--name", "{{ client_name }}"], capsys)
        assert code == 0, "mergemill init must produce an example that works"

    def test_the_grouped_example_also_works(self, capsys, tmp_path):
        target = tmp_path / "example"
        run_cli(["init", str(target)], capsys)
        out = tmp_path / "out"
        code, _text = run_cli(
            ["run", str(target / "invoice.docx"), str(target / "line-items.xlsx"),
             "-o", str(out), "--group-by", "invoice_no",
             "--name", "{{ group_value }}"], capsys)
        assert code == 0
        assert (out / "INV-1001.docx").exists()


class TestErrorHandling:
    def test_missing_data_file_is_a_clean_message_not_a_traceback(
            self, make_docx, capsys):
        tpl = make_docx(["Hi {{ name }}"])
        code, text = run_cli(["check", tpl, "/nope/missing.xlsx"], capsys)
        assert code == 2
        assert "Traceback" not in text
        assert "not found" in text.lower()

    def test_bare_invocation_prints_help(self, capsys):
        assert main([]) == 0
        assert "usage" in capsys.readouterr().out.lower()

    def test_no_color_produces_no_escape_codes(self, make_docx, make_xlsx, capsys):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        _code, text = run_cli(["check", tpl, xlsx, "--name", "{{ name }}"], capsys)
        assert "\033[" not in text
