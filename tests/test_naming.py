"""Filename templating, sanitisation and collision detection."""

import pytest

from mergemill import naming
from mergemill.errors import NamingError
from mergemill.jinjaenv import build_name_environment


@pytest.fixture
def env():
    return build_name_environment()


class TestSanitise:
    @pytest.mark.parametrize("char", list('<>:"/\\|?*'))
    def test_windows_illegal_characters_are_replaced(self, char):
        safe, issues = naming.sanitise("a{0}b".format(char))
        assert char not in safe
        assert any(i.kind == "illegal_chars" for i in issues)

    def test_control_characters_are_removed(self):
        safe, _ = naming.sanitise("a\x00\x1fb")
        assert safe == "ab"

    @pytest.mark.parametrize("name", ["CON", "con", "PRN", "aux", "NUL", "COM1", "lpt9"])
    def test_windows_reserved_device_names(self, name):
        safe, issues = naming.sanitise(name)
        assert any(i.kind == "reserved" for i in issues)
        assert safe != name

    def test_reserved_name_with_extension_is_still_reserved(self):
        _safe, issues = naming.sanitise("con.docx")
        assert any(i.kind == "reserved" for i in issues)

    def test_trailing_dot_and_space_are_stripped(self):
        # Windows silently drops these, which breaks any later lookup by name.
        safe, issues = naming.sanitise("report. ")
        assert safe == "report"
        assert any(i.kind == "trailing_dot_space" for i in issues)

    def test_empty_name_is_flagged_and_replaced(self):
        safe, issues = naming.sanitise("   ")
        assert safe == "untitled"
        assert any(i.kind == "empty" for i in issues)

    def test_overlong_name_is_truncated(self):
        safe, issues = naming.sanitise("x" * 500)
        assert len(safe) <= naming.MAX_COMPONENT_LENGTH
        assert any(i.kind == "too_long" for i in issues)

    def test_internal_whitespace_is_collapsed(self):
        safe, _ = naming.sanitise("a   \t  b")
        assert safe == "a b"

    def test_unicode_is_preserved(self):
        safe, issues = naming.sanitise("Кедр ООО")
        assert safe == "Кедр ООО"
        assert issues == []

    def test_clean_name_produces_no_issues(self):
        safe, issues = naming.sanitise("Acme Corp 2026")
        assert safe == "Acme Corp 2026"
        assert issues == []


class TestRenderPattern:
    def test_simple_substitution(self, env):
        assert naming.render_pattern("{{ a }}-{{ b }}", {"a": "x", "b": "y"}, env) == "x-y"

    def test_unknown_field_raises_rather_than_blanking(self, env):
        # Lenient rendering here would silently produce "-.docx" for every row.
        with pytest.raises(NamingError):
            naming.render_pattern("{{ nope }}", {"a": 1}, env)

    def test_malformed_pattern_raises(self, env):
        with pytest.raises(NamingError):
            naming.render_pattern("{{ unclosed ", {}, env)

    def test_filters_are_available(self, env):
        import datetime
        out = naming.render_pattern(
            "{{ d | date('%Y%m') }}", {"d": datetime.date(2026, 6, 1)}, env)
        assert out == "202606"

    def test_ampersand_is_not_escaped_in_filenames(self, env):
        # The document environment escapes XML; the filename one must not.
        out = naming.render_pattern("{{ firm }}", {"firm": "Smith & Jones"}, env)
        assert out == "Smith & Jones"


class TestBuildName:
    def test_extension_is_added(self, env):
        name, _ = naming.build_name("{{ a }}", {"a": "doc"}, env, ".docx")
        assert name == "doc.docx"

    def test_extension_is_not_doubled(self, env):
        name, _ = naming.build_name("{{ a }}", {"a": "doc.docx"}, env, ".docx")
        assert name == "doc.docx"

    def test_wrong_extension_is_corrected(self, env):
        name, _ = naming.build_name("{{ a }}", {"a": "doc.pdf"}, env, ".docx")
        assert name == "doc.docx"

    def test_dot_in_name_is_kept_when_not_an_extension(self, env):
        name, _ = naming.build_name("{{ a }}", {"a": "v1.2 report"}, env, ".docx")
        assert name == "v1.2 report.docx"

    def test_sanitisation_is_applied(self, env):
        name, issues = naming.build_name("{{ a }}", {"a": "a/b"}, env, ".docx")
        assert "/" not in name
        assert issues


class TestCollisions:
    def test_detects_duplicates(self):
        found = naming.find_collisions(["a.docx", "b.docx", "a.docx"])
        assert "a.docx" in found
        assert found["a.docx"] == [0, 2]

    def test_case_insensitive_because_windows_is(self):
        # On Windows and macOS these are the same file, so one overwrites the other.
        found = naming.find_collisions(["A.docx", "a.docx"])
        assert len(found) == 1

    def test_no_false_positives(self):
        assert naming.find_collisions(["a.docx", "b.docx"]) == {}

    def test_empty_input(self):
        assert naming.find_collisions([]) == {}


class TestSuggestPattern:
    def _dataset(self, make_xlsx, headers, rows):
        from mergemill import data
        return data.load(make_xlsx(headers, rows))

    def test_prefers_a_unique_id_like_column(self, make_xlsx):
        dataset = self._dataset(
            make_xlsx, ["Name", "Ref Code"], [["Acme", "R1"], ["Acme", "R2"]])
        assert "ref_code" in naming.suggest_unique_pattern(dataset)

    def test_falls_back_to_row_number_when_nothing_is_unique(self, make_xlsx):
        dataset = self._dataset(make_xlsx, ["Name"], [["Acme"], ["Acme"]])
        assert "row_number" in naming.suggest_unique_pattern(dataset)

    def test_ignores_columns_with_blanks(self, make_xlsx):
        dataset = self._dataset(
            make_xlsx, ["Code", "Name"], [[None, "Acme"], ["C2", "Beta"]])
        # Code is unique among non-blanks but has a hole, so it is unsafe.
        assert "code" not in naming.suggest_unique_pattern(dataset)
