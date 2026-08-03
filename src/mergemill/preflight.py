"""The preflight check engine.

This is the reason mergemill exists. Generating documents is easy; generating 500
*correct* documents is the hard part, and the failure mode is silent. A
placeholder that never matched a column leaves a blank space in a contract. Two
rows that produce the same filename overwrite each other. Nobody notices until
the documents are already signed.

Every rule here is a pure function of (dataset, template, options). Nothing
touches the filesystem except the output-directory check, which is isolated so
the rest stays trivially testable.
"""

import datetime
import difflib
import os

from . import naming
from .data import group_rows
from .jinjaenv import build_environment, build_name_environment
from .template import describe_syntax_error

ERROR = "error"
WARNING = "warning"
INFO = "info"

_SEVERITY_RANK = {INFO: 0, WARNING: 1, ERROR: 2}

#: Names available in every row context that do not come from the spreadsheet.
RESERVED_CONTEXT = frozenset(
    [
        "row_number",
        "row_index",
        "total_rows",
        "rows",
        "group_value",
        "group_count",
        "source_file",
        "sheet_name",
        "generated_at",
        "generated_on",
        "today",
    ]
)

#: How many offending items to list before summarising the rest.
MAX_ITEMS_SHOWN = 8


class Finding(object):
    """A single preflight result."""

    def __init__(self, code, severity, title, detail="", hint="", items=None):
        self.code = code
        self.severity = severity
        self.title = title
        self.detail = detail
        self.hint = hint
        self.items = items or []

    @property
    def is_error(self):
        return self.severity == ERROR

    def to_dict(self):
        return {
            "code": self.code,
            "severity": self.severity,
            "title": self.title,
            "detail": self.detail,
            "hint": self.hint,
            "items": list(self.items),
        }

    def __repr__(self):
        return "Finding({0}, {1}, {2!r})".format(self.code, self.severity, self.title)


class PreflightResult(object):
    """The full set of findings for one run configuration."""

    def __init__(self, findings, resolved_names=None, group_count=None):
        self.findings = sorted(
            findings, key=lambda f: (-_SEVERITY_RANK[f.severity], f.code)
        )
        #: Output filenames as they would be written, when computable.
        self.resolved_names = resolved_names or []
        #: Number of documents that would be produced.
        self.group_count = group_count

    @property
    def errors(self):
        return [f for f in self.findings if f.severity == ERROR]

    @property
    def warnings(self):
        return [f for f in self.findings if f.severity == WARNING]

    @property
    def ok(self):
        return not self.errors

    def exit_code(self, strict=False):
        if self.errors:
            return 2
        if strict and self.warnings:
            return 2
        return 0

    def to_dict(self):
        return {
            "ok": self.ok,
            "documents": self.group_count,
            "findings": [f.to_dict() for f in self.findings],
        }


def _did_you_mean(name, options, limit=3):
    matches = difflib.get_close_matches(name, list(options), n=limit, cutoff=0.6)
    if not matches:
        # Fall back to substring overlap, which catches word-order differences.
        lowered = name.lower().replace("_", "")
        matches = [
            option
            for option in options
            if lowered and lowered in option.lower().replace("_", "").replace(" ", "")
        ][:limit]
    return matches


def _summarise(items):
    if len(items) <= MAX_ITEMS_SHOWN:
        return list(items)
    remaining = len(items) - MAX_ITEMS_SHOWN
    return list(items[:MAX_ITEMS_SHOWN]) + ["... and {0} more".format(remaining)]


def _check_template(template, findings):
    if not template.ok:
        message, hints = describe_syntax_error(template.syntax_error)
        findings.append(
            Finding(
                "E001",
                ERROR,
                "Template has a syntax error",
                detail=message,
                hint=" ".join(hints),
            )
        )
        return False
    if not template.has_placeholders:
        findings.append(
            Finding(
                "W103",
                WARNING,
                "Template contains no placeholders",
                detail=(
                    "No {{ ... }} or {% ... %} tags were found, so every generated "
                    "document will be identical."
                ),
                hint=(
                    "Placeholders must be typed directly into the document. If you "
                    "used Word's own MERGEFIELD inserts, replace them with plain "
                    "text like {{ client_name }}."
                ),
            )
        )
    return True


def _check_columns(dataset, findings):
    if not dataset.rows:
        findings.append(
            Finding(
                "E006",
                ERROR,
                "Data source has no rows",
                detail="{0} has a header but no data below it.".format(dataset.source),
            )
        )
    for key, originals in sorted(dataset.duplicate_keys.items()):
        findings.append(
            Finding(
                "E007",
                ERROR,
                "Two columns have the same name",
                detail=(
                    "These headers all resolve to {0!r}: {1}. mergemill cannot tell "
                    "them apart.".format(key, ", ".join(repr(o) for o in originals))
                ),
                hint="Rename the duplicate columns in your spreadsheet.",
            )
        )


def _check_placeholders(dataset, template, findings, group_by=None):
    available = set(dataset.keys) | set(dataset.originals) | set(RESERVED_CONTEXT)
    if group_by:
        available.add("rows")
    missing = sorted(v for v in template.variables if v not in available)
    if missing:
        items = []
        for name in missing:
            suggestions = _did_you_mean(name, dataset.keys + dataset.originals)
            if suggestions:
                items.append(
                    "{{{{ {0} }}}}  ->  did you mean {1}?".format(
                        name, " or ".join(repr(s) for s in suggestions)
                    )
                )
            else:
                items.append("{{{{ {0} }}}}  ->  no similar column found".format(name))
        findings.append(
            Finding(
                "E002",
                ERROR,
                "Template uses {0} placeholder{1} with no matching column".format(
                    len(missing), "" if len(missing) == 1 else "s"
                ),
                detail=(
                    "Every document would leave these blank. Available columns: "
                    + ", ".join(dataset.keys)
                ),
                hint=(
                    "Column headers are matched loosely: a header 'Client Name' "
                    "matches {{ client_name }}."
                ),
                items=_summarise(items),
            )
        )

    # A column consumed as {{ line.description }} inside a loop is used, even
    # though "description" never appears as a top-level variable. So is the
    # column being grouped on.
    used = set(template.variables) | set(getattr(template, "attributes", set()))
    if group_by:
        used.add(group_by)
    unused = [
        column.original
        for column in dataset.columns
        if column.key not in used and column.original not in used
    ]
    if unused and template.has_placeholders:
        findings.append(
            Finding(
                "W101",
                WARNING,
                "{0} column{1} in the data are never used".format(
                    len(unused), "" if len(unused) == 1 else "s"
                ),
                detail=(
                    "These columns exist in the spreadsheet but no placeholder "
                    "references them. That is fine if intentional - but it is also "
                    "what a typo looks like."
                ),
                items=_summarise(unused),
            )
        )
    return missing


def _check_blanks(dataset, template, findings, group_by=None):
    """Warn about empty cells in columns the template actually prints."""
    printed = set(template.variables) | set(getattr(template, "attributes", set()))
    used_keys = [
        column for column in dataset.columns
        if column.key in printed or column.original in printed
    ]
    offenders = []
    for column in used_keys:
        blank_rows = [
            number
            for row, number in zip(dataset.rows, dataset.row_numbers)
            if row.get(column.key) is None
            or (isinstance(row.get(column.key), str) and not row[column.key].strip())
        ]
        if blank_rows:
            shown = ", ".join(str(n) for n in blank_rows[:6])
            if len(blank_rows) > 6:
                shown += ", ... (+{0})".format(len(blank_rows) - 6)
            offenders.append(
                "{0!r}: {1} blank cell{2} (row{3} {4})".format(
                    column.original,
                    len(blank_rows),
                    "" if len(blank_rows) == 1 else "s",
                    "" if len(blank_rows) == 1 else "s",
                    shown,
                )
            )
    if offenders:
        findings.append(
            Finding(
                "W102",
                WARNING,
                "Blank cells in columns the template prints",
                detail=(
                    "These will render as empty space in the finished documents. "
                    "mergemill never prints the word 'None', but a gap in a contract "
                    "is still a gap."
                ),
                hint="Use {{ field | blank('N/A') }} to substitute a placeholder value.",
                items=_summarise(offenders),
            )
        )


def _check_group_by(dataset, group_by, findings):
    if not group_by:
        return None
    if group_by not in dataset.keys:
        suggestions = _did_you_mean(group_by, dataset.keys)
        findings.append(
            Finding(
                "E008",
                ERROR,
                "--group-by column does not exist",
                detail="No column named {0!r}. Available: {1}".format(
                    group_by, ", ".join(dataset.keys)
                ),
                hint=(
                    "Did you mean {0}?".format(" or ".join(repr(s) for s in suggestions))
                    if suggestions
                    else ""
                ),
            )
        )
        return None
    groups = group_rows(dataset, group_by)
    singles = [value for value, rows, _n in groups if len(rows) == 1]
    if singles and len(singles) == len(groups):
        findings.append(
            Finding(
                "W105",
                WARNING,
                "Every group contains exactly one row",
                detail=(
                    "Grouping by {0!r} produced {1} groups from {1} rows, so it is "
                    "having no effect.".format(group_by, len(groups))
                ),
                hint="Drop --group-by, or group by a column that repeats.",
            )
        )
    return groups


def _builtin_context(dataset):
    """Values every document can use regardless of what is in the spreadsheet."""
    now = datetime.datetime.now()
    return {
        "generated_on": now.date(),
        "generated_at": now,
        "today": now.date(),
        "source_file": os.path.basename(dataset.source),
        "sheet_name": dataset.sheet or "",
    }


def _build_contexts(dataset, groups, group_by, extra=None):
    """Produce (context, source_row_numbers) pairs for every document."""
    contexts = []
    extra = extra or {}
    builtins = _builtin_context(dataset)
    if groups is None:
        total = len(dataset.rows)
        for index, (row, number) in enumerate(zip(dataset.rows, dataset.row_numbers)):
            context = dict(builtins)
            context.update(row)
            context.update(
                {
                    "row_number": number,
                    "row_index": index + 1,
                    "total_rows": total,
                }
            )
            context.update(extra)
            contexts.append((context, [number]))
    else:
        total = len(groups)
        for index, (value, rows, numbers) in enumerate(groups):
            # Shared fields come from the first row so {{ client_name }} still works.
            context = dict(builtins)
            context.update(rows[0])
            context.update(
                {
                    "rows": rows,
                    "group_value": value,
                    "group_count": len(rows),
                    "row_number": numbers[0],
                    "row_index": index + 1,
                    "total_rows": total,
                }
            )
            context.update(extra)
            contexts.append((context, numbers))
    return contexts


def _check_names(contexts, pattern, jinja_env, extension, findings):
    """Resolve every output name and report unresolvable, illegal or clashing ones."""
    names = []
    failures = []
    issues_seen = {}
    for context, source_rows in contexts:
        try:
            name, issues = naming.build_name(pattern, context, jinja_env, extension)
        except Exception as exc:
            failures.append("row {0}: {1}".format(source_rows[0], exc))
            names.append(None)
            continue
        names.append(name)
        for issue in issues:
            issues_seen.setdefault(issue.kind, []).append(
                "row {0}: {1!r} {2} -> {3!r}".format(
                    source_rows[0], issue.original, issue.detail, issue.resolved
                )
            )

    if failures:
        findings.append(
            Finding(
                "E003",
                ERROR,
                "Output filename could not be built for {0} row{1}".format(
                    len(failures), "" if len(failures) == 1 else "s"
                ),
                detail="The --name pattern refers to something those rows do not have.",
                items=_summarise(failures),
            )
        )

    for kind, entries in sorted(issues_seen.items()):
        findings.append(
            Finding(
                "E005" if kind in ("empty", "reserved") else "W106",
                ERROR if kind in ("empty", "reserved") else WARNING,
                "Output filenames needed fixing ({0})".format(kind.replace("_", " ")),
                detail=(
                    "mergemill adjusted these automatically so they are valid on "
                    "Windows and macOS."
                ),
                items=_summarise(entries),
            )
        )

    usable = [n for n in names if n]
    collisions = naming.find_collisions(usable)
    if collisions:
        items = []
        index_by_name = {}
        for position, name in enumerate(names):
            if name:
                index_by_name.setdefault(name.lower(), []).append(position)
        for name in sorted(collisions):
            positions = index_by_name[name]
            rows = [contexts[p][1][0] for p in positions]
            items.append(
                "{0!r} would be written {1} times (source rows {2})".format(
                    name,
                    len(positions),
                    ", ".join(str(r) for r in rows[:6])
                    + (", ..." if len(rows) > 6 else ""),
                )
            )
        findings.append(
            Finding(
                "E004",
                ERROR,
                "{0} output filename{1} would be used more than once".format(
                    len(collisions), "" if len(collisions) == 1 else "s"
                ),
                detail=(
                    "Later documents would silently overwrite earlier ones, so you "
                    "would end up with fewer files than rows."
                ),
                hint=(
                    "Add a unique field to --name, for example "
                    '--name "{{ client_name }}-{{ row_number }}"'
                ),
                items=_summarise(items),
            )
        )
    return names


def _check_output_dir(output_dir, names, findings, overwrite=False):
    if not output_dir or overwrite:
        return
    if not os.path.isdir(output_dir):
        return
    existing = set(os.listdir(output_dir))
    clashes = sorted(set(n for n in names if n and n in existing))
    if clashes:
        findings.append(
            Finding(
                "W104",
                WARNING,
                "{0} file{1} in the output folder will be overwritten".format(
                    len(clashes), "" if len(clashes) == 1 else "s"
                ),
                detail="{0} already contains files with these names.".format(output_dir),
                hint="Use --skip-existing to keep them, or choose an empty folder.",
                items=_summarise(clashes),
            )
        )


def run(dataset, template, name_pattern, output_dir=None, group_by=None,
        extension=".docx", jinja_env=None, overwrite=False, name_env=None):
    """Run every preflight rule and return a :class:`PreflightResult`."""
    findings = []
    env = jinja_env or build_environment()
    names_env = name_env or build_name_environment()

    template_usable = _check_template(template, findings)
    _check_columns(dataset, findings)

    groups = _check_group_by(dataset, group_by, findings)
    if group_by and groups is None:
        # Cannot build contexts without a valid grouping column.
        return PreflightResult(findings)

    if template_usable:
        _check_placeholders(dataset, template, findings, group_by)
        _check_blanks(dataset, template, findings, group_by)

    if not dataset.rows:
        return PreflightResult(findings, [], 0)

    contexts = _build_contexts(dataset, groups, group_by)
    names = _check_names(contexts, name_pattern, names_env, extension, findings)
    _check_output_dir(output_dir, names, findings, overwrite)

    return PreflightResult(findings, names, len(contexts))
