"""Output filename generation: template the name, make it legal, catch collisions.

Filename bugs are the quiet killer in batch document generation. Two rows that
produce the same name silently overwrite each other, and you end up with 480
files where you expected 500 - usually noticed weeks later. A name that is legal
on Linux may be rejected on Windows. Both are handled here and surfaced by
preflight before anything is written.
"""

import os
import re

from jinja2.exceptions import TemplateError as JinjaTemplateError
from jinja2.exceptions import UndefinedError

from .errors import NamingError

#: Characters Windows forbids in a filename component.
ILLEGAL_CHARS = '<>:"/\\|?*'
#: Device names reserved by Windows, with or without an extension.
RESERVED_NAMES = frozenset(
    ["con", "prn", "aux", "nul"]
    + ["com{0}".format(i) for i in range(1, 10)]
    + ["lpt{0}".format(i) for i in range(1, 10)]
)
#: Conservative limit; most filesystems allow 255 bytes per component.
MAX_COMPONENT_LENGTH = 200

_ILLEGAL_RE = re.compile("[" + re.escape(ILLEGAL_CHARS) + "]")
_CONTROL_RE = re.compile(r"[\x00-\x1f\x7f]")
_WHITESPACE_RE = re.compile(r"\s+")


class NameIssue(object):
    """A problem found while building an output filename."""

    def __init__(self, kind, detail, original=None, resolved=None):
        self.kind = kind
        self.detail = detail
        self.original = original
        self.resolved = resolved

    def __repr__(self):
        return "NameIssue({0!r}, {1!r})".format(self.kind, self.detail)


def sanitise(name, replacement="-"):
    """Make a single filename component safe on Windows, macOS and Linux.

    Returns ``(safe_name, [NameIssue, ...])``. Always returns a usable name; the
    issues explain what had to change so the caller can warn the user.
    """
    issues = []
    original = name
    text = "" if name is None else str(name)

    text = _CONTROL_RE.sub("", text)
    if _ILLEGAL_RE.search(text):
        text = _ILLEGAL_RE.sub(replacement, text)
        issues.append(
            NameIssue(
                "illegal_chars",
                "contains characters Windows forbids ({0})".format(ILLEGAL_CHARS),
                original,
            )
        )

    text = _WHITESPACE_RE.sub(" ", text).strip()

    # Windows silently strips trailing dots and spaces, which breaks round-trips.
    stripped = text.rstrip(". ")
    if stripped != text:
        issues.append(
            NameIssue("trailing_dot_space", "ends with a dot or space", original)
        )
        text = stripped

    if not text:
        issues.append(NameIssue("empty", "resolves to an empty filename", original))
        text = "untitled"

    stem = text.split(".")[0].strip().lower()
    if stem in RESERVED_NAMES:
        issues.append(
            NameIssue(
                "reserved",
                "{0!r} is a reserved device name on Windows".format(stem),
                original,
            )
        )
        text = "_" + text

    if len(text) > MAX_COMPONENT_LENGTH:
        issues.append(
            NameIssue(
                "too_long",
                "is {0} characters long; truncated to {1}".format(
                    len(text), MAX_COMPONENT_LENGTH
                ),
                original,
            )
        )
        text = text[:MAX_COMPONENT_LENGTH].rstrip(". ")

    for issue in issues:
        issue.resolved = text
    return text, issues


def render_pattern(pattern, context, jinja_env):
    """Render a filename pattern against one row's context.

    Raises :class:`~mergemill.errors.NamingError` when the pattern is malformed or
    refers to something the row does not have.
    """
    try:
        template = jinja_env.from_string(pattern)
        return template.render(**context)
    except UndefinedError as exc:
        raise NamingError(
            "Filename pattern {0!r} refers to a field that does not exist: {1}".format(
                pattern, exc
            )
        )
    except JinjaTemplateError as exc:
        raise NamingError(
            "Filename pattern {0!r} is not valid: {1}".format(pattern, exc)
        )


def build_name(pattern, context, jinja_env, extension=".docx"):
    """Render, sanitise and extension-correct one output filename."""
    rendered = render_pattern(pattern, context, jinja_env)
    safe, issues = sanitise(rendered)
    if not safe.lower().endswith(extension.lower()):
        # Trim a wrong extension the user may have typed, then apply the right one.
        stem, existing = os.path.splitext(safe)
        if existing.lower() in (".docx", ".pdf", ".doc"):
            safe = stem
        safe = safe + extension
    return safe, issues


def find_collisions(names):
    """Map each duplicated name to the indexes that produced it.

    Comparison is case-insensitive because Windows and macOS treat ``A.docx`` and
    ``a.docx`` as the same file, so a case-only difference still overwrites.
    """
    seen = {}
    for index, name in enumerate(names):
        seen.setdefault(name.lower(), []).append(index)
    return {name: idx for name, idx in seen.items() if len(idx) > 1}


def suggest_unique_pattern(dataset):
    """Suggest a filename pattern likely to be unique for this dataset.

    Prefers a column whose values are all distinct and non-empty; falls back to
    appending the row number.
    """
    candidates = []
    for column in dataset.columns:
        values = [row.get(column.key) for row in dataset.rows]
        cleaned = ["" if v is None else str(v).strip() for v in values]
        if not cleaned or any(not v for v in cleaned):
            continue
        if len(set(v.lower() for v in cleaned)) == len(cleaned):
            score = 0
            lowered = column.key.lower()
            for hint in ("id", "number", "no", "code", "ref", "email"):
                if hint in lowered:
                    score += 2
            for hint in ("name", "client", "customer", "company"):
                if hint in lowered:
                    score += 1
            candidates.append((score, column.key))
    if candidates:
        candidates.sort(key=lambda pair: (-pair[0], pair[1]))
        return "{{ %s }}" % candidates[0][1]
    if dataset.columns:
        return "{{ %s }}-{{ row_number }}" % dataset.columns[0].key
    return "document-{{ row_number }}"
