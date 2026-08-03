"""Inspecting a .docx template without rendering it.

Word splits a typing run wherever formatting changes, so ``{{ client_name }}``
can be stored as three separate XML runs. docxtpl's ``patch_xml`` stitches those
back together; this module reuses that so both variable discovery and raw-tag
extraction see the same text a render would.
"""

import os
import re
import zipfile

from jinja2 import meta, nodes
from jinja2.exceptions import TemplateSyntaxError

from .errors import TemplateError
from .jinjaenv import build_environment

#: Matches ``{{ expr }}`` and ``{% stmt %}`` in patched template XML.
_TAG_RE = re.compile(r"\{\{.*?\}\}|\{%.*?%\}", re.DOTALL)
#: Statement keyword, e.g. ``for`` in ``{%tr for row in rows %}``.
_STATEMENT_RE = re.compile(r"\{%-?\s*(?:tr|tc|r|p)?\s*(\w+)")


class TemplateInfo(object):
    """Everything preflight needs to know about a template."""

    def __init__(self, path, variables, raw_tags, statements, syntax_error=None,
                 attributes=None):
        self.path = path
        #: Top-level variable names the template refers to.
        self.variables = variables
        #: Attribute/item names reached through a loop variable, e.g. the
        #: "description" in {{ line.description }}. Without these, every column
        #: consumed inside a {% for %} loop looks unused.
        self.attributes = attributes or set()
        #: Raw tag strings, in document order, for diagnostics.
        self.raw_tags = raw_tags
        #: Jinja statement keywords used (``for``, ``if``, ...).
        self.statements = statements
        #: TemplateSyntaxError if the template does not parse, else None.
        self.syntax_error = syntax_error

    @property
    def ok(self):
        return self.syntax_error is None

    @property
    def has_placeholders(self):
        return bool(self.raw_tags)

    def __repr__(self):
        return "TemplateInfo(path={0!r}, variables={1})".format(
            self.path, sorted(self.variables)
        )


def _combined_xml(docx_template):
    """Patched XML of the body plus every header and footer part."""
    from docx import Document
    from docx.oxml import parse_xml

    document = Document(docx_template.template_file)
    xml = docx_template.patch_xml(
        docx_template.xml_to_string(document._element.body)
    )
    for uri in (docx_template.HEADER_URI, docx_template.FOOTER_URI):
        for _key, rel in document._part.rels.items():
            if rel.reltype == uri and rel.target_part.blob:
                part_xml = docx_template.xml_to_string(
                    parse_xml(rel.target_part.blob)
                )
                xml += docx_template.patch_xml(part_xml)
    return xml


def _validate_docx(path):
    if not os.path.exists(path):
        raise TemplateError("Template not found: {0}".format(path))
    if os.path.isdir(path):
        raise TemplateError("{0} is a directory, not a .docx template.".format(path))
    suffix = os.path.splitext(path)[1].lower()
    if suffix == ".doc":
        raise TemplateError(
            "Legacy .doc templates are not supported. Open the file in Word and "
            "'Save As' .docx, then try again."
        )
    if suffix != ".docx":
        raise TemplateError(
            "Template must be a .docx file (got {0!r}).".format(suffix or "no extension")
        )
    if not zipfile.is_zipfile(path):
        raise TemplateError(
            "{0} is not a valid .docx file. A .docx is a zip archive; this file "
            "is not one. It may be corrupt, or renamed from another format.".format(path)
        )


def inspect(path, jinja_env=None):
    """Parse a template and report its placeholders, without rendering.

    A syntax error is captured on the returned :class:`TemplateInfo` rather than
    raised, so preflight can report it alongside other findings.
    """
    path = str(path)
    _validate_docx(path)

    from docxtpl import DocxTemplate

    try:
        doc = DocxTemplate(path)
    except Exception as exc:
        raise TemplateError("Could not open template {0}: {1}".format(path, exc))

    env = jinja_env or build_environment()

    try:
        xml = _combined_xml(doc)
    except Exception as exc:
        raise TemplateError(
            "Could not read the contents of {0}: {1}".format(path, exc)
        )

    raw_tags = _TAG_RE.findall(xml)
    statements = set()
    for tag in raw_tags:
        if tag.startswith("{%"):
            match = _STATEMENT_RE.match(tag)
            if match:
                statements.add(match.group(1))

    attributes = set()
    try:
        parsed = env.parse(xml)
        variables = set(meta.find_undeclared_variables(parsed))
        for node in parsed.find_all(nodes.Getattr):
            attributes.add(node.attr)
        for node in parsed.find_all(nodes.Getitem):
            key = getattr(node.arg, "value", None)
            if isinstance(key, str):
                attributes.add(key)
        # Column names also appear as plain strings in filter arguments, e.g.
        # {{ rows | sum(attribute='line_total') }}. Treating string constants as
        # possible references only ever suppresses a false "unused column"
        # warning, so the trade-off is safe.
        for node in parsed.find_all(nodes.Const):
            if isinstance(node.value, str) and node.value:
                attributes.add(node.value)
        syntax_error = None
    except TemplateSyntaxError as exc:
        variables = set()
        syntax_error = exc

    return TemplateInfo(path, variables, raw_tags, statements, syntax_error,
                        attributes)


def describe_syntax_error(error):
    """Turn a Jinja TemplateSyntaxError into advice a Word user can act on."""
    message = getattr(error, "message", None) or str(error)
    hints = []
    lowered = message.lower()
    if "unknown tag" in lowered and "endfor" in lowered:
        hints.append(
            "A {% endfor %} has no matching {% for %}. When looping table rows, "
            "{%tr for ... %} and {%tr endfor %} must sit in SEPARATE rows - the "
            "rows between them are what gets repeated."
        )
    elif "unknown tag" in lowered and "endif" in lowered:
        hints.append("An {% endif %} has no matching {% if %}.")
    elif "unexpected end of template" in lowered:
        hints.append(
            "A block was opened but never closed - check every {% for %} has an "
            "{% endfor %} and every {% if %} has an {% endif %}."
        )
    elif "expected token" in lowered:
        hints.append(
            "Check for a stray brace or a missing operator. Word sometimes turns "
            "straight quotes into curly quotes, which Jinja cannot parse - retype "
            "any quotes inside {{ }} or {% %}."
        )
    hints.append(
        "Tip: type each placeholder in one go without moving the cursor mid-tag; "
        "Word splits interrupted typing into separate runs."
    )
    return message, hints
