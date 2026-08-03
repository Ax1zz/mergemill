"""Shared Jinja2 environment for templates and filename patterns.

Two problems this solves that bite every naive mail-merge implementation:

1. A blank spreadsheet cell renders as the literal text ``None`` in the finished
   document. Users only discover this after printing 200 contracts.
2. A date cell renders as ``2026-08-03 00:00:00`` because openpyxl hands back a
   ``datetime`` and Jinja calls ``str()`` on it.

Both are fixed by a ``finalize`` hook, which formats values at output time while
leaving the underlying Python types intact so arithmetic and comparisons in
templates still work (``{% if amount > 1000 %}`` behaves as expected).
"""

import datetime as _dt
import decimal
from xml.sax.saxutils import escape as _xml_escape

from jinja2 import Environment, StrictUndefined
from jinja2.sandbox import SandboxedEnvironment

#: Default format used when a datetime has no meaningful time component.
DEFAULT_DATE_FORMAT = "%Y-%m-%d"
#: Default format used when a datetime does carry a time.
DEFAULT_DATETIME_FORMAT = "%Y-%m-%d %H:%M"


def _is_midnight(value):
    return (
        value.hour == 0
        and value.minute == 0
        and value.second == 0
        and value.microsecond == 0
    )


def format_value(value, date_format=DEFAULT_DATE_FORMAT,
                 datetime_format=DEFAULT_DATETIME_FORMAT):
    """Render a spreadsheet value the way a human would expect to see it.

    ``None`` becomes an empty string rather than ``"None"``; whole-number floats
    lose their trailing ``.0``; midnight datetimes lose their time component.
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        # Must precede the int check: bool is a subclass of int.
        return "Yes" if value else "No"
    if isinstance(value, _dt.datetime):
        fmt = date_format if _is_midnight(value) else datetime_format
        return value.strftime(fmt)
    if isinstance(value, _dt.date):
        return value.strftime(date_format)
    if isinstance(value, _dt.time):
        return value.strftime("%H:%M")
    if isinstance(value, float):
        if value != value:  # NaN
            return ""
        if value in (float("inf"), float("-inf")):
            return str(value)
        if value.is_integer():
            return str(int(value))
        return repr(value) if len(repr(value)) < 17 else "{0:.6f}".format(value)
    if isinstance(value, decimal.Decimal):
        normalised = value.normalize()
        return format(normalised, "f")
    return value


def _filter_date(value, fmt="%d.%m.%Y"):
    """``{{ start_date | date('%d %B %Y') }}``"""
    if value is None or value == "":
        return ""
    if isinstance(value, (_dt.datetime, _dt.date)):
        return value.strftime(fmt)
    return value


def _filter_num(value, decimals=2, thousands="", decimal_point="."):
    """``{{ amount | num(2, ' ') }}`` -> ``1 234.50``"""
    if value is None or value == "":
        return ""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return value
    text = "{0:,.{1}f}".format(number, int(decimals))
    integer, _, fraction = text.partition(".")
    integer = integer.replace(",", thousands)
    if int(decimals) <= 0:
        return integer
    return integer + decimal_point + fraction


def _filter_default_blank(value, fallback=""):
    """``{{ middle_name | blank('N/A') }}`` - replace empty values."""
    if value is None:
        return fallback
    if isinstance(value, str) and not value.strip():
        return fallback
    return value


def _filter_upper_first(value):
    text = "" if value is None else str(value)
    return text[:1].upper() + text[1:] if text else text


def build_environment(date_format=DEFAULT_DATE_FORMAT,
                      datetime_format=DEFAULT_DATETIME_FORMAT,
                      sandboxed=True, strict_undefined=False, escape_xml=True):
    """Create the Jinja environment used for documents and filenames.

    Sandboxed by default. Templates are supplied by the person running the tool,
    so this is not a security boundary in normal use, but sandboxing costs
    nothing and blocks the accidental ``{{ ''.__class__.__mro__ }}`` foot-gun if
    a template ever arrives from somewhere less trusted.

    ``strict_undefined`` controls what an unknown name does. Documents render
    leniently (an unknown name becomes empty text) because preflight has already
    verified every placeholder, and aborting a 500-document batch over one
    optional field is worse than a blank. Filename patterns render strictly, so
    a typo raises instead of quietly producing an empty filename.
    """
    def finalize(value):
        rendered = format_value(value, date_format, datetime_format)
        # A .docx is XML. A cell containing "Fenwick & Hale" or "A < B" would
        # otherwise produce a corrupt document that Word refuses to open, which
        # is the single most common way naive docx templating fails in the wild.
        # Only plain strings are escaped: docxtpl's RichText / InlineImage /
        # Subdoc objects inject their own XML and must pass through untouched.
        if escape_xml and isinstance(rendered, str):
            return _xml_escape(rendered)
        return rendered

    cls = SandboxedEnvironment if sandboxed else Environment
    kwargs = {"finalize": finalize, "keep_trailing_newline": True}
    if strict_undefined:
        kwargs["undefined"] = StrictUndefined
    env = cls(**kwargs)
    env.filters["date"] = _filter_date
    env.filters["num"] = _filter_num
    env.filters["blank"] = _filter_default_blank
    env.filters["upper_first"] = _filter_upper_first
    return env


def build_name_environment(date_format=DEFAULT_DATE_FORMAT,
                           datetime_format=DEFAULT_DATETIME_FORMAT):
    """Environment for filename patterns: strict about typos, and never escaped.

    Filenames are not XML, so "Smith & Jones" must stay "Smith & Jones" rather
    than becoming "Smith &amp; Jones.docx".
    """
    return build_environment(date_format, datetime_format,
                             strict_undefined=True, escape_xml=False)
