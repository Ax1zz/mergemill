"""Terminal presentation.

A CLI's interface is its output. Findings are grouped, colour-coded and indented
so the eye lands on errors first, and colour is disabled automatically when the
output is piped or NO_COLOR is set.
"""

import os
import shutil
import sys

_ANSI = {
    "reset": "\033[0m",
    "bold": "\033[1m",
    "dim": "\033[2m",
    "red": "\033[31m",
    "green": "\033[32m",
    "yellow": "\033[33m",
    "blue": "\033[34m",
    "magenta": "\033[35m",
    "cyan": "\033[36m",
    "grey": "\033[90m",
}


def colour_enabled(stream=None):
    stream = stream or sys.stdout
    if os.environ.get("NO_COLOR"):
        return False
    if os.environ.get("MERGEMILL_FORCE_COLOR"):
        return True
    return hasattr(stream, "isatty") and stream.isatty()


class Printer(object):
    """Writes formatted output to a stream, with optional colour."""

    def __init__(self, stream=None, use_colour=None):
        self.stream = stream or sys.stdout
        self.use_colour = (
            colour_enabled(self.stream) if use_colour is None else use_colour
        )

    def paint(self, text, *styles):
        if not self.use_colour or not styles:
            return text
        prefix = "".join(_ANSI.get(s, "") for s in styles)
        return prefix + text + _ANSI["reset"]

    def write(self, text=""):
        self.stream.write(text + "\n")

    def rule(self, char="─"):
        width = min(shutil.get_terminal_size((80, 20)).columns, 78)
        self.write(self.paint(char * width, "grey"))

    def heading(self, text):
        self.write()
        self.write(self.paint(text, "bold"))

    def kv(self, key, value, key_width=14):
        label = "{0:<{1}}".format(key, key_width)
        self.write("  " + self.paint(label, "grey") + str(value))

    def bullet(self, text, style="grey"):
        self.write("      " + self.paint("·", style) + " " + text)

    def success(self, text):
        self.write(self.paint("  ✓ ", "green") + text)

    def failure(self, text):
        self.write(self.paint("  ✗ ", "red") + text)

    def note(self, text):
        self.write(self.paint("  › ", "cyan") + text)


_SEVERITY_STYLE = {
    "error": ("ERROR", "red"),
    "warning": ("WARN ", "yellow"),
    "info": ("INFO ", "blue"),
}


def print_findings(result, printer, show_clean=True):
    """Render a PreflightResult."""
    if not result.findings:
        if show_clean:
            printer.write()
            printer.success(printer.paint("Preflight clean.", "bold") + " Nothing to fix.")
        return

    printer.write()
    for finding in result.findings:
        label, colour = _SEVERITY_STYLE.get(finding.severity, ("INFO ", "blue"))
        tag = printer.paint(" {0} ".format(label), "bold", colour)
        code = printer.paint(finding.code, "grey")
        printer.write("{0} {1}  {2}".format(tag, code, printer.paint(finding.title, "bold")))
        if finding.detail:
            for line in _wrap(finding.detail, 72):
                printer.write("        " + printer.paint(line, "grey"))
        for item in finding.items:
            printer.bullet(item, colour)
        if finding.hint:
            for index, line in enumerate(_wrap(finding.hint, 70)):
                prefix = "        " + (printer.paint("→ ", "cyan") if index == 0 else "  ")
                printer.write(prefix + line)
        printer.write()


def print_summary(result, printer, strict=False):
    """One-line verdict after the findings."""
    errors, warnings = len(result.errors), len(result.warnings)
    if errors:
        printer.write(
            printer.paint(
                "  {0} error{1}".format(errors, "" if errors == 1 else "s"),
                "bold", "red",
            )
            + printer.paint(
                " and {0} warning{1}".format(warnings, "" if warnings == 1 else "s")
                if warnings else "",
                "yellow",
            )
            + printer.paint("  —  nothing was generated.", "grey")
        )
    elif warnings:
        word = "blocking" if strict else "non-blocking"
        printer.write(
            printer.paint(
                "  {0} warning{1}".format(warnings, "" if warnings == 1 else "s"),
                "bold", "yellow",
            )
            + printer.paint("  ({0})".format(word), "grey")
        )
    else:
        printer.write(printer.paint("  No problems found.", "green"))


def _wrap(text, width):
    words = str(text).split()
    lines, current = [], ""
    for word in words:
        candidate = (current + " " + word).strip()
        if len(candidate) > width and current:
            lines.append(current)
            current = word
        else:
            current = candidate
    if current:
        lines.append(current)
    return lines or [""]


def progress_bar(done, total, printer, width=28):
    """In-place progress indicator; silent when not attached to a terminal."""
    stream = printer.stream
    if total == 0 or not (hasattr(stream, "isatty") and stream.isatty()):
        return
    filled = int(width * done / total)
    bar = "█" * filled + "░" * (width - filled)
    percent = int(100 * done / total)
    printer.stream.write(
        "\r  {0} {1:>3}%  {2}/{3}".format(
            printer.paint(bar, "cyan"), percent, done, total
        )
    )
    printer.stream.flush()
    if done == total:
        printer.stream.write("\r" + " " * (width + 24) + "\r")
        printer.stream.flush()
