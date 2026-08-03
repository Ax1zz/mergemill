"""Command line interface.

    mergemill init      create a working example you can run immediately
    mergemill inspect   what placeholders does this template use?
    mergemill check     preflight only - never writes documents
    mergemill run       preflight, then generate
    mergemill ui        local browser interface for non-technical users
"""

from __future__ import print_function

import argparse
import json
import os
import sys

from . import __version__, data, preflight, render, report, template as template_mod
from .errors import MergemillError
from .jinjaenv import build_environment
from .naming import suggest_unique_pattern

DEFAULT_NAME_PATTERN = "{{ row_index }}"


def _printer(args):
    use_colour = None
    if getattr(args, "no_color", False):
        use_colour = False
    return report.Printer(use_colour=use_colour)


def _load_inputs(args, printer):
    dataset = data.load(args.data, sheet=getattr(args, "sheet", None),
                        delimiter=getattr(args, "delimiter", None))
    info = template_mod.inspect(args.template)
    return dataset, info


def _resolve_pattern(args, dataset, printer):
    """Use the user's --name, or suggest one and say so out loud."""
    if getattr(args, "name", None):
        return args.name, False
    suggestion = suggest_unique_pattern(dataset)
    return suggestion, True


def _describe_inputs(printer, dataset, info, pattern, suggested, output_dir=None):
    printer.heading("Inputs")
    printer.kv("Template", "{0}  ({1} placeholder{2})".format(
        os.path.basename(info.path), len(info.raw_tags),
        "" if len(info.raw_tags) == 1 else "s"))
    sheet = "  [sheet: {0}]".format(dataset.sheet) if dataset.sheet else ""
    printer.kv("Data", "{0}  ({1} row{2}, {3} column{4}){5}".format(
        os.path.basename(dataset.source), len(dataset.rows),
        "" if len(dataset.rows) == 1 else "s", len(dataset.columns),
        "" if len(dataset.columns) == 1 else "s", sheet))
    label = pattern + (printer.paint("   (auto-chosen)", "grey") if suggested else "")
    printer.kv("Filenames", label)
    if output_dir:
        printer.kv("Output", output_dir)


# --------------------------------------------------------------------------- #
# commands
# --------------------------------------------------------------------------- #

def cmd_inspect(args):
    printer = _printer(args)
    info = template_mod.inspect(args.template)

    if args.json:
        payload = {
            "template": info.path,
            "ok": info.ok,
            "variables": sorted(info.variables),
            "statements": sorted(info.statements),
            "tags": info.raw_tags,
        }
        if not info.ok:
            payload["error"] = str(info.syntax_error)
        print(json.dumps(payload, indent=2, ensure_ascii=False))
        return 0 if info.ok else 2

    printer.heading("Template")
    printer.kv("File", info.path)

    if not info.ok:
        message, hints = template_mod.describe_syntax_error(info.syntax_error)
        printer.write()
        printer.failure(printer.paint("Syntax error: ", "bold") + message)
        for hint in hints:
            printer.note(hint)
        return 2

    if not info.raw_tags:
        printer.write()
        printer.failure("No placeholders found in this template.")
        printer.note(
            "Placeholders are typed directly into the document, e.g. {{ client_name }}."
        )
        return 0

    printer.heading("Placeholders ({0})".format(len(info.variables)))
    for name in sorted(info.variables):
        printer.write("  " + printer.paint("{{ ", "grey") +
                      printer.paint(name, "cyan") + printer.paint(" }}", "grey"))

    if info.statements:
        printer.heading("Logic used")
        for statement in sorted(info.statements):
            printer.write("  " + printer.paint(statement, "magenta"))
    return 0


def cmd_check(args):
    printer = _printer(args)
    dataset, info = _load_inputs(args, printer)
    pattern, suggested = _resolve_pattern(args, dataset, printer)
    env = build_environment(date_format=args.date_format)

    result = preflight.run(
        dataset, info, pattern,
        output_dir=getattr(args, "out", None),
        group_by=args.group_by,
        extension=".docx",
        jinja_env=env,
        overwrite=getattr(args, "overwrite", False),
    )

    if args.json:
        print(json.dumps(result.to_dict(), indent=2, ensure_ascii=False))
        return result.exit_code(args.strict)

    _describe_inputs(printer, dataset, info, pattern, suggested)
    if result.group_count is not None:
        printer.kv("Would create", "{0} document{1}".format(
            result.group_count, "" if result.group_count == 1 else "s"))

    report.print_findings(result, printer)
    report.print_summary(result, printer, args.strict)

    if result.ok and result.resolved_names:
        printer.heading("First filenames")
        for name in result.resolved_names[:5]:
            printer.write("  " + printer.paint(name, "green"))
        if len(result.resolved_names) > 5:
            printer.write(printer.paint(
                "  ... and {0} more".format(len(result.resolved_names) - 5), "grey"))
    printer.write()
    return result.exit_code(args.strict)


def cmd_run(args):
    printer = _printer(args)
    dataset, info = _load_inputs(args, printer)
    pattern, suggested = _resolve_pattern(args, dataset, printer)
    env = build_environment(date_format=args.date_format)

    _describe_inputs(printer, dataset, info, pattern, suggested, args.out)

    result = preflight.run(
        dataset, info, pattern, output_dir=args.out, group_by=args.group_by,
        extension=".docx", jinja_env=env, overwrite=args.overwrite,
    )
    report.print_findings(result, printer, show_clean=True)

    blocked = not result.ok or (args.strict and result.warnings)
    if blocked and not args.force:
        report.print_summary(result, printer, args.strict)
        printer.write()
        printer.note("Fix the above, or re-run with --force to generate anyway.")
        printer.write()
        return result.exit_code(args.strict)
    if blocked and args.force:
        printer.note(printer.paint("--force given: generating despite the above.", "yellow"))

    plan = render.build_plan(
        dataset, info.path, pattern, args.out, group_by=args.group_by,
        fmt=args.format, jinja_env=env, row_filter=args.filter,
        limit=args.limit, skip_existing=args.skip_existing,
    )

    if not plan.items:
        printer.write()
        printer.failure("Nothing to generate (all rows filtered out).")
        printer.write()
        return 1

    if args.dry_run:
        printer.heading("Dry run — {0} document{1} would be written".format(
            len(plan), "" if len(plan) == 1 else "s"))
        for item in plan.items[:20]:
            marker = printer.paint("skip", "grey") if item.skipped else printer.paint("new ", "green")
            rows = ",".join(str(r) for r in item.source_rows[:4])
            printer.write("  {0}  {1}  {2}".format(
                marker, item.filename, printer.paint("(row " + rows + ")", "grey")))
        if len(plan) > 20:
            printer.write(printer.paint("  ... and {0} more".format(len(plan) - 20), "grey"))
        printer.write()
        printer.note("No files were written. Remove --dry-run to generate.")
        printer.write()
        return 0

    printer.heading("Generating")

    def on_progress(done, total, item):
        report.progress_bar(done, total, printer)

    outcome = render.execute(plan, jinja_env=env, progress=on_progress)

    written, skipped, failed = len(outcome.written), len(outcome.skipped), len(outcome.failed)
    if written:
        printer.success("{0} document{1} written to {2}".format(
            written, "" if written == 1 else "s", printer.paint(args.out, "bold")))
    if outcome.pdf_written:
        printer.success("{0} PDF{1} written".format(
            len(outcome.pdf_written), "" if len(outcome.pdf_written) == 1 else "s"))
    if skipped:
        printer.write(printer.paint("  – {0} skipped (already existed)".format(skipped), "grey"))
    if failed:
        printer.failure("{0} document{1} failed:".format(failed, "" if failed == 1 else "s"))
        for item, reason in outcome.failed[:8]:
            printer.bullet("{0} (row {1}): {2}".format(
                item.filename, item.source_rows[0], reason), "red")
        if failed > 8:
            printer.bullet("... and {0} more".format(failed - 8), "red")

    manifest_path = args.manifest
    if manifest_path is None and written:
        manifest_path = os.path.join(args.out, "mergemill-manifest.json")
    if manifest_path:
        render.write_manifest(plan, outcome, manifest_path)
        printer.write(printer.paint("  manifest: " + manifest_path, "grey"))

    printer.write(printer.paint(
        "  finished in {0:.2f}s".format(outcome.duration), "grey"))
    printer.write()
    return 0 if outcome.ok else 1


def cmd_init(args):
    from .examples import write_example
    printer = _printer(args)
    target = args.directory
    created = write_example(target)
    printer.heading("Example created")
    for path in created:
        printer.success(path)
    printer.write()
    printer.note("Try it:")
    printer.write(printer.paint(
        "     mergemill check {0} {1}".format(created[0], created[1]), "cyan"))
    printer.write(printer.paint(
        "     mergemill run   {0} {1} -o {2} --name \"{{{{ client_name }}}}\"".format(
            created[0], created[1], os.path.join(target, "out")), "cyan"))
    printer.write()
    printer.note("Then try the many-to-one merge Word cannot do:")
    printer.write(printer.paint(
        "     mergemill run   {0} {1} -o {2} --group-by invoice_no --name \"{{{{ group_value }}}}\"".format(
            created[2], created[3], os.path.join(target, "out")), "cyan"))
    printer.write()
    return 0


def cmd_ui(args):
    from .webui import serve
    return serve(host=args.host, port=args.port, open_browser=not args.no_browser)


# --------------------------------------------------------------------------- #
# parser
# --------------------------------------------------------------------------- #

def build_parser():
    parser = argparse.ArgumentParser(
        prog="mergemill",
        description=(
            "Batch-generate Word and PDF documents from a spreadsheet, with a "
            "preflight check that catches mistakes before you generate them."
        ),
        epilog="Docs and examples: https://github.com/mergemill/mergemill",
    )
    parser.add_argument("--version", action="version",
                        version="mergemill {0}".format(__version__))
    subparsers = parser.add_subparsers(dest="command")

    def common(sub):
        sub.add_argument("--no-color", action="store_true", help="disable coloured output")

    def io_args(sub):
        sub.add_argument("template", help="path to the .docx template")
        sub.add_argument("data", help="path to the .xlsx / .csv data file")
        sub.add_argument("--sheet", help="worksheet name (default: first sheet)")
        sub.add_argument("--delimiter", help="CSV delimiter (default: auto-detect)")
        sub.add_argument("--name", help='output filename pattern, e.g. "{{ client }}-{{ id }}"')
        sub.add_argument("--group-by", metavar="COLUMN",
                         help="one document per distinct value; rows available as {{ rows }}")
        sub.add_argument("--date-format", default="%Y-%m-%d",
                         help="strftime format for date cells (default: %%Y-%%m-%%d)")

    p_inspect = subparsers.add_parser(
        "inspect", help="list the placeholders a template uses")
    p_inspect.add_argument("template", help="path to the .docx template")
    p_inspect.add_argument("--json", action="store_true", help="machine-readable output")
    common(p_inspect)
    p_inspect.set_defaults(func=cmd_inspect)

    p_check = subparsers.add_parser(
        "check", help="preflight only; never writes documents")
    io_args(p_check)
    p_check.add_argument("-o", "--out", help="output folder (checked for clashes)")
    p_check.add_argument("--strict", action="store_true", help="treat warnings as errors")
    p_check.add_argument("--overwrite", action="store_true",
                         help="do not warn about existing files")
    p_check.add_argument("--json", action="store_true", help="machine-readable output")
    common(p_check)
    p_check.set_defaults(func=cmd_check)

    p_run = subparsers.add_parser("run", help="preflight, then generate documents")
    io_args(p_run)
    p_run.add_argument("-o", "--out", default="out", help="output folder (default: ./out)")
    p_run.add_argument("--format", choices=["docx", "pdf", "both"], default="docx",
                       help="output format (default: docx)")
    p_run.add_argument("--filter", help="only rows matching a Jinja expression")
    p_run.add_argument("--limit", type=int, help="stop after N documents")
    p_run.add_argument("--skip-existing", action="store_true",
                       help="leave files that already exist untouched")
    p_run.add_argument("--overwrite", action="store_true",
                       help="overwrite existing files without warning")
    p_run.add_argument("--dry-run", action="store_true",
                       help="show what would be written, write nothing")
    p_run.add_argument("--strict", action="store_true", help="treat warnings as errors")
    p_run.add_argument("--force", action="store_true",
                       help="generate even if preflight found errors")
    p_run.add_argument("--manifest", help="write the JSON manifest here")
    common(p_run)
    p_run.set_defaults(func=cmd_run)

    p_init = subparsers.add_parser(
        "init", help="create a runnable example template and spreadsheet")
    p_init.add_argument("directory", nargs="?", default="mergemill-example",
                        help="where to create it (default: ./mergemill-example)")
    common(p_init)
    p_init.set_defaults(func=cmd_init)

    p_ui = subparsers.add_parser("ui", help="open the local browser interface")
    p_ui.add_argument("--port", type=int, default=8765, help="port (default: 8765)")
    p_ui.add_argument("--host", default="127.0.0.1", help="bind address (default: 127.0.0.1)")
    p_ui.add_argument("--no-browser", action="store_true", help="do not open a browser")
    common(p_ui)
    p_ui.set_defaults(func=cmd_ui)

    return parser


def main(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)
    if not getattr(args, "command", None):
        parser.print_help()
        return 0
    try:
        return args.func(args)
    except MergemillError as exc:
        printer = report.Printer(stream=sys.stderr)
        printer.write()
        printer.failure(printer.paint(str(exc), "red"))
        printer.write()
        return exc.exit_code
    except KeyboardInterrupt:  # pragma: no cover
        sys.stderr.write("\nInterrupted.\n")
        return 130


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
