"""Building and executing a render plan.

A plan is computed in full before any file is written, so `--dry-run` shows
exactly what a real run would do. During execution a failure on one row is
recorded and the batch continues: with 500 documents, aborting on row 3 and
leaving the user to guess which rows were written is the wrong behaviour.
"""

import datetime
import json
import os
import shutil
import tempfile

from .errors import PdfUnavailableError, RenderError
from .jinjaenv import build_environment, build_name_environment
from .context import build_contexts
from .data import group_rows
from . import naming


class RenderItem(object):
    """One document to be produced."""

    __slots__ = ("index", "context", "filename", "source_rows", "skipped", "reason")

    def __init__(self, index, context, filename, source_rows):
        self.index = index
        self.context = context
        self.filename = filename
        self.source_rows = source_rows
        self.skipped = False
        self.reason = ""


class RenderResult(object):
    """Outcome of executing a plan."""

    def __init__(self):
        self.written = []
        self.skipped = []
        self.failed = []
        self.pdf_written = []
        self.duration = 0.0

    @property
    def ok(self):
        return not self.failed

    def summary(self):
        return {
            "written": len(self.written),
            "skipped": len(self.skipped),
            "failed": len(self.failed),
            "pdf": len(self.pdf_written),
        }


class RenderPlan(object):
    """Everything needed to execute, decided up front."""

    def __init__(self, items, output_dir, template_path, dataset, options):
        self.items = items
        self.output_dir = output_dir
        self.template_path = template_path
        self.dataset = dataset
        self.options = options

    def __len__(self):
        return len(self.items)


def compile_filter(expression, jinja_env):
    """Compile a row filter such as ``status == 'active'`` into a callable."""
    if not expression:
        return None
    try:
        compiled = jinja_env.compile_expression(expression, undefined_to_none=True)
    except Exception as exc:
        raise RenderError(
            "Could not understand --filter {0!r}: {1}\n"
            "  Filters are Jinja expressions, for example: "
            "--filter \"country == 'DE' and amount > 100\"".format(expression, exc)
        )

    def predicate(context):
        try:
            return bool(compiled(**context))
        except Exception as exc:
            raise RenderError(
                "--filter {0!r} failed on row {1}: {2}".format(
                    expression, context.get("row_number", "?"), exc
                )
            )

    return predicate


def build_plan(dataset, template_path, name_pattern, output_dir, group_by=None,
               fmt="docx", jinja_env=None, row_filter=None, limit=None,
               skip_existing=False, name_env=None):
    """Compute every output filename and context without writing anything."""
    env = jinja_env or build_environment()
    names_env = name_env or build_name_environment()
    extension = ".docx"
    groups = group_rows(dataset, group_by) if group_by else None
    contexts = build_contexts(dataset, groups, group_by)

    predicate = compile_filter(row_filter, env)
    if predicate is not None:
        contexts = [pair for pair in contexts if predicate(pair[0])]

    if limit is not None and limit >= 0:
        contexts = contexts[:limit]

    items = []
    for index, (context, source_rows) in enumerate(contexts):
        filename, _issues = naming.build_name(
            name_pattern, context, names_env, extension)
        item = RenderItem(index, context, filename, source_rows)
        if skip_existing:
            target = os.path.join(output_dir, filename)
            final = target if fmt != "pdf" else os.path.splitext(target)[0] + ".pdf"
            if os.path.exists(final):
                item.skipped = True
                item.reason = "already exists"
        items.append(item)

    options = {
        "format": fmt,
        "group_by": group_by,
        "name_pattern": name_pattern,
        "filter": row_filter,
        "limit": limit,
        "skip_existing": skip_existing,
    }
    return RenderPlan(items, output_dir, template_path, dataset, options)


def _convert_to_pdf(docx_path, pdf_path):
    try:
        import dxpdf
    except ImportError as exc:
        raise PdfUnavailableError(str(exc))
    try:
        dxpdf.convert_file(docx_path, pdf_path)
    except Exception as exc:
        raise RenderError(
            "PDF conversion failed for {0}: {1}".format(
                os.path.basename(docx_path), exc
            )
        )
    if not os.path.exists(pdf_path) or os.path.getsize(pdf_path) == 0:
        raise RenderError(
            "PDF conversion produced no output for {0}".format(
                os.path.basename(docx_path)
            )
        )


def execute(plan, jinja_env=None, progress=None):
    """Run a plan, isolating per-document failures.

    ``progress`` is called as ``progress(done, total, item)`` after each document.
    """
    from docxtpl import DocxTemplate

    env = jinja_env or build_environment()
    result = RenderResult()
    started = datetime.datetime.now()
    fmt = plan.options.get("format", "docx")
    keep_docx = fmt in ("docx", "both")
    want_pdf = fmt in ("pdf", "both")

    if want_pdf:
        # Fail fast rather than after rendering 400 documents we cannot convert.
        try:
            import dxpdf  # noqa: F401
        except ImportError as exc:
            raise PdfUnavailableError(str(exc))

    try:
        os.makedirs(plan.output_dir, exist_ok=True)
    except OSError as exc:
        raise RenderError(
            "Could not create output folder {0}: {1}".format(plan.output_dir, exc)
        )

    total = len(plan.items)
    # Every document is built in a scratch directory and only moved into the
    # output folder once it is complete. A render or PDF failure therefore
    # leaves nothing behind: a half-written .docx sitting in the output folder
    # looks finished, and someone will eventually email it to a client.
    scratch = tempfile.mkdtemp(prefix="mergemill-")
    try:
        for done, item in enumerate(plan.items, start=1):
            if item.skipped:
                result.skipped.append(item)
                if progress:
                    progress(done, total, item)
                continue

            docx_target = os.path.join(plan.output_dir, item.filename)
            pdf_target = os.path.splitext(docx_target)[0] + ".pdf"
            # Keep the .docx suffix on the scratch file: the PDF backend
            # dispatches on extension.
            scratch_docx = os.path.join(scratch, "current.docx")
            scratch_pdf = os.path.join(scratch, "current.pdf")

            try:
                # A fresh DocxTemplate per document: docxtpl mutates internal
                # state while rendering, so reusing one corrupts later output.
                document = DocxTemplate(plan.template_path)
                document.render(item.context, env)
                document.save(scratch_docx)

                if want_pdf:
                    _convert_to_pdf(scratch_docx, scratch_pdf)

                # Only now, with everything built successfully, publish.
                if keep_docx:
                    shutil.move(scratch_docx, docx_target)
                    result.written.append(docx_target)
                if want_pdf:
                    shutil.move(scratch_pdf, pdf_target)
                    result.pdf_written.append(pdf_target)
            except PdfUnavailableError:
                raise
            except Exception as exc:
                result.failed.append((item, str(exc)))
            finally:
                for path in (scratch_docx, scratch_pdf):
                    if os.path.exists(path):
                        try:
                            os.remove(path)
                        except OSError:
                            pass
            if progress:
                progress(done, total, item)
    finally:
        shutil.rmtree(scratch, ignore_errors=True)

    result.duration = (datetime.datetime.now() - started).total_seconds()
    return result


def write_manifest(plan, result, path):
    """Record what was generated, so a run can be audited or reproduced."""
    entries = []
    written = set(result.written)
    pdfs = set(result.pdf_written)
    failed_by_index = {item.index: reason for item, reason in result.failed}

    for item in plan.items:
        docx_path = os.path.join(plan.output_dir, item.filename)
        pdf_path = os.path.splitext(docx_path)[0] + ".pdf"
        if item.index in failed_by_index:
            status = "failed"
        elif item.skipped:
            status = "skipped"
        else:
            status = "written"
        entry = {
            "status": status,
            "source_rows": item.source_rows,
            "outputs": [
                p for p in (docx_path if docx_path in written else None,
                            pdf_path if pdf_path in pdfs else None) if p
            ],
        }
        if item.index in failed_by_index:
            entry["error"] = failed_by_index[item.index]
        if item.skipped:
            entry["reason"] = item.reason
        entries.append(entry)

    manifest = {
        "tool": "mergemill",
        "generated_at": datetime.datetime.now().isoformat(timespec="seconds"),
        "template": os.path.abspath(plan.template_path),
        "data_source": os.path.abspath(plan.dataset.source),
        "sheet": plan.dataset.sheet,
        "output_dir": os.path.abspath(plan.output_dir),
        "options": plan.options,
        "summary": result.summary(),
        "duration_seconds": round(result.duration, 3),
        "documents": entries,
    }
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(manifest, handle, indent=2, ensure_ascii=False, default=str)
    return path
