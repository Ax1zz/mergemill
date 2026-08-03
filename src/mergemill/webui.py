"""A local browser interface, built on the standard library only.

The person who most needs this tool is a paralegal or an HR coordinator, and they
are never going to open a terminal. So the same engine is exposed over a tiny
HTTP server bound to localhost.

Files arrive as base64 inside a JSON body rather than as multipart form data.
That avoids the ``cgi`` module, which is deprecated from Python 3.11 and removed
in 3.13, and keeps this file dependency-free.

Nothing is uploaded anywhere: the server is the user's own machine, uploads land
in a temporary directory, and that directory is deleted when the request ends.
"""

import base64
import binascii
import io
import json
import os
import shutil
import sys
import tempfile
import threading
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from . import data as data_mod
from . import preflight as preflight_mod
from . import render as render_mod
from . import template as template_mod
from .errors import MergemillError
from .jinjaenv import build_environment, build_name_environment
from .naming import suggest_unique_pattern

#: Refuse payloads larger than this to avoid exhausting memory.
MAX_UPLOAD_BYTES = 64 * 1024 * 1024

ALLOWED_TEMPLATE_EXT = (".docx",)
ALLOWED_DATA_EXT = (".xlsx", ".xlsm", ".csv", ".tsv", ".txt")


def _asset(name):
    here = os.path.dirname(os.path.abspath(__file__))
    with open(os.path.join(here, "assets", name), "r", encoding="utf-8") as handle:
        return handle.read()


def _safe_basename(name, allowed_ext, fallback):
    """Never trust a client-supplied filename; keep only a safe leaf name."""
    base = os.path.basename(str(name or "")).replace("\\", "/").split("/")[-1]
    base = "".join(ch for ch in base if ch.isalnum() or ch in " ._-()[]").strip()
    ext = os.path.splitext(base)[1].lower()
    if ext not in allowed_ext:
        raise MergemillError(
            "Unsupported file type {0!r}. Expected: {1}".format(
                ext or "(none)", ", ".join(allowed_ext)
            )
        )
    return base or fallback


def _write_upload(payload, directory, allowed_ext, fallback):
    if not isinstance(payload, dict) or "b64" not in payload:
        raise MergemillError("Missing file in request.")
    name = _safe_basename(payload.get("name"), allowed_ext, fallback)
    try:
        blob = base64.b64decode(payload["b64"], validate=True)
    except (binascii.Error, ValueError):
        raise MergemillError("Uploaded file {0!r} was not valid base64.".format(name))
    if len(blob) > MAX_UPLOAD_BYTES:
        raise MergemillError("File {0!r} is too large.".format(name))
    if not blob:
        raise MergemillError("File {0!r} is empty.".format(name))
    path = os.path.join(directory, name)
    with open(path, "wb") as handle:
        handle.write(blob)
    return path


class Handler(BaseHTTPRequestHandler):
    server_version = "mergemill"
    protocol_version = "HTTP/1.1"

    # ---- plumbing --------------------------------------------------------- #

    def log_message(self, fmt, *args):  # keep the console clean
        pass

    def _send(self, code, body, content_type="application/json; charset=utf-8"):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        self.wfile.write(body)

    def _json(self, code, payload):
        self._send(code, json.dumps(payload, ensure_ascii=False, default=str))

    def _read_json(self):
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            raise MergemillError("Malformed request.")
        if length <= 0:
            raise MergemillError("Empty request body.")
        if length > MAX_UPLOAD_BYTES * 2:
            raise MergemillError("Request too large.")
        raw = self.rfile.read(length)
        try:
            return json.loads(raw.decode("utf-8"))
        except (ValueError, UnicodeDecodeError):
            raise MergemillError("Request body was not valid JSON.")

    # ---- routes ----------------------------------------------------------- #

    def do_GET(self):
        path = self.path.split("?")[0]
        if path in ("/", "/index.html"):
            self._send(200, _asset("ui.html"), "text/html; charset=utf-8")
        elif path == "/health":
            self._json(200, {"ok": True})
        else:
            self._json(404, {"error": "Not found"})

    def do_POST(self):
        path = self.path.split("?")[0]
        routes = {
            "/api/columns": self.api_columns,
            "/api/check": self.api_check,
            "/api/generate": self.api_generate,
        }
        handler = routes.get(path)
        if handler is None:
            self._json(404, {"error": "Not found"})
            return

        workdir = tempfile.mkdtemp(prefix="mergemill-")
        try:
            body = self._read_json()
            handler(body, workdir)
        except MergemillError as exc:
            self._json(400, {"error": str(exc)})
        except Exception as exc:  # unexpected: report without leaking a traceback
            self._json(500, {"error": "Unexpected error: {0}".format(exc)})
        finally:
            shutil.rmtree(workdir, ignore_errors=True)

    # ---- handlers --------------------------------------------------------- #

    def api_columns(self, body, workdir):
        path = _write_upload(body.get("data"), workdir, ALLOWED_DATA_EXT, "data.xlsx")
        dataset = data_mod.load(path)
        self._json(200, {
            "columns": [
                {"original": c.original, "key": c.key} for c in dataset.columns
            ],
            "rows": len(dataset.rows),
            "sheet": dataset.sheet,
            "suggested_pattern": suggest_unique_pattern(dataset),
        })

    def _prepare(self, body, workdir):
        tpl_path = _write_upload(
            body.get("template"), workdir, ALLOWED_TEMPLATE_EXT, "template.docx")
        data_path = _write_upload(
            body.get("data"), workdir, ALLOWED_DATA_EXT, "data.xlsx")
        dataset = data_mod.load(data_path)
        info = template_mod.inspect(tpl_path)
        pattern = (body.get("pattern") or "").strip() or suggest_unique_pattern(dataset)
        group_by = (body.get("group_by") or "").strip() or None
        return dataset, info, pattern, group_by

    def api_check(self, body, workdir):
        dataset, info, pattern, group_by = self._prepare(body, workdir)
        result = preflight_mod.run(
            dataset, info, pattern, output_dir=None, group_by=group_by,
            jinja_env=build_environment(), name_env=build_name_environment(),
        )
        payload = result.to_dict()
        payload["names"] = result.resolved_names
        payload["pattern"] = pattern
        self._json(200, payload)

    def api_generate(self, body, workdir):
        dataset, info, pattern, group_by = self._prepare(body, workdir)
        fmt = body.get("format") or "docx"
        if fmt not in ("docx", "pdf", "both"):
            raise MergemillError("Unknown output format {0!r}.".format(fmt))

        result = preflight_mod.run(
            dataset, info, pattern, output_dir=None, group_by=group_by,
            jinja_env=build_environment(), name_env=build_name_environment(),
        )
        if not result.ok:
            raise MergemillError(
                "Preflight found {0} error(s); fix them before generating.".format(
                    len(result.errors)
                )
            )

        outdir = os.path.join(workdir, "out")
        plan = render_mod.build_plan(
            dataset, info.path, pattern, outdir, group_by=group_by,
            fmt=fmt, jinja_env=build_environment(),
            name_env=build_name_environment(),
        )
        outcome = render_mod.execute(plan)

        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
            for path in outcome.written + outcome.pdf_written:
                archive.write(path, os.path.basename(path))
            manifest = os.path.join(outdir, "mergemill-manifest.json")
            render_mod.write_manifest(plan, outcome, manifest)
            archive.write(manifest, "mergemill-manifest.json")

        self._json(200, {
            "zip": base64.b64encode(buffer.getvalue()).decode("ascii"),
            "filename": "mergemill-documents.zip",
            "written": len(outcome.written) or len(outcome.pdf_written),
            "failed": len(outcome.failed),
            "errors": [reason for _item, reason in outcome.failed[:5]],
        })


def serve(host="127.0.0.1", port=8765, open_browser=True):
    """Start the local server. Returns a process exit code."""
    if host not in ("127.0.0.1", "localhost", "::1"):
        sys.stderr.write(
            "Refusing to bind to {0}. mergemill's UI has no authentication and "
            "handles confidential documents, so it only listens on localhost.\n".format(host)
        )
        return 2

    try:
        server = ThreadingHTTPServer((host, port), Handler)
    except OSError as exc:
        sys.stderr.write(
            "Could not start on {0}:{1} - {2}\nTry a different --port.\n".format(
                host, port, exc
            )
        )
        return 2

    url = "http://{0}:{1}/".format(host, port)
    sys.stdout.write("\n  mergemill UI running at \033[1m{0}\033[0m\n".format(url))
    sys.stdout.write("  Files never leave this machine. Press Ctrl+C to stop.\n\n")
    sys.stdout.flush()

    if open_browser:
        threading.Timer(0.4, lambda: webbrowser.open(url)).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        sys.stdout.write("\n  Stopped.\n")
    finally:
        server.server_close()
    return 0
