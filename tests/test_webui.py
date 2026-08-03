"""The local web UI: routing, validation and the security posture."""

import base64
import io
import json
import threading
import zipfile
from http.server import ThreadingHTTPServer

import pytest

from mergemill import webui


@pytest.fixture
def server():
    """A real HTTP server on an ephemeral port."""
    httpd = ThreadingHTTPServer(("127.0.0.1", 0), webui.Handler)
    thread = threading.Thread(target=httpd.serve_forever, daemon=True)
    thread.start()
    yield "http://127.0.0.1:{0}".format(httpd.server_address[1])
    httpd.shutdown()
    httpd.server_close()


def post(base, path, payload):
    import urllib.error
    import urllib.request

    request = urllib.request.Request(
        base + path,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
    )
    try:
        with urllib.request.urlopen(request) as response:
            return response.status, json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        return exc.code, json.loads(exc.read().decode("utf-8"))


def get(base, path):
    import urllib.error
    import urllib.request

    try:
        with urllib.request.urlopen(base + path) as response:
            return response.status, response.read().decode("utf-8")
    except urllib.error.HTTPError as exc:
        return exc.code, exc.read().decode("utf-8")


def as_upload(path, name):
    with open(path, "rb") as handle:
        return {"name": name, "b64": base64.b64encode(handle.read()).decode("ascii")}


class TestRouting:
    def test_index_serves_the_ui(self, server):
        status, body = get(server, "/")
        assert status == 200 and "mergemill" in body

    def test_health(self, server):
        status, body = get(server, "/health")
        assert status == 200 and json.loads(body)["ok"] is True

    def test_unknown_path_is_404(self, server):
        assert get(server, "/nope")[0] == 404

    def test_unknown_api_path_is_404(self, server):
        assert post(server, "/api/nope", {})[0] == 404


class TestColumns:
    def test_returns_columns_and_a_suggestion(self, server, make_xlsx):
        xlsx = make_xlsx(["Client Name", "Ref"], [["Acme", "R1"]])
        status, payload = post(server, "/api/columns",
                               {"data": as_upload(xlsx, "data.xlsx")})
        assert status == 200
        assert [c["key"] for c in payload["columns"]] == ["client_name", "ref"]
        assert payload["rows"] == 1
        assert "{{" in payload["suggested_pattern"]


class TestCheck:
    def test_clean_input(self, server, make_docx, make_xlsx):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        status, payload = post(server, "/api/check", {
            "template": as_upload(tpl, "t.docx"),
            "data": as_upload(xlsx, "d.xlsx"),
            "pattern": "{{ name }}",
        })
        assert status == 200 and payload["ok"] is True
        assert payload["names"] == ["Acme.docx"]

    def test_reports_findings(self, server, make_docx, make_xlsx):
        tpl = make_docx(["Hi {{ nmae }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        _status, payload = post(server, "/api/check", {
            "template": as_upload(tpl, "t.docx"),
            "data": as_upload(xlsx, "d.xlsx"),
            "pattern": "{{ name }}",
        })
        assert payload["ok"] is False
        assert any(f["code"] == "E002" for f in payload["findings"])


class TestGenerate:
    def test_returns_a_zip_of_documents(self, server, make_docx, make_xlsx):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"], ["Beta"]])
        status, payload = post(server, "/api/generate", {
            "template": as_upload(tpl, "t.docx"),
            "data": as_upload(xlsx, "d.xlsx"),
            "pattern": "{{ name }}",
            "format": "docx",
        })
        assert status == 200 and payload["written"] == 2
        archive = zipfile.ZipFile(io.BytesIO(base64.b64decode(payload["zip"])))
        names = archive.namelist()
        assert "Acme.docx" in names and "Beta.docx" in names
        assert "mergemill-manifest.json" in names

    def test_refuses_when_preflight_fails(self, server, make_docx, make_xlsx):
        tpl = make_docx(["Hi {{ nmae }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        status, payload = post(server, "/api/generate", {
            "template": as_upload(tpl, "t.docx"),
            "data": as_upload(xlsx, "d.xlsx"),
            "pattern": "{{ name }}",
        })
        assert status == 400 and "Preflight" in payload["error"]

    def test_unknown_format_rejected(self, server, make_docx, make_xlsx):
        tpl = make_docx(["Hi {{ name }}"])
        xlsx = make_xlsx(["Name"], [["Acme"]])
        status, _payload = post(server, "/api/generate", {
            "template": as_upload(tpl, "t.docx"),
            "data": as_upload(xlsx, "d.xlsx"),
            "pattern": "{{ name }}",
            "format": "exe",
        })
        assert status == 400


class TestInputValidation:
    def test_missing_file_is_a_clean_400(self, server):
        status, payload = post(server, "/api/columns", {})
        assert status == 400 and "error" in payload

    def test_invalid_base64(self, server):
        status, payload = post(server, "/api/columns",
                               {"data": {"name": "d.xlsx", "b64": "!!!not base64!!!"}})
        assert status == 400 and "base64" in payload["error"]

    def test_wrong_extension_rejected(self, server):
        status, payload = post(server, "/api/columns", {
            "data": {"name": "evil.exe", "b64": base64.b64encode(b"x").decode()}})
        assert status == 400 and "Unsupported" in payload["error"]

    def test_empty_file_rejected(self, server):
        status, _payload = post(server, "/api/columns", {
            "data": {"name": "d.csv", "b64": ""}})
        assert status == 400

    def test_path_traversal_in_filename_is_neutralised(self, server, make_xlsx):
        # A crafted name must never escape the temp working directory.
        xlsx = make_xlsx(["Name"], [["Acme"]])
        upload = as_upload(xlsx, "../../../../tmp/evil.xlsx")
        status, payload = post(server, "/api/columns", {"data": upload})
        assert status == 200
        assert payload["rows"] == 1

    def test_malformed_json_body(self, server):
        import urllib.error
        import urllib.request
        request = urllib.request.Request(
            server + "/api/columns", data=b"{not json",
            headers={"Content-Type": "application/json"})
        try:
            urllib.request.urlopen(request)
            assert False, "should have failed"
        except urllib.error.HTTPError as exc:
            assert exc.code == 400


class TestSecurityPosture:
    def test_refuses_to_bind_to_a_public_interface(self):
        # No authentication + confidential documents = localhost only.
        assert webui.serve(host="0.0.0.0", port=0, open_browser=False) == 2

    def test_safe_basename_strips_directories(self):
        assert webui._safe_basename("../../etc/passwd.docx", (".docx",), "f.docx") \
            == "passwd.docx"

    def test_safe_basename_rejects_bad_extension(self):
        from mergemill.errors import MergemillError
        with pytest.raises(MergemillError):
            webui._safe_basename("x.sh", (".docx",), "f.docx")
