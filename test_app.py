import io

import openpyxl
import pytest

from app import app


@pytest.fixture
def client():
    app.config["TESTING"] = True
    with app.test_client() as c:
        yield c


def _make_xlsx_bytes(builder):
    wb = openpyxl.Workbook()
    ws = wb.active
    builder(ws)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def test_index_returns_service_info(client):
    resp = client.get("/")
    assert resp.status_code == 200
    data = resp.get_json()
    assert "Spreadsheet Risk Linter API" in data["service"]


def test_lint_requires_file(client):
    resp = client.post("/lint", data={})
    assert resp.status_code == 400
    assert "No file uploaded" in resp.get_json()["error"]


def test_lint_rejects_non_xlsx(client):
    data = {"file": (io.BytesIO(b"not a spreadsheet"), "notes.txt")}
    resp = client.post("/lint", data=data, content_type="multipart/form-data")
    assert resp.status_code == 400
    assert "Only .xlsx" in resp.get_json()["error"]


def test_lint_clean_workbook_returns_no_findings(client):
    def build(ws):
        for row in range(1, 6):
            ws[f"A{row}"] = row
            ws[f"B{row}"] = f"=A{row}*2"

    buf = _make_xlsx_bytes(build)
    data = {"file": (buf, "clean.xlsx")}
    resp = client.post("/lint", data=data, content_type="multipart/form-data")
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["count"] == 0
    assert body["findings"] == []


def test_lint_flags_circular_reference(client):
    def build(ws):
        ws["A1"] = "=B1+1"
        ws["B1"] = "=A1+1"

    buf = _make_xlsx_bytes(build)
    data = {"file": (buf, "circular.xlsx")}
    resp = client.post("/lint", data=data, content_type="multipart/form-data")
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["count"] >= 1
    assert any(f["kind"] == "circular_reference" for f in body["findings"])


def test_lint_handles_corrupt_file_gracefully(client):
    data = {"file": (io.BytesIO(b"this is not a real xlsx file"), "broken.xlsx")}
    resp = client.post("/lint", data=data, content_type="multipart/form-data")
    assert resp.status_code == 422
    assert "error" in resp.get_json()
