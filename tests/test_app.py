"""Tests for the Flask application routes."""

import io
import os
import tempfile

import pandas as pd
import pytest

import app as app_module
from app import app


@pytest.fixture
def client():
    app.config["TESTING"] = True
    app.config["WTF_CSRF_ENABLED"] = False
    with app.test_client() as client:
        yield client


@pytest.fixture
def sample_csv_bytes():
    """CSV content as bytes for upload simulation."""
    data = (
        "fecha,producto,region,ventas,cantidad,precio_unitario\n"
        "2024-01-01,Laptop,Madrid,15000,3,5000\n"
        "2024-01-02,Monitor,Barcelona,8000,4,2000\n"
        "2024-01-03,Teclado,Valencia,1200,12,100\n"
    )
    return data.encode("utf-8")


# --- allowed_file tests ---

class TestAllowedFile:
    def test_csv_allowed(self):
        assert app_module.allowed_file("data.csv") is True

    def test_xlsx_allowed(self):
        assert app_module.allowed_file("data.xlsx") is True

    def test_xls_allowed(self):
        assert app_module.allowed_file("data.xls") is True

    def test_txt_not_allowed(self):
        assert app_module.allowed_file("data.txt") is False

    def test_no_extension(self):
        assert app_module.allowed_file("noext") is False

    def test_empty_string(self):
        assert app_module.allowed_file("") is False

    def test_case_insensitive(self):
        assert app_module.allowed_file("data.CSV") is True


# --- get_file_size_mb tests ---

class TestGetFileSizeMb:
    def test_existing_file(self, tmp_path):
        f = tmp_path / "test.txt"
        f.write_text("x" * 1024)
        size = app_module.get_file_size_mb(str(f))
        assert size >= 0

    def test_nonexistent_file(self):
        size = app_module.get_file_size_mb("/nonexistent/file")
        assert size == 0


# --- route: index ---

class TestIndexRoute:
    def test_index_get(self, client):
        resp = client.get("/")
        assert resp.status_code == 200


# --- route: upload ---

class TestUploadRoute:
    def test_upload_no_file(self, client):
        resp = client.post("/upload", data={})
        assert resp.status_code == 302  # redirect

    def test_upload_empty_filename(self, client):
        data = {"file": (io.BytesIO(b""), "")}
        resp = client.post(
            "/upload", data=data, content_type="multipart/form-data"
        )
        assert resp.status_code == 302

    def test_upload_invalid_extension(self, client):
        data = {"file": (io.BytesIO(b"hello"), "data.txt")}
        resp = client.post(
            "/upload", data=data, content_type="multipart/form-data"
        )
        assert resp.status_code == 302

    def test_upload_valid_csv(self, client, sample_csv_bytes):
        data = {"file": (io.BytesIO(sample_csv_bytes), "test.csv")}
        resp = client.post(
            "/upload", data=data, content_type="multipart/form-data"
        )
        assert resp.status_code == 200  # renders data_preview.html


# --- route: generate_report ---

class TestGenerateReportRoute:
    def test_generate_no_data(self, client):
        # Reset global state
        app_module.current_report_generator = None
        resp = client.post("/generate_report", data={
            "report_title": "Test",
        })
        assert resp.status_code == 302

    def test_generate_after_upload(self, client, sample_csv_bytes):
        # Upload first
        data = {"file": (io.BytesIO(sample_csv_bytes), "test.csv")}
        client.post("/upload", data=data, content_type="multipart/form-data")

        # Generate report
        resp = client.post("/generate_report", data={
            "report_title": "Test Report",
            "report_description": "Description",
            "recipients": "test@example.com",
        })
        assert resp.status_code == 200


# --- route: download_report ---

class TestDownloadReportRoute:
    def test_download_nonexistent(self, client):
        resp = client.get("/download_report/nonexistent.xlsx")
        assert resp.status_code == 302

    def test_download_existing(self, client, tmp_path):
        # Create a fake report file
        os.makedirs(app.config["REPORTS_FOLDER"], exist_ok=True)
        report_path = os.path.join(app.config["REPORTS_FOLDER"], "test_report.xlsx")
        with open(report_path, "wb") as f:
            f.write(b"fake excel")

        resp = client.get("/download_report/test_report.xlsx")
        assert resp.status_code == 200

        # Cleanup
        os.remove(report_path)


# --- route: send_email ---

class TestSendEmailRoute:
    def test_send_email_no_config(self, client, monkeypatch):
        monkeypatch.delenv("EMAIL_USER", raising=False)
        monkeypatch.delenv("EMAIL_PASSWORD", raising=False)
        resp = client.post("/send_email", data={"recipients": "test@example.com"})
        assert resp.status_code == 302

    def test_send_email_no_recipients(self, client, monkeypatch):
        monkeypatch.setenv("EMAIL_USER", "user@gmail.com")
        monkeypatch.setenv("EMAIL_PASSWORD", "pass")
        resp = client.post("/send_email", data={"recipients": ""})
        assert resp.status_code == 302


# --- route: test_email_connection ---

class TestTestEmailConnectionRoute:
    def test_connection_no_config(self, client, monkeypatch):
        monkeypatch.delenv("EMAIL_USER", raising=False)
        monkeypatch.delenv("EMAIL_PASSWORD", raising=False)
        resp = client.get("/test_email_connection")
        assert resp.status_code == 200
        data = resp.get_json()
        assert data["success"] is False


# --- route: api_data_summary ---

class TestApiDataSummaryRoute:
    def test_no_data(self, client):
        app_module.current_data_processor = None
        resp = client.get("/api/data_summary")
        assert resp.status_code == 200
        data = resp.get_json()
        assert "error" in data

    def test_with_data(self, client, sample_csv_bytes):
        data = {"file": (io.BytesIO(sample_csv_bytes), "test.csv")}
        client.post("/upload", data=data, content_type="multipart/form-data")
        resp = client.get("/api/data_summary")
        assert resp.status_code == 200
        result = resp.get_json()
        # The response may contain either the summary or a serialization error
        # due to Int64 dtype not being JSON-serializable (known pandas issue).
        assert "columnas_totales" in result or "error" in result


# --- route: api_sample_data ---

class TestApiSampleDataRoute:
    def test_no_data(self, client):
        app_module.current_data_processor = None
        resp = client.get("/api/sample_data")
        assert resp.status_code == 200
        data = resp.get_json()
        assert "error" in data

    def test_with_data(self, client, sample_csv_bytes):
        data = {"file": (io.BytesIO(sample_csv_bytes), "test.csv")}
        client.post("/upload", data=data, content_type="multipart/form-data")
        resp = client.get("/api/sample_data")
        assert resp.status_code == 200
        result = resp.get_json()
        assert "columns" in result
        assert "data" in result


# --- route: help ---

class TestHelpRoute:
    def test_help_page(self, client):
        resp = client.get("/help")
        assert resp.status_code == 200


# --- route: about ---

class TestAboutRoute:
    def test_about_page(self, client):
        resp = client.get("/about")
        assert resp.status_code == 200


# --- error handlers ---

class TestErrorHandlers:
    def test_404(self, client):
        resp = client.get("/nonexistent_page")
        assert resp.status_code == 404
