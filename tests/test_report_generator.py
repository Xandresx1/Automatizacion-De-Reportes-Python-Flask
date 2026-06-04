"""Tests for the ReportGenerator module."""

import os
import tempfile

import numpy as np
import pandas as pd
import pytest

from report_generator import ReportGenerator


@pytest.fixture
def generator():
    return ReportGenerator()


@pytest.fixture
def sample_df():
    return pd.DataFrame({
        "fecha": pd.to_datetime(["2024-01-01", "2024-01-02", "2024-01-03"]),
        "producto": ["Laptop", "Monitor", "Teclado"],
        "region": ["Madrid", "Barcelona", "Valencia"],
        "ventas": [15000, 8000, 1200],
        "cantidad": [3, 4, 12],
    })


@pytest.fixture
def numeric_only_df():
    return pd.DataFrame({
        "ventas": [100, 200, 300, 400, 500],
        "cantidad": [1, 2, 3, 4, 5],
        "precio": [50.0, 75.0, 100.0, 125.0, 150.0],
    })


@pytest.fixture
def generator_with_data(generator, sample_df):
    generator.set_data(sample_df)
    generator.set_report_info("Test Report", "A test", ["test@example.com"])
    return generator


# --- set_data tests ---

class TestSetData:
    def test_set_data(self, generator, sample_df):
        generator.set_data(sample_df)
        assert generator.data is not None
        assert len(generator.data) == 3

    def test_set_data_is_copy(self, generator, sample_df):
        generator.set_data(sample_df)
        sample_df.drop(sample_df.index, inplace=True)
        assert len(generator.data) == 3


# --- set_report_info tests ---

class TestSetReportInfo:
    def test_set_info(self, generator, sample_df):
        generator.set_data(sample_df)
        generator.set_report_info("My Report", "Description", ["a@b.com"])
        assert generator.report_info["title"] == "My Report"
        assert generator.report_info["description"] == "Description"
        assert "a@b.com" in generator.report_info["recipients"]

    def test_set_info_defaults(self, generator, sample_df):
        generator.set_data(sample_df)
        generator.set_report_info("Title")
        assert generator.report_info["description"] == ""
        assert generator.report_info["recipients"] == []

    def test_set_info_data_rows(self, generator, sample_df):
        generator.set_data(sample_df)
        generator.set_report_info("Title")
        assert generator.report_info["data_rows"] == 3

    def test_set_info_no_data(self, generator):
        generator.set_report_info("Title")
        assert generator.report_info["data_rows"] == 0


# --- generate_excel_report tests ---

class TestGenerateExcelReport:
    def test_no_data(self, generator, tmp_path):
        success, message = generator.generate_excel_report(str(tmp_path / "out.xlsx"))
        assert success is False
        assert "No hay datos" in message

    def test_empty_data(self, generator, tmp_path):
        generator.data = pd.DataFrame()
        success, message = generator.generate_excel_report(str(tmp_path / "out.xlsx"))
        assert success is False

    def test_generate_success(self, generator_with_data, tmp_path):
        path = str(tmp_path / "report.xlsx")
        success, message = generator_with_data.generate_excel_report(path)
        assert success is True
        assert os.path.exists(path)

    def test_generated_file_has_content(self, generator_with_data, tmp_path):
        path = str(tmp_path / "report.xlsx")
        generator_with_data.generate_excel_report(path)
        assert os.path.getsize(path) > 0


# --- _get_numeric_columns tests ---

class TestGetNumericColumns:
    def test_with_numeric(self, generator, sample_df):
        generator.set_data(sample_df)
        cols = generator._get_numeric_columns()
        assert "ventas" in cols
        assert "cantidad" in cols

    def test_no_numeric(self, generator):
        df = pd.DataFrame({"name": ["A", "B"], "city": ["X", "Y"]})
        generator.set_data(df)
        cols = generator._get_numeric_columns()
        assert len(cols) == 0


# --- _get_categorical_columns tests ---

class TestGetCategoricalColumns:
    def test_with_categorical(self, generator, sample_df):
        generator.set_data(sample_df)
        cols = generator._get_categorical_columns()
        assert "producto" in cols
        assert "region" in cols

    def test_no_categorical(self, generator, numeric_only_df):
        generator.set_data(numeric_only_df)
        cols = generator._get_categorical_columns()
        assert len(cols) == 0


# --- _get_date_columns tests ---

class TestGetDateColumns:
    def test_with_dates(self, generator, sample_df):
        generator.set_data(sample_df)
        cols = generator._get_date_columns()
        assert "fecha" in cols

    def test_no_dates(self, generator, numeric_only_df):
        generator.set_data(numeric_only_df)
        cols = generator._get_date_columns()
        assert len(cols) == 0


# --- _prepare_chart_data tests ---

class TestPrepareChartData:
    def test_numeric_column(self, generator, sample_df):
        generator.set_data(sample_df)
        result = generator._prepare_chart_data("ventas")
        assert result is not None
        assert "Cantidad" in result.columns

    def test_non_numeric_column(self, generator, sample_df):
        generator.set_data(sample_df)
        result = generator._prepare_chart_data("producto")
        assert result is None


# --- _prepare_pie_chart_data tests ---

class TestPreparePieChartData:
    def test_basic(self, generator, sample_df):
        generator.set_data(sample_df)
        result = generator._prepare_pie_chart_data("region", "ventas")
        assert result is not None
        assert len(result) <= 10
        assert "Categoría" in result.columns

    def test_limits_to_10(self, generator):
        df = pd.DataFrame({
            "cat": [f"Category_{i}" for i in range(20)],
            "val": range(20),
        })
        generator.set_data(df)
        result = generator._prepare_pie_chart_data("cat", "val")
        assert len(result) <= 10


# --- _prepare_line_chart_data tests ---

class TestPrepareLineChartData:
    def test_basic(self, generator, sample_df):
        generator.set_data(sample_df)
        result = generator._prepare_line_chart_data("fecha", "ventas")
        assert result is not None
        assert "Fecha" in result.columns
        assert "Total" in result.columns

    def test_sorted_by_date(self, generator):
        df = pd.DataFrame({
            "fecha": pd.to_datetime(["2024-01-03", "2024-01-01", "2024-01-02"]),
            "val": [30, 10, 20],
        })
        generator.set_data(df)
        result = generator._prepare_line_chart_data("fecha", "val")
        dates = result["Fecha"].tolist()
        assert dates == sorted(dates)


# --- generate_charts_images tests ---

class TestGenerateChartsImages:
    def test_no_data(self, generator):
        result = generator.generate_charts_images()
        assert result == []

    def test_empty_data(self, generator):
        generator.data = pd.DataFrame()
        result = generator.generate_charts_images()
        assert result == []

    def test_with_numeric_data(self, generator, sample_df):
        generator.set_data(sample_df)
        charts = generator.generate_charts_images()
        assert len(charts) >= 1
        for chart in charts:
            assert "title" in chart
            assert "type" in chart
            assert "image" in chart

    def test_histogram_generated(self, generator, sample_df):
        generator.set_data(sample_df)
        charts = generator.generate_charts_images()
        types = [c["type"] for c in charts]
        assert "histogram" in types

    def test_correlation_with_multiple_numeric(self, generator, numeric_only_df):
        generator.set_data(numeric_only_df)
        charts = generator.generate_charts_images()
        types = [c["type"] for c in charts]
        assert "heatmap" in types


# --- get_report_summary tests ---

class TestGetReportSummary:
    def test_default_summary(self, generator):
        summary = generator.get_report_summary()
        assert summary["title"] == "Reporte Automático"
        assert summary["charts_created"] == 0

    def test_summary_after_setup(self, generator_with_data):
        summary = generator_with_data.get_report_summary()
        assert summary["title"] == "Test Report"
        assert summary["data_rows"] == 3

    def test_summary_charts_count(self, generator_with_data, tmp_path):
        path = str(tmp_path / "report.xlsx")
        generator_with_data.generate_excel_report(path)
        summary = generator_with_data.get_report_summary()
        assert isinstance(summary["charts_created"], int)
        assert isinstance(summary["charts_list"], list)


# --- _create_summary_sheet tests ---

class TestCreateSummarySheet:
    def test_creates_sheet(self, generator_with_data, tmp_path):
        """Verify the summary sheet exists in the generated Excel file."""
        path = str(tmp_path / "report.xlsx")
        generator_with_data.generate_excel_report(path)
        from openpyxl import load_workbook
        wb = load_workbook(path)
        assert "Resumen Ejecutivo" in wb.sheetnames


# --- _create_data_sheet tests ---

class TestCreateDataSheet:
    def test_data_sheet_exists(self, generator_with_data, tmp_path):
        path = str(tmp_path / "report.xlsx")
        generator_with_data.generate_excel_report(path)
        from openpyxl import load_workbook
        wb = load_workbook(path)
        assert "Datos" in wb.sheetnames

    def test_data_sheet_has_rows(self, generator_with_data, tmp_path):
        path = str(tmp_path / "report.xlsx")
        generator_with_data.generate_excel_report(path)
        from openpyxl import load_workbook
        wb = load_workbook(path)
        ws = wb["Datos"]
        assert ws.max_row >= 2  # header + at least 1 data row


# --- _create_analysis_sheet tests ---

class TestCreateAnalysisSheet:
    def test_analysis_sheet_exists(self, generator_with_data, tmp_path):
        path = str(tmp_path / "report.xlsx")
        generator_with_data.generate_excel_report(path)
        from openpyxl import load_workbook
        wb = load_workbook(path)
        assert "Análisis" in wb.sheetnames
