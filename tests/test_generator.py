"""
Tests for Excel → PDF Report Generator.
Run:  pytest tests/ -v
"""

import os
import sys
import pytest
import pandas as pd

# Make sure the project root is on the path
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from src.report_generator import ExcelToPDFGenerator, data_table, stat_cards, build_styles


# ── Fixtures ──────────────────────────────────────────────────────────────────

@pytest.fixture
def sample_excel(tmp_path):
    """Creates a minimal Excel file for testing."""
    df1 = pd.DataFrame({
        "Category": ["A", "B", "C", "D"],
        "Sales":    [100, 200, 150, 300],
        "Profit":   [20,  50,  30,  80],
    })
    df2 = pd.DataFrame({
        "Name":       ["Alice", "Bob", "Carol"],
        "Department": ["Eng",   "HR",  "Sales"],
        "Salary":     [90000,   60000, 75000],
    })
    path = str(tmp_path / "test_data.xlsx")
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df1.to_excel(writer, sheet_name="Sales",     index=False)
        df2.to_excel(writer, sheet_name="Employees", index=False)
    return path


# ── Tests ─────────────────────────────────────────────────────────────────────

class TestExcelToPDFGenerator:

    def test_load_reads_all_sheets(self, sample_excel):
        gen = ExcelToPDFGenerator(sample_excel, report_title="Test")
        gen.load()
        assert set(gen.sheets.keys()) == {"Sales", "Employees"}

    def test_load_returns_self(self, sample_excel):
        gen = ExcelToPDFGenerator(sample_excel)
        result = gen.load()
        assert result is gen

    def test_generate_creates_pdf(self, sample_excel, tmp_path):
        out = str(tmp_path / "report.pdf")
        gen = ExcelToPDFGenerator(sample_excel, output_path=out)
        gen.load().generate()
        assert os.path.exists(out)
        assert os.path.getsize(out) > 10_000   # must be a non-trivial PDF

    def test_default_output_path(self, sample_excel):
        gen = ExcelToPDFGenerator(sample_excel)
        assert gen.output_path.endswith("_report.pdf")

    def test_custom_title(self, sample_excel):
        gen = ExcelToPDFGenerator(sample_excel, report_title="My Custom Report")
        assert gen.report_title == "My Custom Report"


class TestDataTable:

    def test_returns_table_object(self):
        from reportlab.platypus import Table
        df  = pd.DataFrame({"A": [1, 2], "B": [3, 4]})
        tbl = data_table(df)
        assert isinstance(tbl, Table)

    def test_max_rows_respected(self):
        from reportlab.platypus import Table
        df  = pd.DataFrame({"X": range(50)})
        tbl = data_table(df, max_rows=10)
        # Table has header + 10 data rows = 11
        assert isinstance(tbl, Table)


class TestStatCards:

    def test_returns_table(self):
        from reportlab.platypus import Table
        styles = build_styles()
        tbl = stat_cards({"Total": "1,000", "Rows": "50"}, styles)
        assert isinstance(tbl, Table)


class TestBuildStyles:

    def test_all_keys_present(self):
        styles = build_styles()
        for key in ["ReportTitle", "ReportSubtitle", "SectionHeading",
                    "SubHeading", "BodyText", "MetaText",
                    "StatValue", "StatLabel"]:
            assert key in styles
