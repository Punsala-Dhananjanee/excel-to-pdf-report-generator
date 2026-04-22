# 📊 Excel → PDF Report Generator

Convert any Excel file into a beautifully formatted, multi-page PDF report — complete with KPI cards, data tables, bar charts, pie charts, and line charts — all with zero manual formatting.

---

## ✨ Features

| Feature | Detail |
|---|---|
| 📋 Multi-sheet support | Each Excel sheet becomes its own section |
| 📊 Auto charts | Bar, line, and pie charts generated from your data |
| 🔢 KPI cards | Summary stat cards at the top of each section |
| 🎨 Branded layout | Header/footer on every page, colour theme |
| 🖥️ CLI interface | Run from the terminal with a single command |
| ✅ Unit tests | pytest-based test suite included |

---

## 🗂️ Project Structure

```
excel-to-pdf-report-generator/
│
├── main.py                        # CLI entry point
├── requirements.txt               # Python dependencies
├── README.md                      # This file
│
├── src/
│   └── report_generator.py        # Core library
│
├── sample_data/
│   ├── create_sample.py           # Script to generate test Excel data
│   └── sample_data.xlsx           # Generated sample (after running above)
│
├── tests/
│   └── test_generator.py          # pytest unit tests
│
└── output/                        # Generated PDFs land here
```

---

## 🚀 Quick Start

### 1. Clone the repository
```bash
git clone https://github.com/Punsala-Dhananjanee/excel-to-pdf-report-generator.git
cd excel-to-pdf-report-generator
```

### 2. Create a virtual environment
```bash
python -m venv venv
source venv/bin/activate        # Mac / Linux
venv\Scripts\activate           # Windows
```

### 3. Install dependencies
```bash
pip install -r requirements.txt
```

### 4. Generate sample data (optional)
```bash
python sample_data/create_sample.py
```

### 5. Run the generator
```bash
python main.py --input sample_data/sample_data.xlsx --title "My Report"
```

Your PDF will be saved to `output/sample_data_report.pdf`.

---

## 🖥️ CLI Usage

```
python main.py [OPTIONS]

Options:
  -i / --input      Path to Excel file           (required)
  -o / --output     Output PDF path              (optional)
  -t / --title      Report title                 (default: "Data Report")
  -s / --subtitle   Report subtitle              (optional)
```

### Examples

```bash
# Minimal
python main.py --input data.xlsx

# Full options
python main.py \
  --input  sample_data/sample_data.xlsx \
  --output output/q1_report.pdf \
  --title  "Q1 2025 Sales Report" \
  --subtitle "Prepared by the Analytics Team"
```

---

## 🐍 Python API

```python
from src.report_generator import ExcelToPDFGenerator

pdf_path = (
    ExcelToPDFGenerator(
        excel_path="data.xlsx",
        output_path="output/report.pdf",
        report_title="Q1 2025 Report",
        report_subtitle="Analytics Team",
    )
    .load()       # reads all sheets
    .generate()   # builds PDF, returns output path
)

print(f"Saved to: {pdf_path}")
```

---

## ✅ Running Tests

```bash
pytest tests/ -v
```

---

## 🔧 How It Works

```
Excel File (.xlsx)
      │
      ▼
  pandas reads each sheet
      │
      ▼
  Auto-detect numeric & categorical columns
      │
      ├──► KPI summary cards (ReportLab Table)
      ├──► Data table (first 20 rows)
      └──► Charts (matplotlib → BytesIO → ReportLab Image)
            ├── Bar chart   (categorical × numeric)
            ├── Pie chart   (proportion breakdown)
            └── Line chart  (multi-series trend)
      │
      ▼
  ReportLab assembles pages
  (header/footer on every page via onPage callback)
      │
      ▼
  PDF saved to output/
```

---

## 📦 Dependencies

| Package | Purpose |
|---|---|
| `pandas` | Read and process Excel data |
| `openpyxl` | Excel engine for pandas |
| `reportlab` | PDF creation |
| `matplotlib` | Chart generation |
| `pytest` | Testing |

---

## 📄 License

MIT — free for personal and commercial use.
