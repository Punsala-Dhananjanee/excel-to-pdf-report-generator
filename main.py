"""
Excel → PDF Report Generator
CLI entry point.

Usage:
  python main.py --input data.xlsx
  python main.py --input data.xlsx --output reports/report.pdf --title "Q1 2025 Report"
"""

import argparse
import sys
from src.report_generator import ExcelToPDFGenerator


def parse_args():
    parser = argparse.ArgumentParser(
        description="Convert an Excel file into a formatted PDF report.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python main.py --input sample_data/sales.xlsx
  python main.py --input sample_data/sales.xlsx --title "Sales Report Q1"
  python main.py --input data.xlsx --output output/my_report.pdf
        """
    )
    parser.add_argument("--input",  "-i", required=True,
                        help="Path to the Excel (.xlsx / .xls) file")
    parser.add_argument("--output", "-o", default=None,
                        help="Output PDF path (default: output/<name>_report.pdf)")
    parser.add_argument("--title",  "-t", default="Data Report",
                        help='Report title (default: "Data Report")')
    parser.add_argument("--subtitle", "-s", default=None,
                        help="Report subtitle (optional)")
    return parser.parse_args()


def main():
    args = parse_args()

    print("=" * 50)
    print("  Excel → PDF Report Generator")
    print("=" * 50)
    print(f"  Input  : {args.input}")
    print(f"  Title  : {args.title}")
    print()

    try:
        generator = (
            ExcelToPDFGenerator(
                excel_path=args.input,
                output_path=args.output,
                report_title=args.title,
                report_subtitle=args.subtitle,
            )
            .load()
            .generate()
        )
        print()
        print(f"  ✅  Done!  →  {generator}")
        print("=" * 50)
    except FileNotFoundError:
        print(f"  ❌  Error: file not found → {args.input}")
        sys.exit(1)
    except Exception as exc:
        print(f"  ❌  Unexpected error: {exc}")
        raise


if __name__ == "__main__":
    main()
