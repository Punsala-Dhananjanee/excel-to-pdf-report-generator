"""
Excel → PDF Report Generator
Core module: reads Excel data and generates a formatted PDF report.
"""

import os
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
from datetime import datetime
from io import BytesIO

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    Image, PageBreak, HRFlowable
)
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT


# ──────────────────────────────────────────────
#  Colour palette
# ──────────────────────────────────────────────
PRIMARY   = colors.HexColor("#1A237E")   # deep navy
SECONDARY = colors.HexColor("#3949AB")   # medium blue
ACCENT    = colors.HexColor("#E8EAF6")   # light lavender
SUCCESS   = colors.HexColor("#2E7D32")   # green
WARNING   = colors.HexColor("#F57F17")   # amber
DANGER    = colors.HexColor("#C62828")   # red
LIGHT_GRAY = colors.HexColor("#F5F5F5")
MID_GRAY   = colors.HexColor("#BDBDBD")
DARK_GRAY  = colors.HexColor("#424242")


# ──────────────────────────────────────────────
#  Styles
# ──────────────────────────────────────────────
def build_styles():
    base = getSampleStyleSheet()
    custom = {
        "ReportTitle": ParagraphStyle(
            "ReportTitle", parent=base["Title"],
            fontSize=26, textColor=PRIMARY,
            spaceAfter=6, alignment=TA_CENTER, fontName="Helvetica-Bold"
        ),
        "ReportSubtitle": ParagraphStyle(
            "ReportSubtitle", parent=base["Normal"],
            fontSize=12, textColor=SECONDARY,
            spaceAfter=4, alignment=TA_CENTER, fontName="Helvetica"
        ),
        "SectionHeading": ParagraphStyle(
            "SectionHeading", parent=base["Heading1"],
            fontSize=14, textColor=PRIMARY,
            spaceBefore=14, spaceAfter=6, fontName="Helvetica-Bold"
        ),
        "SubHeading": ParagraphStyle(
            "SubHeading", parent=base["Heading2"],
            fontSize=11, textColor=SECONDARY,
            spaceBefore=8, spaceAfter=4, fontName="Helvetica-Bold"
        ),
        "BodyText": ParagraphStyle(
            "BodyText", parent=base["Normal"],
            fontSize=9, textColor=DARK_GRAY,
            spaceAfter=4, leading=14, fontName="Helvetica"
        ),
        "MetaText": ParagraphStyle(
            "MetaText", parent=base["Normal"],
            fontSize=8, textColor=colors.gray,
            alignment=TA_RIGHT, fontName="Helvetica"
        ),
        "StatValue": ParagraphStyle(
            "StatValue", parent=base["Normal"],
            fontSize=14, textColor=PRIMARY,
            alignment=TA_CENTER, fontName="Helvetica-Bold",
            wordWrap="CJK",
        ),
        "StatLabel": ParagraphStyle(
            "StatLabel", parent=base["Normal"],
            fontSize=8, textColor=colors.gray,
            alignment=TA_CENTER, fontName="Helvetica"
        ),
    }
    return custom


# ──────────────────────────────────────────────
#  Page template (header / footer)
# ──────────────────────────────────────────────
def make_page_template(report_title: str):
    def on_page(canvas, doc):
        canvas.saveState()
        w, h = A4

        # Header bar
        canvas.setFillColor(PRIMARY)
        canvas.rect(0, h - 1.2 * cm, w, 1.2 * cm, fill=True, stroke=False)
        canvas.setFillColor(colors.white)
        canvas.setFont("Helvetica-Bold", 9)
        canvas.drawString(1 * cm, h - 0.85 * cm, report_title)
        canvas.setFont("Helvetica", 8)
        canvas.drawRightString(w - 1 * cm, h - 0.85 * cm,
                               datetime.now().strftime("%B %d, %Y"))

        # Footer bar
        canvas.setFillColor(ACCENT)
        canvas.rect(0, 0, w, 0.9 * cm, fill=True, stroke=False)
        canvas.setFillColor(SECONDARY)
        canvas.setFont("Helvetica", 8)
        canvas.drawString(1 * cm, 0.3 * cm, "Excel → PDF Report Generator")
        canvas.drawCentredString(w / 2, 0.3 * cm,
                                  f"Page {doc.page}")
        canvas.drawRightString(w - 1 * cm, 0.3 * cm,
                               "Confidential")
        canvas.restoreState()

    return on_page


# ──────────────────────────────────────────────
#  Charts
# ──────────────────────────────────────────────
def _fig_to_image(fig, width_cm=15):
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=150, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return Image(buf, width=width_cm * cm,
                 height=width_cm * cm * 0.55)


def make_bar_chart(df: pd.DataFrame, x_col: str, y_col: str,
                   title: str, color: str = "#3949AB"):
    fig, ax = plt.subplots(figsize=(10, 4.5))
    bars = ax.bar(df[x_col].astype(str), df[y_col],
                  color=color, edgecolor="white", linewidth=0.8)
    ax.bar_label(bars, fmt="%.0f", padding=3, fontsize=8,
                 color="#424242")
    ax.set_title(title, fontsize=12, fontweight="bold", color="#1A237E", pad=10)
    ax.set_xlabel(x_col, fontsize=9)
    ax.set_ylabel(y_col, fontsize=9)
    ax.tick_params(axis="x", rotation=30, labelsize=8)
    ax.tick_params(axis="y", labelsize=8)
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(
        lambda v, _: f"{v:,.0f}"))
    ax.spines[["top", "right"]].set_visible(False)
    ax.set_facecolor("#FAFAFA")
    fig.patch.set_facecolor("white")
    fig.tight_layout()
    return _fig_to_image(fig)


def make_line_chart(df: pd.DataFrame, x_col: str, y_cols: list,
                    title: str):
    palette = ["#3949AB", "#E53935", "#43A047", "#FB8C00", "#8E24AA"]
    fig, ax = plt.subplots(figsize=(10, 4.5))
    for i, col in enumerate(y_cols):
        ax.plot(df[x_col].astype(str), df[col],
                marker="o", linewidth=2, markersize=5,
                color=palette[i % len(palette)], label=col)
    ax.set_title(title, fontsize=12, fontweight="bold", color="#1A237E", pad=10)
    ax.legend(fontsize=8)
    ax.tick_params(axis="x", rotation=30, labelsize=8)
    ax.tick_params(axis="y", labelsize=8)
    ax.spines[["top", "right"]].set_visible(False)
    ax.set_facecolor("#FAFAFA")
    fig.patch.set_facecolor("white")
    fig.tight_layout()
    return _fig_to_image(fig)


def make_pie_chart(labels, values, title: str):
    palette = ["#3949AB", "#E53935", "#43A047", "#FB8C00",
               "#8E24AA", "#00ACC1", "#F4511E"]
    fig, ax = plt.subplots(figsize=(7, 5))
    wedges, texts, autotexts = ax.pie(
        values, labels=labels, autopct="%1.1f%%",
        colors=palette[:len(labels)],
        startangle=140, pctdistance=0.82,
        wedgeprops=dict(width=0.6, edgecolor="white"))
    for t in autotexts:
        t.set_fontsize(8)
    ax.set_title(title, fontsize=12, fontweight="bold",
                 color="#1A237E", pad=10)
    fig.patch.set_facecolor("white")
    fig.tight_layout()
    return _fig_to_image(fig, width_cm=12)


# ──────────────────────────────────────────────
#  Summary stat cards  (rendered as a Table row)
# ──────────────────────────────────────────────
def stat_cards(stats: dict, styles: dict):
    """Returns a Table that looks like KPI cards."""
    card_data = []
    for label, value in stats.items():
        val_para  = Paragraph(str(value), styles["StatValue"])
        lbl_para  = Paragraph(label,      styles["StatLabel"])
        card_data.append([val_para, lbl_para])

    # Transpose: each stat is one column
    n = len(stats)
    row_vals   = [card_data[i][0] for i in range(n)]
    row_labels = [card_data[i][1] for i in range(n)]

    usable_width = A4[0] - 3 * cm   # subtract left + right margins
    col_w = usable_width / n
    tbl = Table([row_vals, row_labels],
                colWidths=[col_w] * n)
    tbl.setStyle(TableStyle([
        ("BACKGROUND",  (0, 0), (-1, -1), ACCENT),
        ("ROUNDEDCORNERS", [6]),
        ("BOX",         (0, 0), (-1, -1), 0.5, MID_GRAY),
        ("INNERGRID",   (0, 0), (-1, -1), 0.3, MID_GRAY),
        ("VALIGN",      (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING",  (0, 0), (-1, -1), 10),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
    ]))
    return tbl


# ──────────────────────────────────────────────
#  Data table
# ──────────────────────────────────────────────
def data_table(df: pd.DataFrame, max_rows: int = 20):
    df_show = df.head(max_rows)
    headers = list(df_show.columns)
    rows = [headers] + df_show.astype(str).values.tolist()

    col_count = len(headers)
    col_width  = (A4[0] - 2 * cm) / col_count

    tbl = Table(rows, colWidths=[col_width] * col_count, repeatRows=1)
    style = TableStyle([
        # Header
        ("BACKGROUND",    (0, 0), (-1, 0), PRIMARY),
        ("TEXTCOLOR",     (0, 0), (-1, 0), colors.white),
        ("FONTNAME",      (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE",      (0, 0), (-1, 0), 8),
        ("ALIGN",         (0, 0), (-1, 0), "CENTER"),
        # Body
        ("FONTNAME",      (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE",      (0, 1), (-1, -1), 7.5),
        ("ALIGN",         (0, 1), (-1, -1), "CENTER"),
        ("TOPPADDING",    (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("GRID",          (0, 0), (-1, -1), 0.4, MID_GRAY),
        ("VALIGN",        (0, 0), (-1, -1), "MIDDLE"),
    ])
    # Alternate row shading
    for i in range(1, len(rows)):
        bg = LIGHT_GRAY if i % 2 == 0 else colors.white
        style.add("BACKGROUND", (0, i), (-1, i), bg)

    tbl.setStyle(style)
    return tbl


# ──────────────────────────────────────────────
#  Main generator class
# ──────────────────────────────────────────────
class ExcelToPDFGenerator:
    def __init__(self, excel_path: str, output_path: str = None,
                 report_title: str = "Data Report",
                 report_subtitle: str = None):
        self.excel_path    = excel_path
        self.report_title  = report_title
        self.report_subtitle = report_subtitle or \
            f"Generated on {datetime.now().strftime('%B %d, %Y at %H:%M')}"
        self.output_path   = output_path or self._default_output()
        self.styles        = build_styles()
        self.sheets: dict[str, pd.DataFrame] = {}

    def _default_output(self):
        base = os.path.splitext(os.path.basename(self.excel_path))[0]
        return os.path.join("output", f"{base}_report.pdf")

    # ── Load ──────────────────────────────────
    def load(self):
        xl = pd.ExcelFile(self.excel_path)
        for sheet in xl.sheet_names:
            df = xl.parse(sheet)
            df.columns = [str(c).strip() for c in df.columns]
            self.sheets[sheet] = df
        print(f"[✓] Loaded {len(self.sheets)} sheet(s): "
              f"{', '.join(self.sheets.keys())}")
        return self

    # ── Helpers ───────────────────────────────
    def _heading(self, text):
        return Paragraph(text, self.styles["SectionHeading"])

    def _sub(self, text):
        return Paragraph(text, self.styles["SubHeading"])

    def _body(self, text):
        return Paragraph(text, self.styles["BodyText"])

    def _hr(self):
        return HRFlowable(width="100%", thickness=0.5,
                          color=MID_GRAY, spaceAfter=6)

    # ── Cover page ────────────────────────────
    def _cover(self):
        s = self.styles
        story = []
        story.append(Spacer(1, 3 * cm))
        story.append(Paragraph(self.report_title,   s["ReportTitle"]))
        story.append(Spacer(1, 0.3 * cm))
        story.append(Paragraph(self.report_subtitle, s["ReportSubtitle"]))
        story.append(Spacer(1, 0.5 * cm))
        story.append(HRFlowable(width="60%", thickness=2,
                                color=SECONDARY,
                                hAlign="CENTER", spaceAfter=12))
        story.append(Spacer(1, 0.5 * cm))

        meta = [
            ["Source file", os.path.basename(self.excel_path)],
            ["Sheets",      str(len(self.sheets))],
            ["Generated",   datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ]
        meta_tbl = Table(meta, colWidths=[4 * cm, 10 * cm])
        meta_tbl.setStyle(TableStyle([
            ("FONTNAME",  (0, 0), (0, -1), "Helvetica-Bold"),
            ("FONTNAME",  (1, 0), (1, -1), "Helvetica"),
            ("FONTSIZE",  (0, 0), (-1, -1), 9),
            ("TEXTCOLOR", (0, 0), (0, -1), PRIMARY),
            ("TEXTCOLOR", (1, 0), (1, -1), DARK_GRAY),
            ("TOPPADDING",    (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("ALIGN",     (0, 0), (-1, -1), "LEFT"),
        ]))
        story.append(meta_tbl)
        story.append(PageBreak())
        return story

    # ── Per-sheet section ─────────────────────
    def _sheet_section(self, name: str, df: pd.DataFrame):
        s   = self.styles
        story = []
        story.append(self._heading(f"Sheet: {name}"))
        story.append(self._hr())

        # ── KPI cards
        num_cols = df.select_dtypes("number").columns.tolist()
        if num_cols:
            kpis = {}
            for col in num_cols[:4]:
                total = df[col].sum()
                kpis[f"Total {col}"] = (
                    f"{total:,.0f}" if total >= 1 else f"{total:,.2f}"
                )
            kpis["Rows"] = f"{len(df):,}"
            story.append(self._sub("Key Metrics"))
            story.append(stat_cards(kpis, s))
            story.append(Spacer(1, 0.4 * cm))

        # ── Data summary
        story.append(self._sub("Data Summary"))
        story.append(self._body(
            f"This sheet contains <b>{len(df):,} rows</b> and "
            f"<b>{len(df.columns)} columns</b>: "
            f"{', '.join(df.columns[:8])}{'…' if len(df.columns) > 8 else ''}."
        ))
        story.append(Spacer(1, 0.3 * cm))

        # ── Data table
        story.append(self._sub("Data Table (first 20 rows)"))
        story.append(data_table(df))
        story.append(Spacer(1, 0.5 * cm))

        # ── Charts
        if num_cols and len(df) >= 2:
            story.append(self._sub("Visual Analysis"))

            # Detect a categorical column for grouping
            cat_cols = df.select_dtypes(
                include=["object", "category"]).columns.tolist()

            if cat_cols and num_cols:
                x_col = cat_cols[0]
                y_col = num_cols[0]
                grp   = df.groupby(x_col)[y_col].sum().reset_index()
                if len(grp) <= 20:
                    story.append(make_bar_chart(
                        grp, x_col, y_col,
                        f"{y_col} by {x_col}"))
                    story.append(Spacer(1, 0.4 * cm))

                    if len(grp) <= 8:
                        story.append(make_pie_chart(
                            grp[x_col].tolist(),
                            grp[y_col].tolist(),
                            f"{y_col} Distribution by {x_col}"))
                        story.append(Spacer(1, 0.4 * cm))

            # Line chart if ≥ 2 numeric columns
            if len(num_cols) >= 2:
                story.append(make_line_chart(
                    df.head(30),
                    df.columns[0],
                    num_cols[:3],
                    f"Trend: {', '.join(num_cols[:3])}"))

        story.append(PageBreak())
        return story

    # ── Build PDF ─────────────────────────────
    def generate(self):
        os.makedirs(os.path.dirname(self.output_path) or ".", exist_ok=True)

        doc = SimpleDocTemplate(
            self.output_path,
            pagesize=A4,
            leftMargin=1.5 * cm, rightMargin=1.5 * cm,
            topMargin=2 * cm,    bottomMargin=1.5 * cm,
        )

        on_page = make_page_template(self.report_title)
        story   = self._cover()

        for name, df in self.sheets.items():
            story += self._sheet_section(name, df)

        doc.build(story,
                  onFirstPage=on_page,
                  onLaterPages=on_page)

        print(f"[✓] PDF saved → {self.output_path}")
        return self.output_path
