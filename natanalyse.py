import os
import re
import pandas as pd
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm


def clean_column_name(name: str) -> str:
    """Flatten Excel's wrapped headers to simple lower-case names."""
    name = re.sub(r"\s+", "_", str(name)).strip("_")
    name = re.sub(r"_*\._*", ".", name)
    return name.lower()


def build_report_style_pdf(systemnr, subset, output_folder, styles):
    """Generate one narrative-style PDF for a given systemnr subset."""

    # Filename
    parts = [systemnr]
    for key in ["stednr", "lokalitetsnr", "sbext"]:
        if key in subset.columns:
            val = str(subset.iloc[0][key]).strip()
            if val:
                parts.append(val)
    nva_name = "NVA_" + "+".join(parts)
    pdf_path = os.path.join(output_folder, f"{nva_name}.pdf")

    elements = []
    wrap8 = ParagraphStyle(name="wrap8", fontSize=8, leading=10)

    # --- Header ---
    elements.append(Paragraph("Naturvidenskabelig analyse", styles["Title"]))
    elements.append(Spacer(1, 12))
    elements.append(Paragraph(f"Systemnr.: {systemnr}", wrap8))
    for key in ["stednr", "lokalitetsnr", "sbext"]:
        val = str(subset.iloc[0][key]).strip() if key in subset.columns else ""
        elements.append(Paragraph(f"{key.capitalize()}: {val}", wrap8))
    elements.append(Spacer(1, 12))

    # --- Analyses ---
    for i, (_, row) in enumerate(subset.iterrows(), start=1):
        elements.append(Paragraph(f"Analyse {i}.", styles["Heading2"]))
        elements.append(Spacer(1, 6))

        # Define field mapping: dataframe col → label
        field_map = {
            "analysekode": "Analysekode",
            "analyse": "Analyse",
            "analyse_år": "Analyseår",
            "resultat_år": "Resultatår",
            "laboratorie_analysenr": "Laboratorienr.",
            "akronym": "Akronym",
            "institution": "Institution",
            "journalnr": "Journalnr.",
            "anlægsnr": "Anlægsnr.",
            "anlaegstype": "Anlægstype",
            "navn": "Navn",
            "rolle": "Rolle",
            "fritekst": "Fritekst"
        }

        for col, label in field_map.items():
            if col in row.index:
                txt = str(row[col]).strip()
                elements.append(Paragraph(f"{label}: {txt}", wrap8))
                elements.append(Spacer(1, 4))

        elements.append(Spacer(1, 12))

    # --- Build PDF ---
    SimpleDocTemplate(
        pdf_path,
        pagesize=landscape(A4),
        leftMargin=1 * cm, rightMargin=1 * cm,
        topMargin=1 * cm, bottomMargin=1 * cm
    ).build(elements)

    print(f"PDF saved: {pdf_path}")


def create_reports_from_combined_excel(excel_file, output_folder, csv_file=None):
    """
    Generate one PDF per systemnr from sheet 'Flet1' of the given Excel file.
    - Cleans column names
    - Merges data from systemnr.1 / nat_analyse_lbnr.1 into their main columns
    - Preserves numbers/text exactly
    - Outputs narrative-style PDFs instead of tables
    - Keeps everything unchanged in the combined CSV
    """

    # ---------- 1. Read and normalize ----------
    df = pd.read_excel(excel_file, sheet_name="Flet1", dtype=str).fillna("")
    df.columns = [clean_column_name(c) for c in df.columns]

    # Merge .1 columns into the main columns when main is empty
    if "systemnr.1" in df.columns and "systemnr" in df.columns:
        df["systemnr"] = df["systemnr"].replace("", pd.NA).fillna(df["systemnr.1"])
        df.drop(columns=["systemnr.1"], inplace=True)

    if "nat_analyse_lbnr.1" in df.columns and "nat_analyse_lbnr" in df.columns:
        df["nat_analyse_lbnr"] = df["nat_analyse_lbnr"].replace("", pd.NA).fillna(df["nat_analyse_lbnr.1"])
        df.drop(columns=["nat_analyse_lbnr.1"], inplace=True)

    if "systemnr" not in df.columns:
        raise ValueError("Excel sheet must contain a column named 'systemnr'")

    # Clean up values: remove trailing ".0", replace embedded newlines with space, strip
    for c in df.columns:
        df[c] = (
            df[c]
            .str.replace(r"\.0$", "", regex=True)
            .str.replace(r"\r?\n", " ", regex=True)
            .str.strip()
        )

    sys_col = "systemnr"

    # ---------- 2. PDF settings ----------
    styles = getSampleStyleSheet()

    all_rows = []

    # ---------- 3. Process each systemnr ----------
    for systemnr, subset in df.groupby(sys_col):
        subset = subset.drop_duplicates()
        all_rows.append(subset)

        build_report_style_pdf(systemnr, subset, output_folder, styles)

    # ---------- 4. Combined CSV ----------
    if csv_file:
        pd.concat(all_rows, ignore_index=True).to_csv(csv_file, index=False)
        print(f"Combined CSV saved: {csv_file}")


if __name__ == "__main__":
    excel_file = r"C:\Users\B419024\Desktop\nat_analyse\samlet_analyser.xlsx"
    output_folder = r"C:\Users\B419024\Desktop\fnf_list_version\natanalyse\output"
    csv_file = r"C:\Users\B419024\Desktop\fnf_list_version\natanalyse\combined_report_new.csv"

    os.makedirs(output_folder, exist_ok=True)
    create_reports_from_combined_excel(excel_file, output_folder, csv_file)
