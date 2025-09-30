import os
import pandas as pd
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import cm


def excel_to_pdf_text(excel_file, output_folder):
    """
    Skaber én PDF pr. systemnr i tekstformat (ikke tabel):
      • Genstand_lbnr, anlaeg_lbnr og anlaegstype beholdes i data, men skjules i PDF
      • Hvis samme genstandsnr findes flere gange pr. systemnr → kun én gang
      • INST → Akronym
      • nummerserie 1/0 → Ja/Nej
      • Filnavn + PDF‐titel: Genstand-<systemnr>-<stednr>-<lokalitetsnr>-<sbext>.pdf (udelader tomme felter)
      • Samlet CSV med alle kolonner til intern dokumentation
    """

    # ----- 1. Læs Excel som tekst -----
    df = pd.read_excel(excel_file, dtype=str).fillna("")

    # Case-insensitive kolonnenavne
    lower_cols = {c.lower(): c for c in df.columns}

    # Kontroller at systemnr findes
    if "systemnr" not in lower_cols:
        raise ValueError("Excel skal indeholde kolonnen 'systemnr' (case-insensitive)")
    sys_col = lower_cols["systemnr"]

    # Rename INST → Akronym (case-insensitive)
    if "inst" in lower_cols:
        df.rename(columns={lower_cols["inst"]: "Akronym"}, inplace=True)
        lower_cols = {c.lower(): c for c in df.columns}

    # ----- 2. Rens og recode celler -----
    for c in df.columns:
        df[c] = (
            df[c]
            .str.replace(r"\.0$", "", regex=True)    # Fjern trailing .0
            .str.replace(r"\r?\n", " ", regex=True)  # Fjern linjeskift
            .str.strip()
        )

    # Recode nummerserie
    if "nummerserie" in lower_cols:
        ncol = lower_cols["nummerserie"]
        df[ncol] = df[ncol].replace({"1": "Ja", "0": "Nej"})

    # ----- 3. Kolonner der kun skal skjules i PDF -----
    hide_cols = []
    for c in ["genstand_lbnr", "anlaeg_lbnr", "anlaegstype"]:
        if c in lower_cols:
            hide_cols.append(lower_cols[c])

    # ----- 4. PDF-indstillinger -----
    page_size = landscape(A4)
    styles = getSampleStyleSheet()
    normal_style = ParagraphStyle(name="Normal", fontSize=9, leading=11)
    bold_style = ParagraphStyle(name="Bold", parent=normal_style, spaceAfter=4)

    # ----- 5. Opret én PDF pr. systemnr -----
    all_rows = []  # til samlet CSV
    for systemnr, subset in df.groupby(df[sys_col].astype(str)):
        # Deduplikér pr. systemnr + genstandsnr hvis kolonnen findes
        if "genstandsnr" in lower_cols:
            subset = subset.sort_values(by=lower_cols["genstandsnr"] or [])
            subset = subset.drop_duplicates(subset=[lower_cols["genstandsnr"]])
        else:
            subset = subset.drop_duplicates()

        all_rows.append(subset)

        # Skjul interne kolonner kun i PDF
        subset_for_pdf = subset.drop(columns=hide_cols, errors="ignore")

        # Byg filnavn + titel
        parts = ["Genstand", systemnr]
        for key in ["stednr", "lokalitetsnr", "sbext"]:
            if key in lower_cols:
                val = str(subset.iloc[0][lower_cols[key]]).strip()
                if val:
                    parts.append(val)
        title_text = "-".join(parts)
        filename = title_text + ".pdf"

        elements = [
            Paragraph("Genstande", styles["Title"]),
            Spacer(1, 12)
        ]

        # ---- Tilføj hver genstand ----
        for i, (_, row) in enumerate(subset_for_pdf.iterrows(), start=1):
            elements.append(Paragraph(f"<b>Genstand {i}:</b>", normal_style))
            elements.append(Spacer(1, 6))
            for col in subset_for_pdf.columns:
                val = str(row[col]).strip()
                if val:
                    elements.append(Paragraph(f"<b>{col}:</b> {val}", normal_style))
                else:
                    elements.append(Paragraph(f"<b>{col}:</b>", normal_style))
            elements.append(Spacer(1, 12))

        # ---- Byg PDF ----
        pdf_path = os.path.join(output_folder, filename)
        doc = SimpleDocTemplate(
            pdf_path,
            pagesize=page_size,
            leftMargin=1 * cm,
            rightMargin=1 * cm,
            topMargin=1 * cm,
            bottomMargin=1 * cm
        )
        doc.build(elements)
        print(f"PDF gemt: {pdf_path}")

    # ----- 6. Samlet CSV til intern dokumentation -----
    all_rows_df = pd.concat(all_rows, ignore_index=True)
    csv_path = os.path.join(output_folder, "Samlet_genstand_rapport.csv")
    all_rows_df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"Samlet CSV gemt: {csv_path}")


if __name__ == "__main__":
    excel_file = r"C:\Users\B419024\Desktop\fnf_list_version\Genstand_+_anlæg.xlsx"
    output_folder = r"C:\Users\B419024\Desktop\fnf_list_version\genstande"

    os.makedirs(output_folder, exist_ok=True)
    excel_to_pdf_text(excel_file, output_folder)
