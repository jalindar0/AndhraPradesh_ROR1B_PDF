#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Village-wise PDFs, unique KhataNo per village.
Prepares combined Aadhar|Mobile column, prefers sheet District/Mandal/Village values,
and constrains oversized cells with KeepInFrame to avoid LayoutError.
"""
import os
import re
from datetime import datetime
import pandas as pd
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, KeepInFrame
)
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# ================= CONFIG =================
INPUT_ROOT = r"D:\Shivam\APradesh\dist"
OUTPUT_ROOT = r"D:\Shivam\APradesh\pdfout"
FONT_PATH = r"D:\Shivam\APradesh\NotoSansTelugu-VariableFont_wdth,wght.ttf"

SURVEY_COL = "KhataNo"

COLUMNS = [
    "DistrictName",
    "MandalName",
    "VillageName",
    "KhataNo",
    "PattadarName",
    "PattadarRelationName",
    "LandParcelNumber",
    "oldSurveyNumber",
    "UniqueLandParcelId",
    "LandNature",
    "SubLandNature",
    "LandClassification",
    "SubLandClassification",
    "LandParcelTotalExtent",
    "ModeofAcquisition",
    "AadharNumber and MobileNumber",
]

DROP_COLS = {"dispute_survey_no", "tax", "Rec_status", "Remarks"}

# ================= UTIL =================
def safe_filename(s):
    s = str(s).strip()
    s = re.sub(r'[\t\n\r]', '', s)
    s = re.sub(r'[<>:"/\\|?*]', '_', s)
    return s

def safe_folder(s):
    return "".join(c for c in str(s) if c not in r'\/:*?"<>|').strip()

# ================= TRANSLATION DICT =================
TELUGU_TO_EN = {
    "పుంజ": "Dry land",
    "తరంకట్టిన గయ్యాళ్ళు": "Assessed waste lands",
    "నంజ": "Wet land",
    "డి పట్టా": "Assigned land",
    "అనువంశికము": "Hereditary",
    "పట్టాదారు": "Registered landowner",
}

# ================= SETUP =================
pdfmetrics.registerFont(TTFont("Telugu", FONT_PATH))

title_style = ParagraphStyle("title", fontName="Telugu", fontSize=13, leading=15, alignment=1)
header_style = ParagraphStyle("header", fontName="Telugu", fontSize=9, leading=11, alignment=1)
cell_style = ParagraphStyle("cell", fontName="Telugu", fontSize=8, leading=10)
nowrap_style = ParagraphStyle("nowrap", fontName="Telugu", fontSize=8, leading=10, wordWrap='CJK')
footer_style = ParagraphStyle("footer", fontName="Telugu", fontSize=8, leading=10, alignment=1)

# === Updated weights as requested ===
COLUMN_WEIGHTS = {
    "DistrictName": 2.0,
    "MandalName": 1.9,
    "VillageName": 1.8,
    "PattadarName": 2.0,
    "PattadarRelationName": 2.4,
    "KhataNo": 0.9,
    "LandParcelNumber": 1.0,
    "oldSurveyNumber": 1.0,
    "UniqueLandParcelId": 1.0,
    "LandNature": 2.0,
    "SubLandNature": 1.5,
    "LandClassification": 1.8,
    "SubLandClassification": 1.6,
    "LandParcelTotalExtent": 1.6,
    "ModeofAcquisition": 1.6,
    "AadharNumber and MobileNumber": 2.0,
}
DEFAULT_WEIGHT = 1.0

HEADER_ALIAS = {
    "DistrictName": "DistrictName",
    "MandalName": "MandalName",
    "VillageName": "VillageName",
}

# ================= PROCESS =================
for root, _, files in os.walk(INPUT_ROOT):
    for fname in files:
        if not fname.lower().endswith(".xlsx"):
            continue

        path = os.path.join(root, fname)
        df = pd.read_excel(path)
        df = df[[c for c in df.columns if c not in DROP_COLS]]
        df = df.fillna("")

        if SURVEY_COL not in df.columns:
            continue

        # If combined column missing, create from AadharNumber and MobileNumber
        if "AadharNumber and MobileNumber" not in df.columns:
            a = df.get("AadharNumber", "").astype(str).fillna("").str.strip()
            m = df.get("MobileNumber", "").astype(str).fillna("").str.strip()
            combined = []
            for ai, mi in zip(a, m):
                ai = ai if ai not in ("None", "nan", "") else ""
                mi = mi if mi not in ("None", "nan", "") else ""
                if ai and mi:
                    combined.append(f"{ai} | {mi}")
                else:
                    combined.append(ai or mi or "")
            df["AadharNumber and MobileNumber"] = combined

        # path-derived fallback values (if sheet missing)
        rel_parts = os.path.relpath(root, INPUT_ROOT).split(os.sep)
        fallback_district = rel_parts[0] if len(rel_parts) > 0 else ""
        fallback_mandal = rel_parts[1] if len(rel_parts) > 1 else ""
        fallback_village = os.path.splitext(fname)[0]

        # ensure required columns exist (do NOT overwrite existing)
        for col in COLUMNS:
            if col not in df.columns:
                df[col] = ""

        # Build display_columns in requested order
        display_columns = [col for col in COLUMNS if col in df.columns]

        # Ensure VillageName present for consistent grouping (fallback if empty)
        if "VillageName" not in df.columns or df["VillageName"].astype(str).str.strip().eq("").all():
            df["VillageName"] = fallback_village

        # group by (VillageName, KhataNo)
        group_cols = ["VillageName", SURVEY_COL]
        for (village_key, khata_key), g in df.groupby(group_cols, sort=False):
            # choose header values from sheet first, else fallback
            def first_nonempty(series, col, fallback):
                if col in series.columns:
                    vals = series[col].astype(str).str.strip()
                    nonempty = vals[vals != ""]
                    if len(nonempty) > 0:
                        return nonempty.iloc[0]
                return fallback

            district_val = first_nonempty(g, "DistrictName", fallback_district)
            mandal_val = first_nonempty(g, "MandalName", fallback_mandal)
            village_val = village_key or fallback_village

            # prepare village folder under mandal folder
            out_dir = os.path.join(
                OUTPUT_ROOT,
                safe_folder(district_val or fallback_district),
                safe_folder(mandal_val or fallback_mandal),
                safe_folder(village_val),
            )
            os.makedirs(out_dir, exist_ok=True)

            # filename = khata (safe)
            pdf_name = f"{safe_filename(khata_key)}.pdf"
            pdf_path = os.path.join(out_dir, pdf_name)

            # PDF build
            doc = SimpleDocTemplate(
                pdf_path,
                pagesize=landscape(A4),
                leftMargin=20,
                rightMargin=20,
                topMargin=20,
                bottomMargin=20,
            )

            usable_width = doc.width
            weights = [COLUMN_WEIGHTS.get(c, DEFAULT_WEIGHT) for c in display_columns]
            total_weight = sum(weights) if sum(weights) > 0 else len(weights)
            col_widths = [usable_width * w / total_weight for w in weights]

            elements = []
            elements.append(Paragraph("ROR1B Report", title_style))
            elements.append(Spacer(1, 6))

            header_row = [
                Paragraph(f"District: {district_val}", header_style),
                Paragraph(f"Mandal: {mandal_val}", header_style),
                Paragraph(f"Village: {village_val}", header_style),
                Paragraph(f"Khata No: {khata_key}", header_style),
            ]

            header_widths = [
                sum(col_widths[:3]) if len(col_widths) >= 3 else sum(col_widths),
                sum(col_widths[3:9]) if len(col_widths) > 3 else 0,
                sum(col_widths[9:13]) if len(col_widths) > 9 else 0,
                sum(col_widths[13:]) if len(col_widths) > 13 else 0,
            ]
            header_widths = [w if w > 0 else usable_width / 4 for w in header_widths]

            header_tbl = Table([header_row], colWidths=header_widths, rowHeights=[30])
            header_tbl.setStyle(TableStyle([
                ('GRID', (0,0), (-1,-1), 0.75, None),
                ('ALIGN', (0,0), (-1,-1), 'CENTER'),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ]))
            elements.append(header_tbl)
            elements.append(Spacer(1, 6))

            # header cell helper (small, non-wrapping)
            def header_cell(text, width):
                txt = HEADER_ALIAS.get(text, text)
                return KeepInFrame(width, 18, [Paragraph(txt, nowrap_style)], mode='shrink')

            # Display value helper (prefer English variants if present)
            def display_value(col_name, row_series):
                if col_name in ("PattadarName",):
                    eng = row_series.get("Pattadar_Name_Eng", "") or row_series.get("PattadarName_Eng", "")
                    if pd.notna(eng) and str(eng).strip():
                        return str(eng)
                    return str(row_series.get("Pattadar_Name", "") or row_series.get("PattadarName", ""))
                if col_name in ("PattadarRelationName",):
                    eng = row_series.get("Father_Husband_Name_Eng", "") or row_series.get("PattadarRelationName_Eng", "")
                    if pd.notna(eng) and str(eng).strip():
                        return str(eng)
                    return str(row_series.get("Pattadar_Father_Name", "") or row_series.get("PattadarRelationName", ""))
                if col_name == "LandClassification":
                    raw = str(row_series.get("LandClassification", "")).strip()
                    return TELUGU_TO_EN.get(raw, raw)
                if col_name == "LandNature":
                    raw = str(row_series.get("LandNature", "")).strip()
                    return TELUGU_TO_EN.get(raw, raw)
                return str(row_series.get(col_name, ""))

            # --- Prevent LayoutError: constrain maximum cell height via KeepInFrame ---
            # Reserve vertical room for header/footer; adjust reserve if your header/footer is larger
            reserve_for_header_footer = 140
            max_cell_height = max(100, doc.height - reserve_for_header_footer)

            def make_data_cell(text, width):
                # Wrap as Paragraph then constrain height with KeepInFrame
                p = Paragraph(text, cell_style)
                # mode 'shrink' reduces content to fit; change to 'truncate' to cut off instead
                return KeepInFrame(width, max_cell_height, [p], mode='shrink')

            # Build table: header row (KeepInFrame) + constrained data cells
            table_data = [[header_cell(c, col_widths[i]) for i, c in enumerate(display_columns)]]
            for _, row in g.iterrows():
                row_cells = []
                for i, c in enumerate(display_columns):
                    cell_text = display_value(c, row)
                    row_cells.append(make_data_cell(cell_text, col_widths[i]))
                table_data.append(row_cells)

            tbl = Table(table_data, colWidths=col_widths, repeatRows=1)
            tbl.setStyle(TableStyle([
                ('GRID', (0,0), (-1,-1), 0.5, None),
                ('BACKGROUND', (0,0), (-1,0), '#DDDDDD'),
                ('ALIGN', (0,0), (-1,-1), 'CENTER'),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                ('WORDWRAP', (0,0), (-1,-1), 'CJK'),
            ]))
            elements.append(tbl)

            # footer
            elements.append(Spacer(1, 12))
            now = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            telugu_footer = f"ఈ రెవిన్యూ రికార్డు ను మీ భూమి వెబ్ సైట్ నుండి ,{now} తేదీనా ద్వారా ప్రింట్ చేయబడినది."
            english_footer = (
                "The information contained made available through this web site is for information only and cannot be utilised as certified / authenticated copy for "
                "producing in any court or for enforcing any legal claims etc.under the existing relevant Acts / Rules framed by the Government of Andhra Pradesh in "
                "this context."
            )

            elements.append(Paragraph(telugu_footer, footer_style))
            elements.append(Spacer(1, 4))
            elements.append(Paragraph(english_footer, footer_style))

            # build PDF (KeepInFrame prevents extremely tall single cells)
            doc.build(elements)

print("Done — PDFs written village-wise, KhataNo unique per village.")