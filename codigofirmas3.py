import os
import re
from datetime import datetime
import pandas as pd
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph


# =========================
# CONFIGURACIÓN
# =========================y

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

EXCEL_PATH = os.path.join(BASE_DIR, "Lay out.xlsm")
TEMPLATE_DOCX = os.path.join(BASE_DIR, "plantilla carta.docx")
LOGO_PATH = os.path.join(BASE_DIR, "Logo.jpg")  # si lo usas
SIGNATURE_PATH = os.path.join(BASE_DIR, "Firma Alan.jpg")
OUTPUT_DIR = os.path.join(BASE_DIR, "cartas_generadas")


COL_NOM050 = "NOM-050-SCFI-2004"
COL_NOM024 = "NOM-024-SCFI-2013"


# =========================
# TEXTOS NOM
# =========================
NOM050_TITLE = "NOM-050-SCFI-2004"
NOM050_TEXT = """1. Objetivo

Esta NOM tiene por objeto establecer la información comercial que deben contener los productos de fabricación nacional y de procedencia extranjera que se destinen a los consumidores en el territorio nacional y establecer las características de dicha información.

2. Campo de aplicación
2.1 Esta NOM es aplicable a todos los productos de fabricación nacional y de procedencia extranjera destinados a los consumidores en territorio nacional.

4.1 Consumidor: la persona física o moral que adquiere, realiza o disfruta como destinatario final bienes, productos o servicios.
"""

NOM024_TITLE = "NOM-024-SCFI-2013"
NOM024_TEXT = "únicamente:"


SPANISH_MONTHS = [
    "enero","febrero","marzo","abril","mayo","junio",
    "julio","agosto","septiembre","octubre","noviembre","diciembre"
]


# =========================
# HELPERS
# =========================
def spanish_city_date():
    now = datetime.now()
    return f"Zapopan, Jalisco, {now.day} de {SPANISH_MONTHS[now.month-1]} de {now.year}"

def is_yes(v):
    if pd.isna(v):
        return False
    return str(v).strip().lower() in {"si", "sí", "x", "1"}

def safe_str(value):
    return "" if pd.isna(value) else str(value)

def insert_paragraph_after(paragraph: Paragraph, text=""):
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        new_para.add_run(text)
    return new_para


# =========================
# REEMPLAZO GLOBAL (incluye textboxes)
# =========================
def replace_everywhere(doc: Document, mapping: dict):
    parts = [doc.part]
    for section in doc.sections:
        parts.append(section.header.part)
        parts.append(section.footer.part)

    for part in parts:
        root = part.element
        for p in root.iter():
            if not p.tag.endswith('}p'):
                continue

            t_elems = []
            full_text = ""

            for child in p.iter():
                if child.tag.endswith('}t'):
                    t_elems.append(child)
                    full_text += child.text or ""

            if not t_elems:
                continue

            original = full_text

            for key, value in mapping.items():
                if key in full_text:
                    full_text = full_text.replace(key, value)

            if full_text != original:
                t_elems[0].text = full_text
                for t in t_elems[1:]:
                    t.text = ""


# =========================
# INSERTAR BLOQUE NOM
# =========================
def build_noms_block(row):
    lines = []

    if is_yes(row.get(COL_NOM050)):
        lines.append(NOM050_TITLE)
        lines.append("")
        lines.extend(NOM050_TEXT.split("\n"))
        lines.append("")

    if is_yes(row.get(COL_NOM024)):
        lines.append(NOM024_TITLE)
        lines.append("")
        lines.extend(NOM024_TEXT.split("\n"))
        lines.append("")

    return lines


def insert_noms_block(doc, lines):
    placeholder_variants = ["{{TABLA_NOMS}}", "{{TABLAS_NOM}}"]

    parts = [doc.part]
    for section in doc.sections:
        parts.append(section.header.part)
        parts.append(section.footer.part)

    for part in parts:
        root = part.element
        for p in root.iter():
            if not p.tag.endswith('}p'):
                continue

            t_elems = []
            full_text = ""

            for child in p.iter():
                if child.tag.endswith('}t'):
                    t_elems.append(child)
                    full_text += child.text or ""

            if not t_elems:
                continue

            if any(ph in full_text for ph in placeholder_variants):

                for t in t_elems:
                    t.text = ""

                if not lines:
                    return

                t_elems[0].text = lines[0]

                para = Paragraph(p, None)
                last = para

                for line in lines[1:]:
                    last = insert_paragraph_after(last, line)

                return


# =========================
# FIRMA
# =========================
def insert_signature(doc):
    for p in doc.paragraphs:
        if "{{FIRMA_ALAN}}" in p.text:
            for r in p.runs:
                r.text = ""
            run = p.add_run()
            run.add_picture(SIGNATURE_PATH, width=Inches(2))
            return


# =========================
# MAIN
# =========================
def generate():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    df = pd.read_excel(EXCEL_PATH, engine="openpyxl")
    df.columns = df.columns.astype(str).str.strip()

    print("COLUMNAS:", df.columns.tolist())
    print("FILAS:", len(df))

    for idx, row in df.iterrows():
        doc = Document(TEMPLATE_DOCX)

        # Valores seguros
        desc_es_out = safe_str(row.get("DESCRIPCION ESPAÑOL"))
        fraccion_out = safe_str(row.get("FRACCION"))
        nico_out = safe_str(row.get("NICO"))
        aduana_out = safe_str(row.get("ADUANA"))
        ref_out = safe_str(row.get("REF")) or "XXXX"
        ped_out = safe_str(row.get("PEDIMENTO")) or "XXXX"

        # Mapping
        mapping = {
            "{{CIUDAD_FECHA}}": spanish_city_date(),
            "{{ADUANA}}": aduana_out,
            "{{REF}}": ref_out,
            "{{DESCRIPCION ESPAÑOL}}": desc_es_out,
            "{{FRACCION}}": fraccion_out,
            "{{NICO}}": nico_out,
            "{{PEDIMENTO}}": ped_out,
            "{{NOM}}": (
                NOM050_TITLE if is_yes(row.get(COL_NOM050))
                else NOM024_TITLE if is_yes(row.get(COL_NOM024))
                else ""
            ),
        }

        replace_everywhere(doc, mapping)

        noms_lines = build_noms_block(row)
        insert_noms_block(doc, noms_lines)

        insert_signature(doc)

        output_name = f"Carta_{idx+1}.docx"
        doc.save(os.path.join(OUTPUT_DIR, output_name))

    print("Listo.")


if __name__ == "__main__":
    generate()
