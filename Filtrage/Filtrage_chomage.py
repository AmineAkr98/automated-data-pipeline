import fitz
import os
import re
import json
import sys
from openpyxl import load_workbook
import logging


if not os.path.exists("logs"):
    os.makedirs("logs")
open("logs/errorChomage.log", "w", encoding="utf-8").close()
logging.basicConfig(
    filename="logs/errorChomage.log",
    level=logging.ERROR,
    format="%(asctime)s - %(levelname)s - %(message)s",
    encoding="utf-8"
)

date_code = sys.argv[2] if len(sys.argv) >= 3 else None


pdf_path    = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\Telechargements\chomage.pdf"
output_json = r"Filtrage/Telechargements/chomage_extracted.json"


keywords    = [
    "la population active",
    "chômeurs",
    "jeunes",
    "taux de chômage"
]


NUM = r"\d{1,6}(?:[.,\s]\d+)*"
PCT = r"\d{1,2}(?:[.,]\s*\d+)?"

PATTERNS = {
    "population_active": re.compile(
        rf"(?:population\s+active|nombre\s+d['e]s?\s*actifs).*?(?P<num>{NUM})\s*(?P<unit>milles?|millions?|individus|personnes)?",
        re.IGNORECASE
    ),
    "nombre_chomeurs": re.compile(
        rf"(?:nombre\s+de\s+ch[oô]meurs|le\s+nombre\s+de\s+ch[oô]meurs|nombre\s+des\s+ch[oô]meurs|ch[oô]meurs).*?(?P<num>{NUM})\s*(?P<unit>milles?|personnes|individus)?",
        re.IGNORECASE
    ),
    "taux_jeunes_15_24": re.compile(
        rf"(?:taux\s+de\s+ch[oô]mage\s+des\s+jeunes(?:\s+âgés)?|taux\s+de\s+ch[oô]mage\s+des\s+jeunes\s*15[-–]\s*24|jeunes.*15\s*[-–]\s*24).*?(?P<num>{PCT})\s*%",
        re.IGNORECASE
    ),
    "taux_chomage_total": re.compile(
        rf"(?:taux\s+de\s+ch[oô]mage(?:\s+du\s+pays|\s+global|\s+total)?|le\s+taux\s+de\s+ch[oô]mage).*?(?P<num>{PCT})\s*%",
        re.IGNORECASE
    )
}


def contient_arabe(texte):
    return bool(re.search(r'[\u0600-\u06FF]', texte))

def clean_text(txt: str) -> str:
    if not txt:
        return ""
    txt = txt.replace("\n", " ")
    txt = re.sub(r"\s+", " ", txt)
    txt = re.sub(r"\s+%", "%", txt)
    txt = re.sub(r"\s+([.,;:])", r"\1", txt)
    return txt.strip()

def extraire_paragraphes(pdf_path):
    """Extrait tout le texte du PDF (colonne FR uniquement), regroupé bloc par bloc dans l'ordre de lecture."""
    if not os.path.exists(pdf_path):
        logging.error(f"PDF introuvable : {pdf_path}")
        sys.exit(1)

    doc = fitz.open(pdf_path)
    all_blocks = []

    for page in doc:
        blocks = page.get_text("blocks")

        blocks = sorted(blocks, key=lambda b: (round(b[1]), b[0]))
        for block in blocks:
            x0, y0, x1, y1, text, *_ = block
            if x0 > 300:
                continue
            if not text.strip():
                continue
            if contient_arabe(text):
                continue
            all_blocks.append(text.strip())

    doc.close()


    full_text = " ".join(all_blocks)

    return clean_text(full_text)

def _clean_num_str(s: str):
    if s is None:
        return None
    s = re.sub(r"\s+", "", s)
    if s.count(".") > 0 and s.count(",") > 0 and s.find(".") < s.find(","):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except:
        s2 = re.sub(r"[^\d\.\-]", "", s)
        try:
            return float(s2) if s2 else None
        except:
            return None

def parse_valeurs(paragraphe: str):
    """Extrait population_active, nombre_chomeurs, taux_jeunes_15_24, taux_chomage_total."""
    paragraphe = clean_text(paragraphe)

    vals = {
        "population_active": None,
        "nombre_chomeurs": None,
        "taux_jeunes_15_24": None,
        "taux_chomage_total": None
    }

    for key, pattern in PATTERNS.items():
        m = pattern.search(paragraphe)
        if m:
            raw = m.group("num")
            vals[key] = _clean_num_str(raw)

    return vals


if __name__ == "__main__":
    texte = extraire_paragraphes(pdf_path)
    print(" Texte filtré (aperçu) :", (texte[:30500] + "...") if len(texte) > 30500 else texte)

    resultats = parse_valeurs(texte)

    for k in resultats:
        if resultats[k] is not None:
            resultats[k] = round(resultats[k], 1)

    print(" Valeurs extraites :", json.dumps(resultats, ensure_ascii=False, indent=2))

    if date_code is None:
        logging.error(" Le paramètre date_code est manquant. Passe-le en 2ème argument.")
        sys.exit(1)

    excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Chomage\Chomage.xlsx"

    if os.path.exists(excel_path):
        wb = load_workbook(excel_path)
        ws = wb.active
    else:
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.append(["date_code", "taux_chomage_total", "population_active", "nombre_chomeurs", "taux_jeunes_15_24"])

    first_empty_row = ws.max_row + 1

    ws.cell(row=first_empty_row, column=1, value=date_code)
    ws.cell(row=first_empty_row, column=2, value=resultats["taux_chomage_total"])
    ws.cell(row=first_empty_row, column=3, value=resultats["population_active"])
    ws.cell(row=first_empty_row, column=4, value=resultats["nombre_chomeurs"])
    ws.cell(row=first_empty_row, column=5, value=resultats["taux_jeunes_15_24"])

    wb.save(excel_path)
    print(f" Données ajoutées à {excel_path}")
