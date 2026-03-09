import re
import pdfplumber
import pytesseract
from pdf2image import convert_from_path
import unicodedata
import openpyxl
from datetime import datetime
import os

def strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize('NFKD', text)
    return ''.join(c for c in nfkd if not unicodedata.combining(c))


def normalize_line(ln: str) -> str:
    ln = strip_accents(ln)
    return re.sub(r"[^\w\s]", "", ln).lower()


def ocr_text(pdf_path: str, page_num: int) -> str:
    images = convert_from_path(pdf_path, first_page=page_num, last_page=page_num)
    if not images:
        return ""
    return pytesseract.image_to_string(images[0], lang='fra')

def extract_text_with_fallback(page, pdf_path, page_num):
    txt = page.extract_text()
    if txt:
        return txt, False  
    return ocr_text(pdf_path, page_num), True  


def insert_comma_if_missing(val: str) -> str:
    
    if ',' not in val:
        val = val.replace(' ', '')  
        if len(val) > 1:
            return val[:-1] + ',' + val[-1]
    return val


def extract_values(pdf_path: str) -> dict:
    results = {
        'solde_budgetaire_raw': None,
        'dette_interieure_raw': None,
        'part_interieure_raw': None,
        'dette_exterieure_raw': None,
        'part_exterieure_raw': None
    }

    with pdfplumber.open(pdf_path) as pdf:
        
        txt13, _ = extract_text_with_fallback(pdf.pages[12], pdf_path, 13)
        lines13 = txt13.splitlines()
        idx = next((i for i, ln in enumerate(lines13) if 'solde budgetaire' in normalize_line(ln)), None)
        if idx is not None:
            for ln in lines13[idx+1: idx+6]:
                if 'hors prets et avances nets de tresor' in normalize_line(ln):
                    m = re.search(r"(-?[\d][\d\s]*[.,]\d+)", ln)
                    if m:
                        results['solde_budgetaire_raw'] = m.group(1).strip()
                    break

        
        txt11, is_ocr = extract_text_with_fallback(pdf.pages[10], pdf_path, 11)
        lines11 = txt11.splitlines()
        idx2 = next((i for i, ln in enumerate(lines11) if 'encours de la dette publique' in normalize_line(ln)), None)
        if idx2 is not None:
            dette_int = dette_ext = None
            for ln, next_ln in zip(lines11[idx2+1:], lines11[idx2+2:]):
                norm = normalize_line(ln)
                low = ln.lower()

                
                if not dette_int and ('dette interieure' in norm or 'domestic debt' in low) and re.search(r"[12]$", ln.strip()):
                    if is_ocr:
                        first_part = ln.strip().split()[0]
                        if re.match(r"\d{4,}", first_part):
                            dette_int = first_part.replace(' ', '')
                    else:
                        m_dom = re.search(r"(\d[\d\s]{3,}[.,]?\d*)", ln)
                        if m_dom:
                            dette_int = m_dom.group(1).replace(' ', '')

                
                if not dette_ext and ('dette exterieure' in norm or 'foreign debt' in low) and re.search(r"[12]$", ln.strip()):
                    if is_ocr:
                        first_part = ln.strip().split()[0]
                        if re.match(r"\d{4,}", first_part):
                            dette_ext = first_part.replace(' ', '')
                    else:
                        m_for = re.search(r"(\d[\d\s]{3,}[.,]?\d*)", ln)
                        if m_for:
                            dette_ext = m_for.group(1).replace(' ', '')

                if dette_int and dette_ext:
                    break

            
            if dette_int:
                dette_int = insert_comma_if_missing(dette_int)
                results['dette_interieure_raw'] = dette_int
            if dette_ext:
                dette_ext = insert_comma_if_missing(dette_ext)
                results['dette_exterieure_raw'] = dette_ext

            
            try:
                int_val = float(dette_int.replace(',', '.'))
                ext_val = float(dette_ext.replace(',', '.'))
                total = int_val + ext_val

                part_int = round((int_val / total) * 100, 1)
                part_ext = round(100 - part_int, 1)

                results['part_interieure_raw'] = f"{str(part_int).replace('.', ',')}%"
                results['part_exterieure_raw'] = f"{str(part_ext).replace('.', ',')}%"
            except Exception as e:
                print(f" Erreur dans le calcul des parts : {e}")

    return results

def ajouter_dans_excel(valeurs: dict):
    fichier_excel = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\MIF\MIF.xlsx"
    
    if not os.path.exists(fichier_excel):
        raise Exception(f" Fichier Excel introuvable : {fichier_excel}")

    wb = openpyxl.load_workbook(fichier_excel)
    ws = wb.active

    
    ligne = ws.max_row + 1
    while any(cell.value is not None for cell in ws[ligne]):
        ligne += 1

    
    ws.cell(row=ligne, column=1).value = datetime.today().strftime('%d/%m/%Y')  
    ws.cell(row=ligne, column=2).value = valeurs['solde_budgetaire_raw']        
    ws.cell(row=ligne, column=3).value = valeurs['dette_exterieure_raw']        
    ws.cell(row=ligne, column=4).value = valeurs['part_exterieure_raw']         
    ws.cell(row=ligne, column=5).value = valeurs['dette_interieure_raw']        
    ws.cell(row=ligne, column=6).value = valeurs['part_interieure_raw']         

    wb.save(fichier_excel)
    print(f" Valeurs ajoutées avec succès dans : {fichier_excel}")

def main():
    pdf_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\Telechargements\Budget_Mars_2024.pdf"
    vals = extract_values(pdf_path)
    print("\n=== Valeurs extraites (brutes) ===")
    for k, v in vals.items():
        print(f"{k} : {v}")
    
    
    ajouter_dans_excel(vals)


if __name__ == "__main__":
    main()