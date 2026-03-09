from playwright.sync_api import sync_playwright
from rapidfuzz import fuzz
import re
from datetime import datetime
from openpyxl import load_workbook, Workbook
from pathlib import Path
import sys

url = "https://www.bct.gov.tn/bct/siteprod/indicateurs.jsp"
excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\Deficit.xlsx"
feuille = "Analyse"

targets = {
    "VI- RECETTES TOURISTIQUES CUMULEES (1)": "Recettes Touristiques",
    "VII- REVENUS DU TRAVAIL CUMULES (en especes) (1)": "Transferts Diaspora",
    "VIII- SERVICE DE LA DETTE EXTERIEURE CUMULES" : "Dette Exterieur"
}

def clean_value(value):
    return value.strip().replace(" ", "").replace("\u202f", "").replace(",", ".")

donnees = {}
date_globale = None


with sync_playwright() as p:
    browser = p.chromium.launch(headless=False)
    page = browser.new_page()
    page.goto(url, timeout=160000)
    page.wait_for_load_state("networkidle")

    print("\n Recherche des sections...")
    all_tbodies = page.locator("xpath=//table//tbody")

    for target_title, label in targets.items():
        cible_index = None
        for i in range(all_tbodies.count()):
            current_text = all_tbodies.nth(i).inner_text().strip()
            if fuzz.partial_ratio(current_text.lower(), target_title.lower()) > 85:
                cible_index = i + 1
                break

        if cible_index is not None and cible_index < all_tbodies.count():
            tbody_cible = all_tbodies.nth(cible_index)
            row = tbody_cible.locator("tr").first
            cells = row.locator("td")

            if cells.count() >= 3:
                date = cells.nth(1).inner_text().strip()
                valeur = clean_value(cells.nth(2).inner_text())

                print(f" {label} :")
                print(f"    Date : {date}")
                print(f"    Valeur : {valeur} MDT")

                donnees[label] = float(valeur)
                annee = datetime.today().year
                if not date_globale:
                    try:
                        
                        if re.match(r"^\d{2}/\d{2}$", date):
                            date += f"/{annee}"

                        date_globale = datetime.strptime(date, "%d/%m/%Y").date()

                    except Exception as e:
                        print(f" Erreur de conversion de la date : {date} → {e}")
                        date_globale = None  
            else:
                print(f" Pas assez de colonnes pour {label}.")
        else:
            print(f" Section '{label}' non trouvée.")


if date_globale and "Recettes Touristiques" in donnees and "Transferts Diaspora" in donnees and "Dette Exterieur" in donnees:
    path = Path(excel_path)
    if not path.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = feuille
        ws.append(["Date", "Recettes Touristiques", "Diaspora", "Dette Exterieur" ])
    else:
        wb = load_workbook(path)
        if feuille not in wb.sheetnames:
            ws = wb.create_sheet(feuille)
            ws.append(["Date", "Recettes Touristiques", "Diaspora", "Dette Exterieur"])
        else:
            ws = wb[feuille]

    
    next_row = ws.max_row + 1 if ws.max_row > 1 else 2

    
    cell_date = ws.cell(row=next_row, column=1, value=date_globale)
    cell_date.number_format = 'mmm-yy'  
    ws.cell(row=next_row, column=2, value=donnees["Recettes Touristiques"])
    ws.cell(row=next_row, column=3, value=donnees["Transferts Diaspora"])
    ws.cell(row=next_row, column=4, value=donnees["Dette Exterieur"])
    wb.save(excel_path)
    wb.close()

    print(f"\n Données sauvegardées dans Excel à la ligne {next_row} (feuille '{feuille}')")
    sys.exit(0)
else:
    print(" Données manquantes – aucune sauvegarde Excel effectuée.")
    sys.exit(1)