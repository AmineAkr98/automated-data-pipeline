from playwright.sync_api import sync_playwright
import subprocess
import time
import win32com.client
from datetime import datetime
import openpyxl
import os
import sys
def convertir_excel_en_valeurs(fichier_path):
    excel = win32com.client.Dispatch("Excel.Application")
    try:
        excel.Visible = False
    except Exception as e:
        print(f"⚠️ Impossible de définir excel.Visible : {e}")    
    excel.DisplayAlerts = False

    wb = excel.Workbooks.Open(fichier_path)
    sheet = wb.Sheets(1)  
    sheet.UsedRange.Copy()
    sheet.UsedRange.PasteSpecial(Paste=-4163)  
    wb.Save()
    wb.Close()
    excel.Quit()


path_excel = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Balance\Balance.xlsx"
feuille_nom = "Balance"


wb = openpyxl.load_workbook(path_excel)
feuille = wb[feuille_nom] if feuille_nom in wb.sheetnames else None
if not feuille:
    raise ValueError(f"Feuille '{feuille_nom}' non trouvée dans le fichier Excel.")


last_row = feuille.max_row
while last_row > 1 and feuille.cell(row=last_row, column=2).value is None:
    last_row -= 1

dernier_mois_cell = feuille.cell(row=last_row, column=2).value


if isinstance(dernier_mois_cell, datetime):
    dernier_mois = dernier_mois_cell.month
    dernier_annee = dernier_mois_cell.year
else:
    
    dernier_mois_cell_str = str(dernier_mois_cell)
    dernier_mois_dt = datetime.strptime(dernier_mois_cell_str, "%b-%y")
    dernier_mois = dernier_mois_dt.month
    dernier_annee = dernier_mois_dt.year


if dernier_mois == 12:
    mois_suivant = 1
    annee_suivante = dernier_annee + 1
else:
    mois_suivant = dernier_mois + 1
    annee_suivante = dernier_annee


mois_noms = [
    "Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
    "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"
]
mois_suivant_nom = mois_noms[mois_suivant - 1]



pathEx = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\Telechargements\Balance.xlsx"


url = f"https://www.ins.tn/publication/commerce-exterieur-aux-prix-courants-{mois_suivant_nom}-{annee_suivante}"
print(f"\n Traitement de : {mois_suivant_nom} {annee_suivante}")
print(f" URL générée : {url}")

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False)
    context = browser.new_context(accept_downloads=True)
    page = context.new_page()

    try:
        page.goto(url, timeout=160000)
        page.wait_for_load_state("networkidle")

        print(" Recherche du lien contenant 'Données' et '.xlsx'...")

        liens = page.locator("a")
        trouve = False

        for i in range(liens.count()):
            lien = liens.nth(i)
            texte = lien.inner_text()
            href = lien.get_attribute('href')

            if texte and "Données" in texte and href and href.endswith('.xlsx'):
                print(f" Lien trouvé : {href}")
                trouve = True

                
                with page.expect_download() as download_info:
                    lien.click()

                download = download_info.value
                nom_fichier = download.suggested_filename
                path = "Filtrage\\Telechargements\\Balance.xlsx"
                download.save_as(path)
                print(f" Fichier téléchargé : {nom_fichier}")
                if os.path.exists(path) and os.path.getsize(path) > 0:
                    
                    time.sleep(10)
                    convertir_excel_en_valeurs(pathEx)

                    
                    time.sleep(10)
                    filtrage_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\Balance_Filtrage.py"
                    print(f" Lancement du script de filtrage : {filtrage_script}")
                    filtrage_dir = os.path.dirname(filtrage_script)
                    resultat=subprocess.run(["python", filtrage_script, str(mois_suivant_nom), str(annee_suivante)], check=True,cwd=filtrage_dir)
                    if resultat.returncode != 0:
                        sys.exit(2)
                    analyse_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Analyse\AnalyseBalance.py"
                    analyse_dir = os.path.dirname(analyse_script)
                    print(f" Lancement du script d'analyse : {analyse_script}")
                    subprocess.run(["python", analyse_script], check=True, cwd=analyse_dir)

                    
                    extraction_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Extraction\Extraction_balance.py"
                    extraction_dir = os.path.dirname(extraction_script)
                    subprocess.run(["python", extraction_script], check=True,cwd=extraction_dir)
                
                else:
                    print(" Erreur : le fichier n’a pas été téléchargé correctement.")

                break
        if not trouve:
            print(" Aucun lien correspondant trouvé.")

    except Exception as e:
        print(f" Erreur lors du traitement de {mois_suivant_nom} {annee_suivante} : {e}")

    browser.close()
