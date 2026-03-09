from playwright.sync_api import sync_playwright
import calendar
from datetime import datetime
import subprocess
import time
import win32com.client
import openpyxl
import os
import sys
import pythoncom

env = os.environ.copy()
env["PYTHONUTF8"] = "1"
def convertir_excel_en_valeurs(fichier_path):
    excel = None
    wb = None
    try:
        
        pythoncom.CoInitialize()
        
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False
        excel.ScreenUpdating = False
        
        wb = excel.Workbooks.Open(fichier_path)
        sheet = wb.Sheets(1)
        sheet.UsedRange.Copy()
        sheet.UsedRange.PasteSpecial(Paste=-4163)  
        
        wb.Save()
        wb.Close(SaveChanges=True)
        excel.Quit()
        
    except Exception as e:
        print(f"Erreur lors de la conversion Excel: {e}")
    finally:
        
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except:
            pass
        
        
        pythoncom.CoUninitialize()
        
        
        import gc
        gc.collect()
    

try:
    
    path_excel = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Inflation\Inflation.xlsx"
    feuille_nom = "Feuil1"

    
    wb = openpyxl.load_workbook(path_excel)
    feuille = wb[feuille_nom] if feuille_nom in wb.sheetnames else None
    if not feuille:
        print(f" Feuille '{feuille_nom}' non trouvée dans le fichier Excel.")
        sys.exit(2)

    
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
    pathEx = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\Telechargements\Inflation.xlsx"

    
    url = f"https://www.ins.tn/publication/indice-des-prix-la-consommation-{mois_suivant_nom}-{annee_suivante}"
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
                    path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\Telechargements\Inflation.xlsx"
                    download.save_as(path)
                    print(f" Fichier téléchargé : {nom_fichier}")
                    if os.path.exists(path) and os.path.getsize(path) > 0:
                        time.sleep(10)
                        
                        
                        filtrage_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\Inflation_Filtrage.py"
                        print(f" Lancement du script de filtrage : {filtrage_script}")
                        filtrage_dir = os.path.dirname(filtrage_script)
                        resultat=subprocess.run([sys.executable, filtrage_script, str(mois_suivant_nom), str(annee_suivante)], check=True, cwd=filtrage_dir)
                   

                        sys.exit(0)  
                    else:
                        print(" Erreur : le fichier n’a pas été téléchargé correctement.")
                        sys.exit(1)

            if not trouve:
                print(" Aucun lien correspondant trouvé.")
                sys.exit(1)

        except Exception as e:
            print(f" Erreur lors du scraping : {e}")
            sys.exit(2)

        finally:
            browser.close()

except Exception as e:
    print(f" Erreur inattendue : {e}")
    sys.exit(2)
