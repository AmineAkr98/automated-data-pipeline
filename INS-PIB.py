from playwright.sync_api import sync_playwright
from datetime import datetime
import subprocess
import time
import os
import sys

aujourd_hui = datetime.now()
mois = aujourd_hui.month
annee = aujourd_hui.year


if mois in {1, 2, 3}:  
    trimestre = "quatrieme"
    annee_utilisee = annee - 1

elif mois in (4, 5, 6):  
    trimestre = "premier"
    annee_utilisee = annee

elif mois in {7, 8, 9}:  
    trimestre = "deuxieme"
    annee_utilisee = annee

elif mois in {10, 11, 12}:  
    trimestre = "troisieme"
    annee_utilisee = annee

else:
    print(" Pas de publication prévue pour ce mois.")
    exit()


url = f"https://www.ins.tn/publication/la-croissance-economique-au-{trimestre}-trimestre-{annee_utilisee}"
print(f" URL générée : {url}")


fichier_sortie = r"Filtrage\Telechargements\PIB.xlsx"

with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)
    context = browser.new_context(accept_downloads=True)
    page = context.new_page()

    try:
        page.goto(url, timeout=60000)
        page.wait_for_load_state("networkidle")

        print(" Recherche du lien contenant 'Données' et '.xlsx'...")

        
        liens = page.locator("a")
        trouve = False

        for i in range(liens.count()):
            lien = liens.nth(i)
            texte = lien.inner_text()
            href = lien.get_attribute("href")
            
            if texte and "Données" in texte and href and href.endswith(".xlsx"):
                print(f" Lien trouvé : {href}")
                trouve = True

                
                with page.expect_download() as download_info:
                    lien.click()

                download = download_info.value
                download.save_as(fichier_sortie)
                print(f" Fichier téléchargé {fichier_sortie}")

                
                if os.path.exists(fichier_sortie) and os.path.getsize(fichier_sortie) > 0:
                    print(" Téléchargement confirmé, lancement du filtrage...")
                    filtrage_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\PIB_Filtrage.py"
                    filtrage_dir = os.path.dirname(filtrage_script)
                    resultat = subprocess.run(["python", filtrage_script, str(trimestre), str(annee_utilisee)],check=False,cwd=filtrage_dir)
                    if resultat.returncode != 0:
                        sys.exit(2) 
    
                    analyse_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Analyse\AnalysePIB.py"
                    analyse_dir = os.path.dirname(analyse_script)
                    print(f" Lancement du script d'analyse : {analyse_script}")
                    subprocess.run(["python", analyse_script], check=False, cwd=analyse_dir)

                    
                    extraction_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Extraction\Extraction_pib.py"
                    extraction_dir = os.path.dirname(extraction_script)
                    print(f" Lancement du script d'extraction : {extraction_script}")
                    subprocess.run(["python", extraction_script], check=True,cwd=extraction_dir)

                    analyse_script_sec = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Analyse\AnalyseSecteurs.py"
                    analyse_dir_sec = os.path.dirname(analyse_script_sec)
                    print(f" Lancement du script d'analyse : {analyse_script_sec}")
                    subprocess.run(["python", analyse_script_sec], check=False, cwd=analyse_dir_sec)

                    
                    extraction_script_sec = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Extraction\Extraction_secteurs.py"
                    extraction_dir_sec = os.path.dirname(extraction_script_sec)
                    print(f" Lancement du script d'extraction : {extraction_script_sec}")
                    subprocess.run(["python", extraction_script_sec], check=True,cwd=extraction_dir_sec)
                    sys.exit(0)
                else:
                    print(" Erreur : le fichier n’a pas été téléchargé correctement.")
                    sys.exit(1)
                break

        if not trouve:
            sys.exit(1)
            print(" Aucun lien correspondant trouvé.")

    except Exception as e:
        print(f" Erreur : {e}")
        sys.exit(2)
    browser.close()
