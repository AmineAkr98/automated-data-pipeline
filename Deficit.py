import requests
from bs4 import BeautifulSoup
from fuzzywuzzy import fuzz
import re
import unicodedata
import sys
import os
import contextlib
import openpyxl
from rapidfuzz import fuzz
from datetime import datetime
from llama_cpp import Llama
from target_date import get_next_target_date, formater_date_affichage, formater_date
import subprocess
import time

wanted_indicators = [
    "Solde de la Balance courante (en MDT)",
    "Solde de la Balance courante (en % du PIB)"
]

os.environ["LLAMA_LOG_LEVEL"] = "ERROR"
MODEL_PATH = "C:/Users/Dell 6540/chatbotMacroEco/ChatBot/BCT/RPA/Llama/deepseek-llm-7b-chat.Q6_K.gguf"
MODEL_PATH1 = "C:/Users/Dell 6540/chatbotMacroEco/ChatBot/BCT/RPA/Llama/mistral-7b-instruct-v0.1.Q6_K.gguf"
path_excel = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\Deficit.xlsx"



MOIS_FR = {
    "janvier": "01", "février": "02", "mars": "03", "avril": "04",
    "mai": "05", "juin": "06", "juillet": "07", "août": "08",
    "septembre": "09", "octobre": "10", "novembre": "11", "décembre": "12"
}
import openpyxl
from datetime import datetime
def sauvegarder_deficit_excel(path_excel, target_date, valeur_mdt, valeur_pib):
    feuille_nom = "Deficit"

    
    try:
        wb = openpyxl.load_workbook(path_excel)
    except FileNotFoundError:
        wb = openpyxl.Workbook()
    feuille = wb[feuille_nom] if feuille_nom in wb.sheetnames else wb.create_sheet(feuille_nom)

    
    try:
        date_obj = datetime.strptime(target_date, "%Y-%m")
        date_formatted = date_obj.strftime("01/%m/%Y")  
    except ValueError:
        print(f" Erreur lors du formatage de la date : {target_date}")
        return

    
    valeur_mdt_sauvegarde = float(valeur_mdt) 
    valeur_pib_sauvegarde = float(valeur_pib)    

    
    row_index = feuille.max_row + 1
    cellule_date = feuille.cell(row=row_index, column=1)
    cellule_date.value = date_obj
    cellule_date.number_format = "mmm-yy"
    feuille.cell(row=row_index, column=2).value = valeur_mdt_sauvegarde
    feuille.cell(row=row_index, column=3).value = valeur_pib_sauvegarde

    wb.save(path_excel)
    print(f" Donnée ajoutée : {date_formatted}, {valeur_mdt_sauvegarde}, {valeur_pib_sauvegarde}")

def sauvegarder_deficit_excel1(path_excel, target_date, valeur_mdt, valeur_pib):
    feuille_nom = "Deficit"

    
    try:
        wb = openpyxl.load_workbook(path_excel)
    except FileNotFoundError:
        wb = openpyxl.Workbook()
    feuille = wb[feuille_nom] if feuille_nom in wb.sheetnames else wb.create_sheet(feuille_nom)

    
    try:
        date_obj = datetime.strptime(target_date, "%Y-%m")
        date_formatted = date_obj.strftime("01/%m/%Y")  
    except ValueError:
        print(f" Erreur lors du formatage de la date : {target_date}")
        return

    
    valeur_mdt_sauvegarde = float(valeur_mdt) * -1000  
    valeur_pib_sauvegarde = float(valeur_pib) * -1    

    
    row_index = feuille.max_row + 1
    cellule_date = feuille.cell(row=row_index, column=1)
    cellule_date.value = date_obj
    cellule_date.number_format = "mmm-yy"
    feuille.cell(row=row_index, column=2).value = valeur_mdt_sauvegarde
    feuille.cell(row=row_index, column=3).value = valeur_pib_sauvegarde

    wb.save(path_excel)
    print(f" Donnée ajoutée : {date_formatted}, {valeur_mdt_sauvegarde}, {valeur_pib_sauvegarde}")


@contextlib.contextmanager
def suppress_llama_logs():
    with open(os.devnull, 'w') as fnull:
        old_stdout = sys.stdout
        sys.stdout = fnull
        try:
            yield
        finally:
            sys.stdout = old_stdout

def normalize(txt: str) -> str:
    txt = txt.replace("’", "'").replace("–", "-").replace("—", "-")
    return unicodedata.normalize("NFKD", txt).encode("ascii", "ignore").decode()

import re

def extraire_mois_depuis_llama(result_llama: str) -> str | None:
    match = re.search(r"(janvier|février|mars|avril|mai|juin|juillet|août|septembre|octobre|novembre|décembre)\s+20\d{2}", result_llama.lower())
    if match:
        mois_annee = match.group(0)
        mois, annee = mois_annee.split()
        return f"{mois.capitalize()} {annee}"
    return None

def ask_llama(paragraph: str, target_display: str) -> tuple[str, bool]:
    prompt = f"""
Voici un paragraphe économique officiel :

{paragraph}

Extrais les deux informations suivantes (si elles existent) :
- Le déficit courant en MDT et leur mois
- Le pourcentage du déficit courant par rapport au PIB

Attention : la date recherchée est : {target_display}

Format de sortie strict :
Déficit courant (MDT) : ...
% du PIB              : ...
Mois : ...
"""
    def normalize_date(text):
        return text.strip().lower().replace("-", " ").replace("  ", " ")

    with suppress_llama_logs():
        llm = Llama(model_path=MODEL_PATH1, n_ctx=2048, n_threads=4)

    output = llm.create_completion(prompt=prompt, max_tokens=256, stop=["</s>"])
    response = output["choices"][0]["text"].strip()

    mois_trouve = extraire_mois_depuis_llama(response)

    similarity = fuzz.ratio(normalize_date(mois_trouve), normalize_date(target_display))

    print(f" Similarité entre '{mois_trouve}' et '{target_display}' : {similarity:.2f}%")

    date_match = similarity >= 90

    return response, date_match



def extraire_deficit_mdt(texte):
    match = re.search(r"Déficit courant\s*\(.*?\)\s*:\s*([\d,\.]+)", texte)
    return match.group(1).replace(",", ".") if match else None

def extraire_deficit_pib(texte):
    match = re.search(r"% du PIB\s*[:：]?\s*([\d,\.]+)", texte)
    return match.group(1).replace(",", ".") if match else None




def fetch_bct_communique():
    keyword = "communique de presse du conseil d'administration de la banque centrale de tunisie reuni le "
    focus_key = "deficit courant"
    base_url = "https://www.bct.gov.tn/bct/siteprod/index.jsp"
    url_href = "https://www.bct.gov.tn/bct/siteprod/"
    target_date=get_next_target_date(path_excel)
    target_display = formater_date(target_date)
    print(" Connexion à la page d’accueil BCT...")
    resp = requests.get(base_url, timeout=100000)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.content, "html.parser")

    print(" Recherche du lien vers le communiqué du Conseil...")
    comm_url = None
    for div in soup.find_all("div", class_="slider-item"):
        desc = div.find("div", class_="description")
        if desc:
            desc_text = desc.text.strip()
            print(f" Description trouvée : {desc_text}")
            normalized = normalize(desc_text.lower())

            if "banque centrale" in normalized and "communique de presse" in normalized:
                btn = div.find("a", class_="button")
                if btn and btn.get("href"):
                    href = btn["href"]
                    comm_url = href if href.startswith("http") else f"{url_href}{href}"
                    print(f" Communiqué trouvé : {comm_url}")
                    break

    if not comm_url:
        print(" Aucun communiqué trouvé avec le mot-clé.")
        return

    print(" Téléchargement du contenu du communiqué...")
    comm_resp = requests.get(comm_url, timeout=10)
    comm_resp.raise_for_status()
    comm_soup = BeautifulSoup(comm_resp.content, "html.parser")

    
    print(" Extraction des paragraphes texte...")
    text_blocks = []
    for p in comm_soup.find_all("p"):
        t = p.get_text(" ", strip=True)
        if len(t) > 40:
            text_blocks.append(t)

    if not text_blocks:
        print(" Aucun paragraphe trouvé, tentative avec <div> ou <td>...")
        main = comm_soup.find("div", class_="texte") or comm_soup.find("div", class_="column1")
        if main:
            for tag in main.find_all(["p", "div"]):
                t = tag.get_text(" ", strip=True)
                if len(t) > 40:
                    text_blocks.append(t)

    if not text_blocks:
        for td in comm_soup.find_all("td"):
            for tag in td.find_all(["p", "div"]):
                t = tag.get_text(" ", strip=True)
                if len(t) > 40:
                    text_blocks.append(t)
            if text_blocks:
                break

    if not text_blocks:
        print(" Aucun texte structuré, fallback sur tout le HTML...")
        full = comm_soup.get_text("\n", strip=True)
        for line in full.split("\n"):
            if len(line) > 100:
                text_blocks.append(line)

    print(f" {len(text_blocks)} paragraphes candidats récupérés.")

    print(" Recherche du paragraphe contenant 'déficit courant'...")
    best_score = 0
    best_block = None

    for blk in text_blocks:
        norm_blk = normalize(blk).lower()
        score = fuzz.partial_ratio(norm_blk, focus_key)
        if focus_key in norm_blk:
            best_block = blk
            break  
        elif score > best_score:
            best_score = score
            best_block = blk
    selected = best_block
    if not selected:
        print(" Aucun bloc clairement lié, utilisation du texte complet.")
        selected = " ".join(text_blocks[:3])
        print(selected)

    print(" Envoi du texte à Llama pour analyse...")

    result, date_match = ask_llama(selected, target_display)
    print("\n Résultat Llama :")
    print(target_display)
    print(result)

    if date_match:
        valeur_mdt = extraire_deficit_mdt(result)
        valeur_pib = extraire_deficit_pib(result)

        if valeur_mdt and valeur_pib:
            
            try:
                sauvegarder_deficit_excel(path_excel,target_date, valeur_mdt, valeur_pib)
            except ValueError:
                print(f" Erreur lors de la décomposition de la date cible : {target_date}")
num = 0
def extraire_deficit_depuis_tableau_html():
    from rapidfuzz import fuzz
    from bs4 import BeautifulSoup
    from playwright.sync_api import sync_playwright
    import re
    global num

    while True:
        target_date1 = get_next_target_date(path_excel)
        target_display1 = formater_date_affichage(target_date1)  

        indicateurs = {}

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=False)
            context = browser.new_context()
            page = context.new_page()

            page.goto("https://www.bct.gov.tn/bct/siteprod/stat_index.jsp")
            page.wait_for_selector("div.mainmenu", timeout=10000)

            soup = BeautifulSoup(page.content(), "html.parser")
            mainmenu = soup.find("div", class_="mainmenu")
            monnaie_link = mainmenu.find("a", class_="top_link", string=lambda t: t and "Secteur Exterieur" in t)
            first_ul = monnaie_link.find_next("ul")
            first_li = first_ul.find("li") if first_ul else None
            second_ul = first_li.find("ul") if first_li else None

            target_text = "Principaux indicateurs de paiements extérieurs"
            best_href, best_score = None, 0

            for li in second_ul.find_all("li"):
                a_tag = li.find("a")
                if a_tag and a_tag.text:
                    score = fuzz.token_set_ratio(a_tag.text.strip(), target_text)
                    if score > best_score:
                        best_href = a_tag.get("href", "")
                        best_score = score

            if not best_href or best_score < 80:
                print(" Aucun lien PDF trouvé avec un bon score")
                return False

            if not best_href.startswith("http"):
                best_href = "https://www.bct.gov.tn" + best_href

            page.goto(best_href)
            page.wait_for_selector("div.bct-table-fixed", timeout=10000)

            soup = BeautifulSoup(page.content(), "html.parser")
            table_div = soup.find("div", class_="bct-table-fixed")
            table = table_div.find("table") if table_div else None
            if not table:
                print(" Tableau non trouvé")
                return False

            thead = table.find("thead")
            header_row = thead.find("tr")
            header_cells = header_row.find_all(["td", "th"])

            index_cible = None
            for idx, cell in enumerate(header_cells):
                texte = cell.get_text(strip=True).lower()
                if fuzz.partial_ratio(texte, target_display1.lower()) > 95:
                    index_cible = idx
                    break
            if index_cible is None:
                print(f" Fin du traitement : Mois '{target_display1}' non trouvé.")
                browser.close()
                break  

            def normaliser_nom(nom: str) -> str:
                return re.sub(r"[^A-Za-z0-9]", "", nom).lower()

            tbody_sections = table.find_all("tbody")
            for tbody in tbody_sections:
                lignes = tbody.find_all("tr")
                for i, ligne in enumerate(lignes):
                    colonnes = ligne.find_all(["td", "th"])
                    if len(colonnes) <= index_cible:
                        continue

                    nom = colonnes[0].get_text(strip=True)
                    valeur_cell = colonnes[index_cible].get_text(strip=True)
                    nom_normalise = normaliser_nom(nom)

                    for indicateur in wanted_indicators:
                        indicateur_normalise = normaliser_nom(indicateur)

                        if (
                            nom_normalise == indicateur_normalise
                            or fuzz.token_sort_ratio(nom.lower(), indicateur.lower()) >= 95
                        ):
                            if indicateur in indicateurs:
                                break

                            valeur_num = re.sub(r"[^\d,.-]", "", valeur_cell)
                            if valeur_num == "" or valeur_num.lower() in ["nd", "n.d.", "-"]:
                                indicateurs[indicateur] = ""
                            else:
                                try:
                                    valeur_float = float(valeur_num.replace(",", "."))
                                    indicateurs[indicateur] = valeur_float
                                except ValueError:
                                    indicateurs[indicateur] = ""
                            break

            browser.close()
            valeur_mdt = indicateurs.get("Solde de la Balance courante (en MDT)")
            valeur_pib = indicateurs.get("Solde de la Balance courante (en % du PIB)")
            print(valeur_mdt, valeur_pib, target_date1)
            num=0
            if valeur_mdt and valeur_pib:
                try:
                    sauvegarder_deficit_excel(path_excel, target_date1, valeur_mdt, valeur_pib)
                    num +=1
                except ValueError:
                    print(f" Erreur lors de la décomposition de la date cible : {target_date1}")
            else:
                print(" Valeurs MDT ou PIB manquantes")

def boucle_deficit_automatique():
    while True:
        print(" Tentative pour la prochaine date...")
        success = extraire_deficit_depuis_tableau_html()
        
        if not success:
            print(" Fin automatique : aucune donnée trouvée pour la date suivante.")
            break

extraire = False
try:
    extraire_deficit_depuis_tableau_html()
    extraire = True
    print(" extraire deficit terminé avec succès")
except Exception as e:
    print(f" Erreur lors du extraire deficit : {e}")








if num >=1 : 
    analyse_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Analyse\AnalyseDeficit.py"
    analyse_dir = os.path.dirname(analyse_script)
    print(f" Lancement du script d'analyse : {analyse_script}")
    subprocess.run(["python", analyse_script], check=True, cwd=analyse_dir)
    time.sleep(15)
    extraction_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Extraction\Extraction_deficit.py"
    extraction_dir = os.path.dirname(extraction_script)
    subprocess.run(["python", extraction_script], check=True, cwd=extraction_dir)
    sys.exit(0)
else:
    sys.exit(1)