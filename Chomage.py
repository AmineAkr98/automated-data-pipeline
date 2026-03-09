import os
import requests
from datetime import datetime
from bs4 import BeautifulSoup
from rapidfuzz import fuzz
import sys
import subprocess
import time

dossier = r"Filtrage\Telechargements"
os.makedirs(dossier, exist_ok=True)


aujourd_hui = datetime.now()
mois = aujourd_hui.month
annee = aujourd_hui.year

if mois in {1, 2, 3}:
    quarter_label = "T4"
    annee_utilisee = annee - 1
elif mois in {4, 5, 6}:
    quarter_label = "T1"
    annee_utilisee = annee
elif mois in {7, 8, 9}:
    quarter_label = "T2"
    annee_utilisee = annee
elif mois in {10, 11, 12}:
    quarter_label = "T3"
    annee_utilisee = annee
else:
    print(" Pas de publication prévue pour ce mois.")
    sys.exit(1)

date_code = f"{quarter_label}-{annee_utilisee}"
print(" Date demandée :", date_code)


trimestre = {
    "T1": "premier",
    "T2": "deuxieme",
    "T3": "troisieme",
    "T4": "quatrieme"
}[quarter_label]

url_pub = f"https://www.ins.tn/publication/indicateurs-de-lemploi-et-du-chomage-{trimestre}-trimestre-{annee_utilisee}"
print(" URL générée :", url_pub)

try:
    
    headers = {"User-Agent": "Mozilla/5.0"}
    response = requests.get(url_pub, headers=headers)
    if response.status_code != 200:
        print(f" Échec de chargement de la page ({response.status_code})")
        sys.exit(1)

    
    soup = BeautifulSoup(response.text, "html.parser")
    pdf_link = None
    meilleur_score = 0
    texte_cible = f"Indicateurs de l’emploi et du chômage, {trimestre} trimestre {annee_utilisee}".lower()

    for a in soup.find_all("a", href=True):
        href = a["href"].lower()
        texte_lien = a.get_text(strip=True).lower()
        score_href = fuzz.partial_ratio(href, texte_cible)
        score_texte = fuzz.partial_ratio(texte_lien, texte_cible)
        score = max(score_href, score_texte)
        if href.endswith(".pdf") and score > 80 and score > meilleur_score:
            meilleur_score = score
            pdf_link = a["href"]

    if not pdf_link:
        print(" Lien PDF non trouvé.")
        sys.exit(1)

    if pdf_link.startswith("/"):
        pdf_link = "https://www.ins.tn" + pdf_link
    print(" Téléchargement du PDF :", pdf_link)

    
    chemin_pdf = os.path.abspath(os.path.join(dossier, "chomage.pdf"))
    with requests.get(pdf_link, headers=headers, stream=True) as r:
        r.raise_for_status()
        with open(chemin_pdf, 'wb') as f:
            for chunk in r.iter_content(chunk_size=8192):
                if chunk:
                    f.write(chunk)
    print(" PDF enregistré avec succès :", chemin_pdf)

    
    if not os.path.exists(chemin_pdf) or os.path.getsize(chemin_pdf) == 0:
        print(" Le PDF est vide ou corrompu.")
        sys.exit(1)

    
    print(" Lancement du script de filtrage chômage...")
    filtrage_script = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/BCT/RPA/Filtrage/Filtrage_chomage.py"
    filtrage_dir = os.path.dirname(filtrage_script)
    resultat=subprocess.run([sys.executable, filtrage_script, chemin_pdf, date_code], check=True, cwd=filtrage_dir)
    if resultat.returncode != 0:
        sys.exit(2)
    analyse_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Analyse\AnalyseChomage.py"
    analyse_dir = os.path.dirname(analyse_script)
    print(f" Lancement du script d'analyse : {analyse_script}")
    subprocess.run([sys.executable, analyse_script], check=True, cwd=analyse_dir)

    extraction_script = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Extraction\Extraction_chomage.py"
    extraction_dir = os.path.dirname(extraction_script)
    print(f" Lancement du script d'extraction : {extraction_script}")
    subprocess.run([sys.executable, extraction_script], check=True, cwd=extraction_dir)

    
    time.sleep(5)
    if os.path.exists(chemin_pdf):
        os.remove(chemin_pdf)
        print(f" PDF supprimé : {chemin_pdf}")

    sys.exit(0)

except Exception as e:
    print(f" Erreur inattendue : {e}")
    sys.exit(2)  
