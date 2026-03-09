import pandas as pd
import json
from datetime import datetime
import subprocess
import sys
import os

excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\INSData\Inflation\Inflation.xlsx"
json_output_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\INSData\Inflation\inflation.json"
ANALYSES_JSON = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/analyses_resultats.json"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))  

MODIFY_SCRIPT = os.path.join(BASE_DIR, "Modifier_chart.py")
PPTX_TEMPLATE = os.path.join(BASE_DIR, "ContexteMacroéconomique.pptx")


def format_month(date):
    mois_fr = {
        1: "janv", 2: "févr", 3: "mars", 4: "avr", 5: "mai", 6: "juin",
        7: "juil", 8: "août", 9: "sept", 10: "oct", 11: "nov", 12: "déc"
    }

    if isinstance(date, datetime):
        mois = mois_fr.get(date.month, "")
        annee = date.strftime('%y')
        return f"{mois}-{annee}"
    elif isinstance(date, str):
        try:
            date_obj = pd.to_datetime(date, dayfirst=True, errors='coerce')
            return format_month(date_obj)
        except:
            return date
    elif isinstance(date, (int, float)):
        try:
            date_obj = pd.to_datetime('1899-12-30') + pd.to_timedelta(int(date), unit='D')
            return format_month(date_obj)
        except:
            return str(date)
    return str(date)


df = pd.read_excel(excel_path)


df = df[df["Produits"] == "ENSEMBLE"]


df = df.sort_values(by="Date", ascending=True)


df = df.tail(13)


categories = [format_month(d) for d in df["Date"]]
values = [round(v / 100, 4) for v in df["Valeur"]]  


try:
    with open(ANALYSES_JSON, "r", encoding="utf-8") as f:
        analyses_data = json.load(f)
    texte_analyse = analyses_data["Inflation"]["analyses"]
except Exception as e:
    print(f" Analyse non chargée : {e}")
    texte_analyse = ""
def verbal_month(cat):
    mapping = {
        "janv": "janvier",
        "févr": "février",
        "mars": "mars",
        "avr": "avril",
        "mai": "mai",
        "juin": "juin",
        "juil": "juillet",
        "août": "août",
        "sept": "septembre",
        "oct": "octobre",
        "nov": "novembre",
        "déc": "décembre"
    }
    try:
        mois, annee = cat.split("-")
        mois_long = mapping.get(mois, mois)
        return f"{mois_long} 20{annee}"
    except:
        return cat
    
last_cat = categories[-1]           
last_cat_full = verbal_month(last_cat)  

v_last = values[-1]
v_prev = values[-2]

last_pct = round(v_last * 100, 1)

if v_last == v_prev:
    titre = f"Une inflation stable à {last_pct} % en {last_cat_full}"
elif v_last < v_prev:
    titre = f"Une inflation en recul à {last_pct} % en {last_cat_full}"
else:
    titre = f"Une inflation en hausse à {last_pct} % en {last_cat_full}"


result = {
    "nom_graphe": "inflation",
    "categories": categories,
    "series": [
        {
            "name": "Série 1",
            "values": values
        }
    ],
    "texte_analyse": texte_analyse,
    "titre": titre
}


with open(json_output_path, "w", encoding="utf-8") as f:
    json.dump(result, f, ensure_ascii=False, indent=4)

print(" Fichier JSON généré avec succès :", json_output_path)
try:
    subprocess.run([sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, json_output_path], check=True, cwd=os.path.dirname(MODIFY_SCRIPT))
    print(" PPT mis à jour avec succès.")
except Exception as e:
    print(f" Erreur PPT : {e}")