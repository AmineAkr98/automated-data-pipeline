import pandas as pd
import json
import subprocess
import sys
import os

excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Chomage\Chomage.xlsx"
json_output_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Chomage\chomage.json"
ANALYSES_JSON = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/analyses_resultats.json"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

MODIFY_SCRIPT = os.path.join(BASE_DIR, "Modifier_chart.py")
PPTX_TEMPLATE = os.path.join(BASE_DIR, "ContexteMacroéconomique.pptx")

def month_to_trim_phrase(mois, annee):
    mapping = {
        "mars": "au premier trimestre " + annee,
        "juin": "au deuxième trimestre " + annee,
        "sept": "au troisième trimestre " + annee,
        "déc": "sur l’année " + annee
    }
    return mapping.get(mois, "")


def format_trim(trim_str):
    mapping = {
        "T1": "mars",
        "T2": "juin",
        "T3": "sept",
        "T4": "déc"
    }
    try:
        part_trim, part_year = trim_str.split("-")
        mois = mapping.get(part_trim.strip(), part_trim)
        annee_courte = part_year[-2:]
        return f"{mois}-{annee_courte}"
    except:
        return trim_str


df = pd.read_excel(excel_path, sheet_name="chomage", decimal=",")

df = df.tail(9)
categories = [format_trim(str(d)) for d in df.iloc[:, 0]]

df.iloc[:, 1] = df.iloc[:, 1].astype(float)
values = [round(v/100, 4) for v in df.iloc[:, 1]]



try:
    with open(ANALYSES_JSON, "r", encoding="utf-8") as f:
        analyses_data = json.load(f)
    texte_analyse = analyses_data.get("chomage", {}).get("analyses", "")
except Exception as e:
    print(f"Analyse non chargée : {e}")
    texte_analyse = ""

dernier_cat = categories[-1]
mois, annee_courte = dernier_cat.split("-")
annee_longue = "20" + annee_courte

phrase_trim = month_to_trim_phrase(mois, annee_longue)

val_dernier = values[-1]
val_avant = values[-2]


dernier_pct = round(val_dernier * 100, 1)

if val_dernier == val_avant:
    titre = f"Un taux de chômage stable à {dernier_pct} % {phrase_trim}"
elif val_dernier > val_avant:
    titre = f"Un taux de chômage en hausse, atteignant {dernier_pct} % {phrase_trim}"
else:
    titre = f"Un taux de chômage en baisse, atteignant {dernier_pct} % {phrase_trim}"


result = {
    "nom_graphe": "chomage",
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

print("Fichier JSON généré avec succès :", json_output_path)



try:
    subprocess.run(
        [sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, json_output_path],
        check=True,
        cwd=os.path.dirname(MODIFY_SCRIPT)
    )
    print("PPT mis à jour avec succès.")
except Exception as e:
    print(f"Erreur PPT : {e}")
