import pandas as pd
import json
from datetime import datetime
import subprocess
import sys

excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\MM\cp.xlsx"
sheet_data = "Monnaie"
sheet_variation = "Variation"
output_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\MM\cp.json"
PPTX_TEMPLATE = r"ContexteMacroéconomique.pptx"
MODIFY_SCRIPT = r"Modifier_chart.py"
ANALYSES_JSON    = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/analyses_resultats.json"


df = pd.read_excel(excel_path, sheet_name=sheet_data)
df_var = pd.read_excel(excel_path, sheet_name=sheet_variation)


df.columns = [col.strip() for col in df.columns]
df_var.columns = [col.strip() for col in df_var.columns]


colonnes_cibles = ['Date', 'AVOIRS EXTERIEURS NETS', 'Créances sur l\'Etat', 'Créances sur l\'économie']
for col in colonnes_cibles:
    if col not in df.columns:
        raise ValueError(f"Colonne manquante : {col}")
for col in colonnes_cibles:
    if col not in df_var.columns:
        raise ValueError(f"Colonne manquante dans Variation : {col}")


df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
df_var['Date'] = pd.to_datetime(df_var['Date'], errors='coerce')


dernier_mois = df['Date'].dropna().max().month


df_filtered = df[df['Date'].dt.month == dernier_mois]
df_filtered = df_filtered.sort_values('Date', ascending=False).head(3)
df_filtered = df_filtered.sort_values('Date')


mois_fr = {
    1: "janv", 2: "févr", 3: "mars", 4: "avr", 5: "mai", 6: "juin",
    7: "juil", 8: "août", 9: "sept", 10: "oct", 11: "nov", 12: "déc"
}
df_filtered['DateStr'] = df_filtered['Date'].apply(lambda d: f"{mois_fr[d.month]}-{str(d.year)[-2:]}")
try:
    with open(ANALYSES_JSON, "r", encoding="utf-8") as f:
        analyses_data = json.load(f)
    texte_analyse = analyses_data["CP"]["analyses"]
except Exception as e:
    print(f" Impossible de charger l'analyse depuis {ANALYSES_JSON}: {e}")
    texte_analyse = ""


mois_fr_complet = {
    1: "janvier", 2: "février", 3: "mars", 4: "avril", 5: "mai", 6: "juin",
    7: "juillet", 8: "août", 9: "septembre", 10: "octobre", 11: "novembre", 12: "décembre"
}


derniere_date = df['Date'].dropna().max()
mois_nom = mois_fr_complet[derniere_date.month]
annee_complete = derniere_date.year
date_complete = f"{mois_nom} {annee_complete}"

result = {
    "nom_graphe": "cp",
    "categories": [
        "Avoirs extérieurs nets",
        "Créances sur l'État",
        "Créances sur l'économie"
    ],
    
    "series": [],
    "texte_analyse": texte_analyse,
    "variation": [],
    "titre":f"Évolution des contreparties de la masse monétaire en {date_complete}",
}


for _, row in df_filtered.iterrows():
    result["series"].append({
        "name": row["DateStr"],
        "values": [
            round(row["AVOIRS EXTERIEURS NETS"] / 1000, 1),
            round(row["Créances sur l'Etat"] / 1000, 1),
            round(row["Créances sur l'économie"] / 1000, 1)
        ]
    })


df_var['DateStr'] = df_var['Date'].apply(lambda d: f"{mois_fr[d.month]}-{str(d.year)[-2:]}")
df_var_filtered = df_var[df_var['Date'].dt.month == dernier_mois]
df_var_filtered = df_var_filtered.sort_values('Date', ascending=False).head(2)

i = 1
for _, row in df_var_filtered.iterrows():
    for k, indicateur in zip(["ext", "etat", "eco"],
                              ["AVOIRS EXTERIEURS NETS", "Créances sur l'Etat", "Créances sur l'économie"]):
        valeur = row[indicateur]
        if pd.notnull(valeur):
            valeur_str = f"{round(float(valeur) * 100, 1)}%" if abs(valeur) < 1.5 else str(valeur)
        else:
            valeur_str = ""
        result["variation"].append({
            "categorie": f"{k}a{i}",
            "texte": valeur_str
        })
    i += 1


print("\n===  Résultat Contreparties (avec variation) ===\n")
print(json.dumps(result, indent=4, ensure_ascii=False))


with open(output_path, "w", encoding="utf-8") as f:
    json.dump(result, f, indent=2, ensure_ascii=False)
try:
    subprocess.run([sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, output_path], check=True)
    print(" Mise à jour du PPT terminée.")
except Exception as e:
    print(f" Erreur lors de l'appel de Modifier_chart.py : {e}")