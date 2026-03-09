import pandas as pd
import os
import json
import subprocess
import sys

base_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData"
td_path = os.path.join(base_path, "TD.xlsx")
tmm_path = os.path.join(base_path, "TMM.xlsx")
output_path = os.path.join(base_path, "TMM_TD.json")
PPTX_TEMPLATE = r"ContexteMacroéconomique.pptx"
MODIFY_SCRIPT = r"Modifier_chart.py"
ANALYSES_JSON    = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/analyses_resultats.json"


df_td = pd.read_excel(td_path)
df_tmm = pd.read_excel(tmm_path)

df_td.columns = ['date', 'TD']
df_tmm.columns = ['date', 'TMM']


df_td['date'] = pd.to_datetime(df_td['date'])
df_tmm['date'] = pd.to_datetime(df_tmm['date'])


df_merged = pd.merge(df_td, df_tmm, on='date', how='outer')


df_merged = df_merged.sort_values(by='date').dropna().tail(13)


mois_fr_abbr = {
    1: "janv", 2: "févr", 3: "mars", 4: "avr", 5: "mai", 6: "juin",
    7: "juil", 8: "août", 9: "sept", 10: "oct", 11: "nov", 12: "déc"
}
df_merged['mois'] = df_merged['date'].apply(lambda d: f"{mois_fr_abbr[d.month]}-{str(d.year)[-2:]}")


df_merged['TD'] = df_merged['TD'].round(2)
df_merged['TMM'] = df_merged['TMM'].round(2)
try:
    with open(ANALYSES_JSON, "r", encoding="utf-8") as f:
        analyses_data = json.load(f)
    texte_analyse = analyses_data["TauxInteret"]["analyses"]
except Exception as e:
    print(f" Impossible de charger l'analyse depuis {ANALYSES_JSON}: {e}")
    texte_analyse = ""


mois_fr_complet = {
    1: "janvier", 2: "février", 3: "mars", 4: "avril", 5: "mai", 6: "juin",
    7: "juillet", 8: "août", 9: "septembre", 10: "octobre",
    11: "novembre", 12: "décembre"
}


derniere_date = df_merged['date'].dropna().max()
mois_nom = mois_fr_complet[derniere_date.month]
annee_complete = derniere_date.year

date_complete = f"{mois_nom} {annee_complete}"



result_json = {
    "nom_graphe": "taux",
    "categories": df_merged['mois'].tolist(),
    "series": [
        
        {
            "name": "TD",
            "values": df_merged['TD'].tolist()

        },
        {
            "name": "TMM",
            "values": df_merged['TMM'].tolist()
        }
    ],
    "texte_analyse": texte_analyse,
    "titre": f"Évolution du taux directeur et TMM en {date_complete}"

}


with open(output_path, "w", encoding="utf-8") as f:
    json.dump(result_json, f, ensure_ascii=False, indent=2)

print(" Données exportées avec succès dans le format structuré :", output_path)
try:
    subprocess.run([sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, output_path], check=True)
    print(" Mise à jour du PPT terminée.")
except Exception as e:
    print(f" Erreur lors de l'appel de Modifier_chart.py : {e}")