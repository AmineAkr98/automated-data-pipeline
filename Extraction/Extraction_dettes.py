import pandas as pd
import json
import subprocess
import sys
import os

excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\MIF\MIF.xlsx"
output_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\MIF\dettes.json"
ANALYSES_JSON = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/analyses_resultats.json"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))  

MODIFY_SCRIPT = os.path.join(BASE_DIR, "Modifier_chart.py")
PPTX_TEMPLATE = os.path.join(BASE_DIR, "ContexteMacroéconomique.pptx")
sheet_name = "Dettes"


df = pd.read_excel(excel_path, sheet_name=sheet_name)
df = df.dropna(how="all")
df.columns = df.columns.astype(str)
df = df[df["Date"].notna()]


def convertir_periode(p):
    if isinstance(p, str) and "-" in p:
        return p.strip()
    elif isinstance(p, pd.Timestamp):
        mois = p.strftime("%b").lower()
        mois_fr = {
            "jan": "janv", "feb": "févr", "mar": "mars", "apr": "avr", "may": "mai",
            "jun": "juin", "jul": "juil", "aug": "août", "sep": "sept", "oct": "oct",
            "nov": "nov", "dec": "déc"
        }
        return f"{mois_fr.get(mois, mois)}-{p.year}"
    return str(p).strip()

df["periode_convertie"] = df["Date"].apply(convertir_periode)


derniere_periode = df["periode_convertie"].iloc[-1]
mois_str, annee_str = derniere_periode.split("-")
annee_int = int("20" + annee_str[-2:]) if len(annee_str) == 2 else int(annee_str)

periodes_voulues = [f"{mois_str}-{annee_int - i}" for i in range(0, 4)]

df_filtré = df[df["periode_convertie"].isin(periodes_voulues)].copy()
df_filtré = df_filtré.sort_values("periode_convertie")


col_externe = "Dette Exterieur"
col_interne = "Dette Interieur"
col_total = "Dette Etat"
col_var = "En % PIB"


categories = df_filtré["periode_convertie"].tolist()
vals_externe = [round(v / 1000, 1) if pd.notna(v) else None for v in df_filtré[col_externe]]
vals_interne = [round(v / 1000, 1) if pd.notna(v) else None for v in df_filtré[col_interne]]
vals_total   = [round(v / 1000, 1) if pd.notna(v) else None for v in df_filtré[col_total]]
variation = []
total = []
for i, v in enumerate(df_filtré[col_var]):
    cat = f"a{i+1}"
    variation.append({
        "categorie": cat,
        "texte": f"{round(v * 100, 1)}%" if pd.notna(v) else ""
    })
    total.append({
        "categorie": cat,
        "texte": f"{vals_total[i]}" if i < len(vals_total) else None
    })

try:
    with open(ANALYSES_JSON, "r", encoding="utf-8") as f:
        analyses_data = json.load(f)
    texte_analyse = analyses_data["Dettes"]["analyses"]
except Exception as e:
    print(f" Impossible de charger l'analyse depuis {ANALYSES_JSON}: {e}")
    texte_analyse = ""
    
def periode_longue(p):
    """Convertit 'déc-24' en 'décembre 2024'"""
    mois_fr_long = {
        "janv": "janvier", "févr": "février", "mars": "mars", "avr": "avril",
        "mai": "mai", "juin": "juin", "juil": "juillet", "août": "août",
        "sept": "septembre", "oct": "octobre", "nov": "novembre", "déc": "décembre"
    }
    if "-" not in p:
        return p
    mois, annee = p.split("-")
    annee = "20" + annee if len(annee) == 2 else annee
    return f"{mois_fr_long.get(mois, mois)} {annee}"
dernier_total = vals_total[-1]


dernier_total_int = int(round(dernier_total))

mois_annee_long = periode_longue(categories[-1])

titre = f"Une dette publique de {dernier_total_int} Mds DT en {mois_annee_long}"

result = {
    "nom_graphe": "dettes",
    "categories": categories,
    "series": [
        {"name": "Dette externe", "values": vals_externe},
        {"name": "Dette interne", "values": vals_interne}
    ],
    "texte_analyse": texte_analyse,
    "variation": variation,
    "total": total,
    "titre":titre
}


with open(output_path, "w", encoding="utf-8") as f:
    json.dump(result, f, indent=2, ensure_ascii=False)

print(f" Extraction des 4 années terminée : {periodes_voulues}")
try:
    subprocess.run([sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, output_path], check=True, cwd=os.path.dirname(MODIFY_SCRIPT))
    print(" Mise à jour du PPT terminée.")
except Exception as e:
    print(f" Erreur lors de l'appel de Modifier_chart.py : {e}")