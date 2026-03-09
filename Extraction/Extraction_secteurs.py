import pandas as pd
import json
import subprocess
import sys


EXCEL_PATH = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/INSData/PIB/PIB.xlsx"
SHEET_NAME = "Secteurs"
OUT_PATH = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/INSData/PIB/services.json"
PPTX_TEMPLATE = r"ContexteMacroéconomique.pptx"
MODIFY_SCRIPT = r"Modifier_chart.py"
ANALYSES_JSON    = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/analyses_resultats.json"





df_pib = pd.read_excel(EXCEL_PATH, sheet_name="PIB")


last_row = df_pib.iloc[-1]


raw_var_pib = last_row.iloc[1]


try:
    raw_str = str(raw_var_pib).replace("%", "").replace(",", ".")
    var_pib = float(raw_str)
except:
    var_pib = 0  

print("Variation PIB détectée :", var_pib)





df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME, header=None)
colonnes = df.iloc[0]
dernier_idx = colonnes.last_valid_index() - 1
col_actuelle = colonnes[dernier_idx]


if "-" in col_actuelle:
    tri, annee = col_actuelle.split("-")
    annee_prec = str(int(annee) - 1)
    col_prec_label = f"{tri}-{annee_prec}"
    for i, col in enumerate(colonnes):
        if str(col).strip() == col_prec_label:
            prec_idx = i
            break
else:
    annee = str(col_actuelle)
    annee_prec = str(int(annee) - 1)
    for i, col in enumerate(colonnes):
        if str(col).strip() == annee_prec:
            prec_idx = i
            break


secteurs = ["Agriculture", "Indus manuf", "Indus non manuf", "Construction", "Services"]
indices = df[df.apply(lambda row: row.astype(str).str.contains("SOMME").any(), axis=1)].index[:5]

categories, vals_prec, vals_actu, variations = [], [], [], []
for idx, secteur in zip(indices, secteurs):
    raw_prec = df.iat[idx, prec_idx]
    raw_actu = df.iat[idx, dernier_idx]
    try:
        val_prec = float(str(raw_prec).replace(",", "."))
        val_actu = float(str(raw_actu).replace(",", "."))
        
        variation = round(((val_actu - val_prec) / abs(val_prec)) * 100, 1)
        
        vals_prec.append(round(val_prec, 1))
        vals_actu.append(round(val_actu, 1))
    except:
        val_prec = val_actu = variation = None
        vals_prec.append(None)
        vals_actu.append(None)

    categories.append(secteur)
    sign = "+" if variation is not None and variation >= 0 else ""
    variations.append({
        "categorie": secteur,
        "texte": f"{sign}{variation}" if variation is not None else None
    })

try:
    with open(ANALYSES_JSON, "r", encoding="utf-8") as f:
        analyses_data = json.load(f)
    texte_analyse = analyses_data["secteurs"]["analyses"]
except Exception as e:
    print(f" Impossible de charger l'analyse depuis {ANALYSES_JSON}: {e}")
    texte_analyse = ""

parsed_variations = []
for v in variations:
    try:
        numeric = float(v["texte"].replace("+", "").replace(",", "."))
    except:
        numeric = 0
    parsed_variations.append({
        "categorie": v["categorie"],
        "valeur": numeric
    })

if var_pib >= 0:
    top_variations = sorted(parsed_variations, key=lambda x: x["valeur"], reverse=True)[:2]
else:
    top_variations = sorted(parsed_variations, key=lambda x: x["valeur"])[:2]

print("Secteurs sélectionnés :", top_variations)

mapping_secteurs = {
    "Agriculture": "l'agriculture",
    "Indus manuf": "les industries manufacturières",
    "Indus non manuf": "les industries non manufacturières",
    "Construction": "la construction",
    "Services": "les services"
}


secteur1 = top_variations[0]["categorie"]
secteur2 = top_variations[1]["categorie"]


secteur1_formate = mapping_secteurs.get(secteur1, secteur1.lower())
secteur2_formate = mapping_secteurs.get(secteur2, secteur2.lower())


if var_pib >= 0:
    titre = f"Portée par {secteur1_formate} et {secteur2_formate}"
else:
    titre = f"Affectée par {secteur1_formate} et {secteur2_formate}"

print("Titre généré :", titre)

result = {
    "nom_graphe":"services",
    "categories": categories,
    "series": [
        {"name": col_prec_label, "values": vals_prec},
        {"name": col_actuelle, "values": vals_actu}
    ],
    "texte_analyse": texte_analyse,
    "variation": variations,
    "titre": titre
}

with open(OUT_PATH, "w", encoding="utf-8") as f:
    json.dump(result, f, ensure_ascii=False, indent=2)
print(f" JSON généré et sauvegardé dans : {OUT_PATH}")


try:
    subprocess.run([sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, OUT_PATH], check=True)
    print(" Mise à jour du PPT terminée.")
except Exception as e:
    print(f" Erreur lors de l'appel de Modifier_chart.py : {e}")
