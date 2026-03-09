import openpyxl
import json
from datetime import datetime
import subprocess
import sys
import os

file_path = r'C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Balance\Balance.xlsx'
ANALYSES_JSON = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/analyses_resultats.json"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))  

MODIFY_SCRIPT = os.path.join(BASE_DIR, "Modifier_chart.py")
PPTX_TEMPLATE = os.path.join(BASE_DIR, "ContexteMacroéconomique.pptx")
wb = openpyxl.load_workbook(file_path, data_only=True)
ws = wb['Balance']


mois_fr = {
    1: 'jan', 2: 'fév', 3: 'mar', 4: 'avr', 5: 'mai', 6: 'juin',
    7: 'juil', 8: 'août', 9: 'sep', 10: 'oct', 11: 'nov', 12: 'déc'
}


dates = []
for row in ws.iter_rows(min_row=1, max_col=2):
    cell = row[1]
    if isinstance(cell.value, datetime):
        dates.append(cell.value)


last_date = max(dates)
target_month = last_date.month


years = [last_date.year - i for i in range(3, -1, -1)]
target_dates = [datetime(year=y, month=target_month, day=1) for y in years]


categories = []
exportations = []
importations = []
soldes = []

for target_date in target_dates:
    mois_label = f"{mois_fr[target_date.month]}-{str(target_date.year)[-2:]}"
    categories.append(mois_label)

    export = None
    import_ = None
    solde = None

    for row in ws.iter_rows():
        if isinstance(row[1].value, datetime) and row[1].value.date() == target_date.date():
            label = str(row[0].value).strip().lower()
            val = row[2].value

            if val is not None:
                try:
                    val = float(str(val).replace(',', '.')) / 1000
                    val = round(val, 1)
                except:
                    continue

                if 'export' in label:
                    export = val
                elif 'import' in label:
                    import_ = val
                elif 'solde' in label:
                    solde = val

    exportations.append(export)
    importations.append(import_)
    soldes.append(solde)
try:
    with open(ANALYSES_JSON, "r", encoding="utf-8") as f:
        analyses_data = json.load(f)
    texte_analyse = analyses_data["balance_commerciale"]["analyses"]
except Exception as e:
    print(f" Impossible de charger l'analyse depuis {ANALYSES_JSON}: {e}")
    texte_analyse = ""

mois_long = {
    "jan": "janvier", "fév": "février", "mar": "mars", "avr": "avril",
    "mai": "mai", "juin": "juin", "juil": "juillet", "août": "août",
    "sep": "septembre", "oct": "octobre", "nov": "novembre", "déc": "décembre"
}
dernier = soldes[-1]
avant_dernier = soldes[-2]


mois_abbrev, annee = categories[-1].split("-")
annee = "20" + annee
periode_longue = f"{mois_long.get(mois_abbrev, mois_abbrev)} {annee}"

if dernier < avant_dernier:
    titre = f"Une aggravation de la balance commerciale à fin {periode_longue}"
else:
    titre = f"Une amélioration de la balance commerciale à fin {periode_longue}"


result = {
    "nom_graphe": "balance",
    "categories": categories,
    "series": [
        {"name": "Exportation", "values": exportations},
        {"name": "Importation", "values": importations},
        {"name": "Solde Balance", "values": soldes}
    ],
    "texte_analyse": texte_analyse,
    "titre":titre,
}


output_path = r'C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Balance\balance.json'
with open(output_path, 'w', encoding='utf-8') as f:
    json.dump(result, f, ensure_ascii=False, indent=2)

print(" JSON généré avec succès au format standard !")
try:
    subprocess.run([sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, output_path], check=True, cwd=os.path.dirname(MODIFY_SCRIPT))
    print(" Mise à jour du PPT terminée.")
except Exception as e:
    print(f" Erreur lors de l'appel de Modifier_chart.py : {e}")