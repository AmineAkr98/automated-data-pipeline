import pandas as pd
from datetime import datetime
import locale
import json
from openpyxl import load_workbook
import subprocess
import sys
import os

excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\MIF\MIF.xlsx"
json_output_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\MIF\solde_budg.json"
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
locale.setlocale(locale.LC_TIME, "fr_FR.UTF-8")
df = pd.read_excel(excel_path, sheet_name=0)
df = df.iloc[:, [0, 1]].dropna()
df.columns = ['Date', 'Solde Budgetaire']

wb = load_workbook(excel_path, data_only=False)
ws = wb.worksheets[0]

variation_col_index = 4
variations_affichees = []
for i in range(2, ws.max_row + 1):
    cell = ws.cell(row=i, column=variation_col_index)
    if cell.value is not None:
        variations_affichees.append(str(cell.value))
    else:
        variations_affichees.append("")


df['Variation'] = variations_affichees[:len(df)]


df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
df = df.dropna(subset=['Date'])
df = df.sort_values(by='Date')


last_month = df.iloc[-1]['Date'].month
filtered = df[df['Date'].dt.month == last_month].tail(4).reset_index(drop=True)



def format_milliard(val):
    return round((val / 1000), 1)
def clean_variation_text(v):
    try:
        val = float(v)
        return f"{round(val * 100, 1)}%"
    except:
        return str(v)

categories = [format_month(row['Date']) for _, row in filtered.iterrows()]
values = [format_milliard(row['Solde Budgetaire']) for _, row in filtered.iterrows()]
try:
    with open(ANALYSES_JSON, "r", encoding="utf-8") as f:
        analyses_data = json.load(f)
    texte_analyse = analyses_data["solde_budgetaire"]["analyses"]
except Exception as e:
    print(f" Analyse non chargée : {e}")
    texte_analyse = ""

def format_month_long(date):
    mois_fr_long = {
        1: "janvier", 2: "février", 3: "mars", 4: "avril", 5: "mai", 6: "juin",
        7: "juillet", 8: "août", 9: "septembre", 10: "octobre",
        11: "novembre", 12: "décembre"
    }
    if isinstance(date, datetime):
        return f"{mois_fr_long[date.month]} {date.year}"
    return ""

wb_det = load_workbook(excel_path, data_only=True)
ws_det = wb_det.worksheets[3]

last_row = ws_det.max_row

val_E = ws_det.cell(row=last_row, column=5).value
val_H = ws_det.cell(row=last_row, column=8).value

if val_E is not None and val_H is not None:
    if val_E > val_H:
        dette_type = "dette interne"
    else:
        dette_type = "dette externe"
else:
    dette_type = "dette publique"

last_value = values[-1]
prev_value = values[-2]
mois_long = format_month_long(filtered.iloc[-1]['Date'])

if last_value > prev_value:
    titre = f"Un creusement du déficit budgétaire atteignant {last_value} Mds DT en {mois_long}"
    grand = f"En {mois_long}, le solde budgétaire a affiché une baisse, atteignant {last_value} Mds DT dans un contexte d’endettement public élevé, tiré par la hausse de la {dette_type}"
elif last_value < prev_value:
    titre = f"Un allégement du déficit budgétaire atteignant {last_value} Mds DT en {mois_long}"
    grand = f"En {mois_long}, le solde budgétaire a affiché une hausse, atteignant {last_value} Mds DT dans un contexte d’endettement public élevé,  tiré par la hausse de la {dette_type}"
else:
    titre = f"Un déficit budgétaire stable à {last_value} Mds DT en {mois_long}"
    grand = f"En {mois_long}, le solde budgétaire a affiché une stabilité, atteignant {last_value} Mds DT"





variation = [
    {
        "categorie": cat,
        "texte": clean_variation_text(row['Variation'])
    }
    for cat, (_, row) in zip(['a4', 'a3', 'a2', 'a1'], filtered.iterrows())
]
prefixe ="Finances publiques: "

result = {
    "nom_graphe": "solde_budg",
    "categories": categories,
    "series": [
        {
            "name": "Série 1",
            "values": values
        }
    ],
    "texte_analyse": texte_analyse,
    "titre": titre,
    "grand":grand,
    "grand_titre_prefixe" : prefixe
}


with open(json_output_path, "w", encoding="utf-8") as f:
    json.dump(result, f, ensure_ascii=False, indent=2)

print(" Données extraites avec succès :")
print(json.dumps(result, indent=2, ensure_ascii=False))
try:
    subprocess.run([sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, json_output_path], 
    check=True, cwd=os.path.dirname(MODIFY_SCRIPT))    
    print(" PPT mis à jour avec succès.")
except Exception as e:
    print(f" Erreur PPT : {e}")