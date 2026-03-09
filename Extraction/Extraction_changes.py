import pandas as pd
import json
import locale
import subprocess
import sys
import os

try:
    locale.setlocale(locale.LC_TIME, 'fr_FR.UTF-8')
except:
    locale.setlocale(locale.LC_TIME, 'fr_FR')


excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\TauxEchange.xlsx"
output_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\taux_echange.json"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))  

MODIFY_SCRIPT = os.path.join(BASE_DIR, "Modifier_chart.py")
PPTX_TEMPLATE = os.path.join(BASE_DIR, "ContexteMacroéconomique.pptx")
ANALYSES_JSON    = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/analyses_resultats.json"


df = pd.read_excel(excel_path)
df.columns = df.columns.str.strip()
df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
df['Valeur'] = pd.to_numeric(df['Valeur'], errors='coerce')
df = df.dropna(subset=['Date', 'Valeur'])

df['MoisAnnee'] = df['Date'].dt.strftime('%b-%y').str.lower().str.replace('.', '', regex=False)
df['MoisAnnee'] = df['MoisAnnee'].str.replace('mai', 'mai').str.replace('févr', 'fév')
df['DateKey'] = df['Date'].dt.to_period('M')

df = df.sort_values(by='Date')
derniers_mois = df['DateKey'].drop_duplicates().sort_values().iloc[-13:]

categories = []
usd_data = []
eur_data = []

for periode in derniers_mois:
    df_mois = df[df['DateKey'] == periode]
    mois_label = df_mois['Date'].iloc[-1].strftime('%b-%y').lower().replace('.', '')
    mois_label = mois_label.replace('mai', 'mai').replace('févr', 'fév')

    dollar_data = df_mois[df_mois['DEVISE'].str.contains("dollar", case=False)]
    last_dollar = dollar_data.sort_values(by='Date').iloc[-1]['Valeur'] if not dollar_data.empty else None

    euro_data = df_mois[df_mois['DEVISE'].str.contains("euro", case=False)]
    last_euro = euro_data.sort_values(by='Date').iloc[-1]['Valeur'] if not euro_data.empty else None

    if last_dollar is not None and last_euro is not None:
        categories.append(mois_label)
        usd_data.append(round(last_dollar, 2))
        eur_data.append(round(last_euro, 2))
try:
    with open(ANALYSES_JSON, "r", encoding="utf-8") as f:
        analyses_data = json.load(f)
    texte_analyse = analyses_data["Dettes"]["analyses"]
except Exception as e:
    print(f" Impossible de charger l'analyse depuis {ANALYSES_JSON}: {e}")
    texte_analyse = ""


import calendar

def generer_titre_taux_change(categories, usd_data, eur_data):
    """
    Génère un titre macroéconomique pour le taux de change du dinar
    selon l'évolution entre le dernier point et l'avant-dernier.
    """

    if len(usd_data) < 2 or len(eur_data) < 2:
        return "Évolution récente du dinar face aux principales devises"

    
    dernier = categories[-1]
    mois_abbr, annee_abbr = dernier.split("-")

    
    mois_map = {
        "janv": 1, "févr": 2, "mars": 3, "avr": 4, "mai": 5, "juin": 6,
        "juil": 7, "août": 8, "sept": 9, "oct": 10, "nov": 11, "déc": 12
    }

    mois_num = mois_map.get(mois_abbr, None)
    if not mois_num:
        mois_long = mois_abbr  
    else:
        mois_long = calendar.month_name[mois_num].lower()  

    annee = "20" + annee_abbr

    
    diff_usd = usd_data[-1] - usd_data[-2]
    diff_eur = eur_data[-1] - eur_data[-2]

    
    if diff_usd >= 0.1 or diff_eur >= 0.1:
        return f"Dévalorisation du dinar face à l’euro et au dollar en {mois_long} {annee}"

    elif diff_usd <= -0.1 or diff_eur <= -0.1:
        return f"Appréciation du dinar face à l’euro et au dollar en {mois_long} {annee}"

    else:
        return f"Le dinar continue à afficher une résilience face à l’euro et au dollar en {mois_long} {annee}"

titre = generer_titre_taux_change(categories, usd_data, eur_data)


result_json = {
    "nom_graphe": "change",
    "categories": categories,
    "series": [
        {
            "name": "USD/TND",
            "values": usd_data
        },
        {
            "name": "EUR/TND",
            "values": eur_data
        }
    ],
    "titre": titre,
}


with open(output_path, 'w', encoding='utf-8') as f:
    json.dump(result_json, f, ensure_ascii=False, indent=2)

try:
    subprocess.run([sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, output_path], check=True, cwd=os.path.dirname(MODIFY_SCRIPT))
    print(" Mise à jour du PPT terminée.")
except Exception as e:
    print(f" Erreur lors de l'appel de Modifier_chart.py : {e}")