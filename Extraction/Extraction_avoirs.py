import pandas as pd
import json
from pathlib import Path
import subprocess
import sys
import os



def notifier_windows(title):
    
    ps_script = f'''
    [Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] > $null
    $template = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent([Windows.UI.Notifications.ToastTemplateType]::ToastText02)
    $template.GetElementsByTagName("text")[0].AppendChild($template.CreateTextNode("{title}")) > $null
    $toast = [Windows.UI.Notifications.ToastNotification]::new($template)
    $notifier = [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier("Python Script")
    $notifier.Show($toast)
    '''
    subprocess.run(["powershell", "-Command", ps_script])

excel_path = Path(r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\Avoirs.xlsx")
json_output_path = excel_path.with_name("avoirs.json")
BASE_DIR = os.path.dirname(os.path.abspath(__file__))  

MODIFY_SCRIPT = os.path.join(BASE_DIR, "Modifier_chart.py")
PPTX_TEMPLATE = os.path.join(BASE_DIR, "ContexteMacroéconomique.pptx")

df = pd.read_excel(excel_path)


df = df[df["Val/Nb_Jr_Im"] == "En nombre de jours d'importation"]


df["Date"] = pd.to_datetime(df["Date"], dayfirst=True, errors='coerce')
df = df.dropna(subset=["Date"])


df["YearMonth"] = df["Date"].dt.to_period("M")
df_latest = df.sort_values("Date").groupby("YearMonth").last().reset_index()
df_latest = df_latest.sort_values("Date").tail(13)


mois_fr = {
    'January': 'janv', 'February': 'févr', 'March': 'mars', 'April': 'avr',
    'May': 'mai', 'June': 'juin', 'July': 'juil', 'August': 'août',
    'September': 'sept', 'October': 'oct', 'November': 'nov', 'December': 'déc'
}

def format_date_fr(dt):
    mois = mois_fr[dt.strftime("%B")]
    return f"{mois}-{dt.strftime('%y')}"


categories = [format_date_fr(d) for d in df_latest["Date"]]
values = [round(v, 0) for v in df_latest["Valeur"]]


def format_date_long(dt):
    mois = mois_long[mois_fr[dt.strftime("%B")]]
    return f"{mois} {dt.year}"

mois_long = {
    'janv': 'janvier', 'févr': 'février', 'mars': 'mars', 'avr': 'avril',
    'mai': 'mai', 'juin': 'juin', 'juil': 'juillet', 'août': 'août',
    'sept': 'septembre', 'oct': 'octobre', 'nov': 'novembre', 'déc': 'décembre'
}

dernier = values[-1]
avant_dernier = values[-2]

date_titre = format_date_long(df_latest["Date"].iloc[-1])

if dernier > avant_dernier:
    titre = f"Les avoirs en devises affichent une hausse en {date_titre}"
elif dernier < avant_dernier:
    titre = f"Les avoirs en devises affichent une baisse en {date_titre}"
else:
    titre = f"Les avoirs en devises affichent une stabilité en {date_titre}"


result = {
    "nom_graphe": "avoirs",
    "categories": categories,
    "series": [
        {
            "name": "Série 1",
            "values": values
        }
    ],
    "titre": titre,
    }


with open(json_output_path, "w", encoding="utf-8") as f:
    json.dump(result, f, ensure_ascii=False, indent=2)

try:
    subprocess.run([sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, json_output_path], check=True, cwd=os.path.dirname(MODIFY_SCRIPT))
    print(" PPT mis à jour avec succès.")
    notifier_windows(f"Nouvelle courbe générée pour: Avoirs")

except Exception as e:
    print(f" Erreur PPT : {e}")