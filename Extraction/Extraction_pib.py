import pandas as pd
import json
import subprocess
import sys
import re
import os

EXCEL_PATH = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/INSData/PIB/PIB.xlsx"
EXCEL_PATHCH = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/INSData/Chomage/Chomage.xlsx"
EXCEL_PATHIN = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/INSData/Inflation/Inflation.xlsx"

OUT_PATH = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/INSData/PIB/pib.json"
ANALYSES_JSON = r"C:/Users/Dell 6540/chatbotMacroEco/ChatBot/dashboard-macro/public/Data/analyses_resultats.json"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))  

MODIFY_SCRIPT = os.path.join(BASE_DIR, "Modifier_chart.py")
PPTX_TEMPLATE = os.path.join(BASE_DIR, "ContexteMacroéconomique.pptx")

df = pd.read_excel(EXCEL_PATH, sheet_name="PIB", names=["Date", "Valeur"])
df = df.dropna(subset=["Date", "Valeur"])


def convert_to_percent(val):
    try:
        val_float = float(val)
        percent = round(val_float * 100, 1)
        return f"{percent}".replace('.', ',') + "%"
    except:
        return "0,0%"

df["Valeur"] = df["Valeur"].apply(convert_to_percent)


last_date = df.iloc[-1]["Date"]
pattern_annuel = re.match(r"Annuel-(\d{4})", str(last_date))
pattern_trim = re.match(r"^(T[1-4])-(\d{4})", str(last_date))

filtered_df = pd.DataFrame()

if pattern_annuel:
    year = int(pattern_annuel.group(1))
    target_years = [f"Annuel-{year - i}" for i in range(3, -1, -1)]
    filtered_df = df[df["Date"].isin(target_years)]

elif pattern_trim:
    trim = pattern_trim.group(1)
    year = int(pattern_trim.group(2))
    target_dates = [f"{trim}-{year - i}" for i in range(3, -1, -1)]
    filtered_df = df[df["Date"].isin(target_dates)]


categories = []
values = []

for _, row in filtered_df.iterrows():
    date = str(row["Date"])
    val = row["Valeur"]

    
    label = date.replace("Annuel-", "") if "Annuel-" in date else date
    categories.append(label)
    values.append(val)



last_value_text = values[-1]
last_category = categories[-1]


try:
    last_value_num = float(last_value_text.replace("%", "").replace(",", "."))
except:
    last_value_num = 0.0


def convert_category_to_phrase(cat: str) -> str:
    if "-" not in cat:
        return f"en {cat}"

    period, year = cat.split("-")

    mapping = {
        "T1": "au premier trimestre",
        "T2": "au deuxième trimestre",
        "T3": "au troisième trimestre",
        "T4": "sur l'année"
    }

    if period in mapping:
        return f"{mapping[period]} {year}"
    return cat


category_phrase = convert_category_to_phrase(last_category)

df_inf = pd.read_excel(EXCEL_PATHIN)   


df_inf = df_inf[df_inf["Produits"] == "ENSEMBLE"]


df_inf = df_inf.sort_values(by="Date")


dernier_inf = df_inf["Valeur"].iloc[-1]
avant_dernier_inf = df_inf["Valeur"].iloc[-2]
print("Mot inflartion =", dernier_inf, avant_dernier_inf)

if dernier_inf > avant_dernier_inf:
    mot_inflation = "d'inflation"
else:
    mot_inflation = "désinflationniste"

df_ch = pd.read_excel(EXCEL_PATHCH)


dernier_ch = df_ch.iloc[-1, 1]
avant_dernier_ch = df_ch.iloc[-2, 1]
print("Mot chômage =", dernier_ch ,avant_dernier_ch)

if dernier_ch > avant_dernier_ch:
    mot_chomage = "hausse"
else:
    mot_chomage = "baisse"


if last_value_num > 0:
    titre = f"Une croissance de {last_value_text} {category_phrase}"
    grand = f"la Tunisie a enregistré une croissance de {last_value_text} {category_phrase}, dans un contexte {mot_inflation} et de {mot_chomage} du chômage"
elif last_value_num == 0:
    titre = f"Une stabilité de {last_value_text} {category_phrase}"
    grand = f"la Tunisie a enregistré une stabilité de {last_value_text} {category_phrase}, dans un contexte (ici) et de {mot_chomage} du chômage"

else:
    
    titre = f"Un recul de {last_value_text} {category_phrase}"
    grand = f"la Tunisie a enregistré une décroissance de {last_value_text} {category_phrase}, dans un contexte (ici) et de {mot_chomage} du chômage"


try:
    with open(ANALYSES_JSON, "r", encoding="utf-8") as f:
        analyses_data = json.load(f)
    texte_analyse = analyses_data["pib"]["analyses"]
except Exception as e:
    print(f" Analyse non chargée : {e}")
    texte_analyse = ""
prefixe ="Contexte macro-économique: "


result = {
    "nom_graphe": "pib",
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


with open(OUT_PATH, "w", encoding="utf-8") as f:
    json.dump(result, f, ensure_ascii=False, indent=2)
print(f" JSON sauvegardé dans : {OUT_PATH}")


try:
    subprocess.run([sys.executable, MODIFY_SCRIPT, PPTX_TEMPLATE, OUT_PATH], check=True, cwd=os.path.dirname(MODIFY_SCRIPT))
    print(" PPT mis à jour avec succès.")
except Exception as e:
    print(f" Erreur PPT : {e}")
