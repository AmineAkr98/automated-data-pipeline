import openpyxl
from datetime import datetime
from AnalyseurGeneral import moteur_analyse
from date_config import configurer_dates_francais
configurer_dates_francais()  


fichier = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Inflation\Inflation.xlsx"


ponds = {
    "Produits alimentaires et boissons non alcoolisées": 26.2,
    "Boissons alcoolisées et tabac": 2.8,
    "Articles d'habillement et chaussures": 7.4,
    "Logement, eau, gaz, électricité et autres combustibles": 19.0,
    "Meubles, articles de ménage et entretien courant du foyer": 5.9,
    "Santé": 5.8,
    "Transports": 12.7,
    "Communications": 4.6,
    "Loisirs et culture": 2.1,
    "Enseignement": 3.2,
    "Restaurants et Hôtels": 4.6,
    "Autres biens et services": 5.6,
}


wb = openpyxl.load_workbook(fichier, data_only=True)
ws = wb.active


dates = []
for row in ws.iter_rows(min_row=2):
    date_cell = row[1].value
    if isinstance(date_cell, datetime):
        dates.append(date_cell)

last_date = dates[-1]
last_year_date = last_date.replace(year=last_date.year - 1)

date_key = last_date.strftime("%b-%y").lower()
prev_key = last_year_date.strftime("%b-%y").lower()


actuels = {}
precedents = {}

for row in ws.iter_rows(min_row=2):
    label = str(row[0].value).strip() if row[0].value else None
    date_cell = row[1].value
    valeur = row[2].value
    variation = row[3].value

    if not label or not isinstance(date_cell, datetime):
        continue

    key = date_cell.strftime("%b-%y").lower()

    if key == date_key:
        actuels[label] = {
            "valeur": round(valeur, 1) if isinstance(valeur, (int, float)) else None,
            "variation": round(variation *100, 1) if isinstance(variation, (int, float)) else None
        }
    elif key == prev_key:
        precedents[label] = round(valeur, 1) if isinstance(valeur, (int, float)) else None


ENSEMBLE_act = actuels.get("ENSEMBLE", {}).get("valeur")
ENSEMBLE_prec = precedents.get("ENSEMBLE")

print(actuels)
result = {
    "Annee": last_date.strftime("%B %Y"),
    "annee_prec": last_year_date.strftime("%B %Y"),
    "Variation_ENSEMBLE": ENSEMBLE_act,
    "ENSEMBLE_prec": ENSEMBLE_prec,
    "Variation_ENS_HORS_ENERGIE": actuels.get("ENS. HORS ENERGIE", {}).get("valeur"),
    "ENS_HORS_ENERGIE_prec": precedents.get("ENS. HORS ENERGIE"),
    "top_contributeurs": {
        "variation": round(ENSEMBLE_act - ENSEMBLE_prec, 1) if ENSEMBLE_act and ENSEMBLE_prec else None
    }
}


impacts = []
for label, data in actuels.items():
    if label in ponds and "variation" in data and data["variation"] is not None:
        impact = (ponds[label] / 100) * data["variation"]

        impacts.append((label, impact))


top_4 = sorted(impacts, key=lambda x: abs(x[1]), reverse=True)[:4]
for label, _ in top_4:
    variation = actuels[label]["valeur"]
    ancienne_valeur = precedents.get(label)
    if variation is not None and ancienne_valeur is not None:
        result["top_contributeurs"][label] = [variation, f"var_{ancienne_valeur}"]


from pprint import pprint
print("\n Résultat JSON formaté :")
pprint(result, sort_dicts=False)

print("\n Analyse automatique :\n")
print(moteur_analyse(result, "Inflation"))
