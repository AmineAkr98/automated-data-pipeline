import openpyxl
from datetime import datetime
from collections import defaultdict
import locale
import json
import os
locale.setlocale(locale.LC_TIME, 'fra')
fichier_excel = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\TD.xlsx"
RESULT_PATH = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\analyses_resultats.json"

nb_lignes = 25
seuil_stable = 0.05

wb = openpyxl.load_workbook(fichier_excel, data_only=True)
ws = wb.active

data = []
for row in range(ws.max_row - nb_lignes + 1, ws.max_row + 1):
    date_cell = ws.cell(row=row, column=1).value
    val_cell = ws.cell(row=row, column=2).value
    if isinstance(date_cell, str):
        try:
            date_obj = datetime.strptime("01-" + date_cell, "%d-%B-%Y")
        except:
            continue
    else:
        date_obj = date_cell
    data.append((date_obj, float(val_cell)))

wb.close()

if not data:
    print("Aucune donnée à analyser.")
    exit(2)

dernieres_valeurs = [val for (_, val) in data[-3:]]
dernier_mois, derniere_val = data[-1]

if max(dernieres_valeurs) - min(dernieres_valeurs) <= seuil_stable:
    for i in range(len(data)-1, -1, -1):
        if abs(data[i][1] - derniere_val) > seuil_stable:
            debut_tendance = data[i+1][0]
            valeur_tendance = data[i+1][1]
            break
    else:
        debut_tendance = data[0][0]
        valeur_tendance = data[0][1]
    phrase = f"Le taux directeur affiche une stabilité depuis {debut_tendance.strftime('%B %Y')} autour de {valeur_tendance:.2f}"
else:
    debut_tendance = dernier_mois
    valeur_tendance = derniere_val
    phrase = f"Le taux directeur affiche une variation récente en {dernier_mois.strftime('%B %Y')} de {valeur_tendance:.2f}"

variations = []
val_prec = data[0][1]
for date_i, val_i in data[1:]:
    delta = round(val_i - val_prec, 3)
    if abs(delta) > seuil_stable:
        signe = "hausse" if delta > 0 else "baisse"
        pb = int(delta * 100)
        variations.append((date_i.year, signe, pb, date_i.strftime('%B')))
    val_prec = val_i

groupes = defaultdict(list)
for year, signe, pb, mois in variations:
    groupes[(year, signe)].append((pb, mois))

sous_phrases = []
for (year, signe), items in groupes.items():
    n = len(items)
    details = " et ".join([f"{pb:+}pb en {mois}" for pb, mois in items])
    mot = "hausse" if signe=="hausse" else "baisse"
    pluriel = "s" if n > 1 else ""
    sous_phrases.append(f"{n} {mot}{pluriel} en {year} ({details})")

if sous_phrases:
    phrase += ", après avoir enregistré " + "; ".join(sous_phrases)
fichier_excel = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\TMM.xlsx"
wb = openpyxl.load_workbook(fichier_excel, data_only=True)
ws = wb.active

dernier_row = ws.max_row
val_precedent = ws.cell(row=dernier_row-1, column=2).value
val_actuel = ws.cell(row=dernier_row, column=2).value
date_actuel = ws.cell(row=dernier_row, column=1).value

diff = val_actuel - val_precedent
seuil = 0.02

if diff >= seuil:
    phrase_tmm = f"Le TMM affiche une hausse en {date_actuel.strftime('%B %Y')} ({val_actuel:.2f}%)"
elif diff <= -seuil:
    phrase_tmm = f"Le TMM affiche une baisse en {date_actuel.strftime('%B %Y')} ({val_actuel:.2f}%)"
else:
    phrase_tmm = f"Le TMM,s’est maintenu quasiment au même niveau à fin de {date_actuel.strftime('%B %Y')} ({val_actuel:.2f}%)"

if sous_phrases:
    phrase += ", après avoir enregistré " + "; ".join(sous_phrases)

print(phrase)
print(phrase_tmm)


analyse_finale = phrase + "\n" + phrase_tmm


resultat = {
    "TauxInteret": {
        "nom": "TauxInteret",
        "analyses": analyse_finale
    }
}


if os.path.exists(RESULT_PATH):
    with open(RESULT_PATH, "r", encoding="utf-8") as f:
        try:
            data = json.load(f)
        except json.JSONDecodeError:
            data = {}
else:
    data = {}


data["TauxInteret"] = resultat["TauxInteret"]


with open(RESULT_PATH, "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False, indent=2)

print(f"Analyse sauvegardée dans {RESULT_PATH}")
wb.close()