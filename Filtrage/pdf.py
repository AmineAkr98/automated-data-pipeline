import camelot
import pandas as pd
from tabulate import tabulate
import re
from rapidfuzz import fuzz
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from datetime import datetime
import sys
import logging
import os

if not os.path.exists("logs"):
    os.makedirs("logs")
open("logs/errorMF.log", "w", encoding="utf-8").close()
logging.basicConfig(
    filename="logs/errorMF.log",
    level=logging.ERROR,
    format="%(asctime)s - %(levelname)s - %(message)s",
    encoding="utf-8"
)

pdf_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\Telechargements\MF.pdf"

pages_targets = {
    ("5","6"): [
        "Total Revenue/ Les Ressources Budgetaires",
        "Tax Revenues / Recettes Fiscales"
    ],
    ("8","9"): [
        "Expenditures/Les charges Budgetaires",
        "Rémunération",
        "Les dépenses d'interventions",
        "Les charges de Financement"
    ],
    ("11","12"): [
        "Outstanding Public Debt",
        "Domestic Debt / Dette Intérieure",
        "Foreign Debt / Dette Extérieure",
        "Service de la Dette Publique"
    ],
    ("13","14"): [
        "Hors prets et Avances Nets de Trésor"
    ]
}

mois_nom = sys.argv[1].capitalize()
annee = int(sys.argv[2]) 
def mois_annee_to_date(mois_nom: str, annee: int) -> datetime:
    """
    Convertit le nom du mois en français et l'année en datetime du 1er jour du mois.
    Ex: ("Mars", 2025) -> datetime(2025, 3, 1)
    """
    mois_map = {
        "janvier": 1, "février": 2, "fevrier": 2, "mars": 3, "avril": 4,
        "mai": 5, "juin": 6, "juillet": 7, "août": 8, "aout": 8,
        "septembre": 9, "octobre": 10, "novembre": 11, "décembre": 12, "decembre": 12
    }

    mois_cle = mois_nom.strip().lower()
    if mois_cle not in mois_map:
        raise ValueError(f"Mois inconnu : {mois_nom}")

    numero_mois = mois_map[mois_cle]
    return datetime(annee, numero_mois, 1)

mois_en_map = {
    "Janvier": "january", "Février": "february", "Mars": "march",
    "Avril": "april", "Mai": "mai", "Juin": "june",
    "Juillet": "july", "Août": "august", "Septembre": "september",
    "Octobre": "october", "Novembre": "november", "Décembre": "december"
}
mois_affichage = {
    "Janvier": "janv.",
    "Février": "févr.",
    "Mars": "mars",
    "Avril": "avr.",
    "Mai": "mai",
    "Juin": "juin",
    "Juillet": "juill.",
    "Août": "août",
    "Septembre": "sept.",
    "Octobre": "oct.",
    "Novembre": "nov.",
    "Décembre": "déc."
}
mois_abbr = mois_affichage.get(mois_nom, "").lower()
if not mois_abbr:
    raise Exception(f" Mois inconnu ou mal écrit : '{mois_nom}'")

annee_abr = str(annee)[-2:] 
DatePerso = mois_annee_to_date(mois_nom,annee)
mois_en = mois_en_map.get(mois_nom, "").lower()
if not mois_en:
    raise Exception(f" Mois inconnu ou mal écrit : '{mois_nom}'")

if mois_en.lower() == "january":
    mois_target = mois_en.lower()
else:
    mois_target = f"end {mois_en}".lower()



def trouver_ligne_mois_annee_prec(df, mois_nom: str, annee: int) -> int:
    mois_map = {
        "janvier": 1, "février": 2, "fevrier": 2, "mars": 3, "avril": 4,
        "mai": 5, "juin": 6, "juillet": 7, "août": 8, "aout": 8,
        "septembre": 9, "octobre": 10, "novembre": 11, "décembre": 12, "decembre": 12
    }
    mois_cle = mois_nom.strip().lower()
    if mois_cle not in mois_map:
        raise ValueError(f"Mois inconnu : {mois_nom}")
    mois_num = mois_map[mois_cle]
    annee_prec = annee - 1

    for i in range(len(df)):
        for val in df.iloc[i]:
            if isinstance(val, (datetime, pd.Timestamp)):
                if val.month == mois_num and val.year == annee_prec:
                    print(f"Ligne trouvée pour {mois_nom}-{annee_prec} → index {i}")
                    return i
            else:
                if f"{mois_nom[:3]}-{str(annee_prec)[-2:]}" in str(val).lower():
                    return i
    logging.error(f"Aucune ligne trouvée pour {mois_nom}-{annee_prec}")
    return -1

excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\MIF\MIF.xlsx"

df = pd.read_excel(excel_path, sheet_name="Solde Budgetaire")
date_prec= trouver_ligne_mois_annee_prec(df,mois_nom,annee)+2

def detect_lignes_fuzzy(df, cibles, seuil=90):
    results = []
    for i in range(len(df) - 1):
        ligne = " ".join(df.iloc[i].astype(str)).lower()
        for cible in cibles:
            score = fuzz.partial_ratio(ligne, cible.lower())
            if score >= seuil:
                results.append((cible, i, df.iloc[i].tolist(), df.iloc[i+1].tolist()))
                break
    return results
def detecter_colonne_mois(df, mois_target):
    nb_rows, nb_cols = df.shape
    max_ligne = min(20, nb_rows)

    for i in range(max_ligne):
        for j in range(nb_cols):
            cell = str(df.iloc[i, j]).strip().lower()
            if mois_target in cell or mois_target.replace(" ", "") in cell:
                print(f" Détecté '{mois_target}' à la ligne {i}, colonne {j} (texte complet : '{cell}')")
                return j

    for i in range(max_ligne):
        for j in range(nb_cols - 1):
            fusion = str(df.iloc[i, j]).strip().lower() + " " + str(df.iloc[i, j+1]).strip().lower()
            if mois_target in fusion or mois_target.replace(" ", "") in fusion:
                print(f" Détecté '{mois_target}' via fusion horizontale à la ligne {i}, colonnes {j}-{j+1}")
                return j

    for i in range(max_ligne - 1):
        for j in range(nb_cols - 1):
            fusion = " ".join([
                str(df.iloc[i, j]).strip().lower(), str(df.iloc[i, j+1]).strip().lower(),
                str(df.iloc[i+1, j]).strip().lower(), str(df.iloc[i+1, j+1]).strip().lower()
            ])
            if mois_target in fusion or mois_target.replace(" ", "") in fusion:
                print(f" Détecté '{mois_target}' via fusion 2x2 lignes {i}-{i+1}, colonnes {j}-{j+1}")
                return j

    logging.error(f" '{mois_target}' introuvable dans les lignes 0 à 10.")
    return None

def detecter_colonne_annee(df, annee):
    """
    Détecte la colonne qui correspond à l'année demandée.
    On parcourt uniquement les premières lignes (titres) pour trouver '2025', '2024', etc.
    """
    nb_rows, nb_cols = df.shape
    max_ligne = min(10, nb_rows)

    for i in range(max_ligne):
        for j in range(nb_cols):
            cell = str(df.iloc[i, j]).strip()
            if str(annee) in cell:
                print(f" ✅ Détecté '{annee}' à la ligne {i}, colonne {j} (texte : '{cell}')")
                return j

    logging.error(f"Colonne contenant '{annee}' introuvable dans les lignes d’en-tête.")
    return 0

all_data = []
for pages, lignes_cibles in pages_targets.items():
    donnees_trouvees = False
    for page in pages:
        print(f"\n Analyse de la page {page}")
        tables = camelot.read_pdf(pdf_path, pages=page, flavor='stream')
        if not tables:
            print(f" Aucun tableau détecté sur la page {page}.")
            continue

        df = tables[0].df
        col_index = detecter_colonne_annee(df, annee)
        if col_index is None:
            logging.error(f" Colonne '{annee}' non localisée sur la page {page}.")
            continue

        resultats = detect_lignes_fuzzy(df, lignes_cibles)
        if not resultats:
            logging.error(f" ⚠️ L'année est trouvée mais aucune ligne cible sur la page {page}. On continue à la page suivante.")
            continue

        for titre, ligne_index, ligne_val, ligne_suiv in resultats:
            val = ligne_val[col_index] if col_index < len(ligne_val) else None
            pct = ligne_suiv[col_index] if col_index < len(ligne_suiv) else None
            val_prec = ligne_val[col_index + 1] if col_index + 1 < len(ligne_val) else None
            pct_prec = ligne_suiv[col_index +1] if col_index + 1 < len(ligne_suiv) else None


            all_data.append({
                "page": page,
                "titre": titre,
                "ligne_index": ligne_index,
                "valeur": val,
                "pourcentage": pct,
                "valeur_ancienne": val_prec,
                "pourcentage_ancienne": pct_prec,
            })
            print(f" {titre} Ligne {ligne_index} | Valeur: {val} | %: {pct} | Ancienne: {val_prec}")

        donnees_trouvees = True
        break

    if not donnees_trouvees:
        logging.error(f" ⚠️ Aucune donnée trouvée pour les lignes cibles {lignes_cibles} dans les pages {pages}")

print("\n Données extraites :")
print(tabulate(all_data, headers="keys"))

def safe_float(val):
    try:
        val = str(val)
        val = val.replace("\xa0", "")   
        val = val.replace(",", ".")        
        val = val.replace("%", "")     
        val = val.replace(" ", "")      
        return float(val.strip()) if val.strip() else None
    except:
        return None
aujourd_hui = datetime.today().date()

excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\MIF\MIF.xlsx"

wb = load_workbook(excel_path)

sheet_name = "Recette"
if sheet_name not in wb.sheetnames:
    ws = wb.create_sheet(sheet_name)
else:
    ws = wb[sheet_name]

next_row = ws.max_row + 1 if ws.max_row > 1 else 2

recettes = next((d for d in all_data if d["page"] in ("5", "6") and "ressources" in d["titre"].lower()), None)
recettes_fiscales = next((d for d in all_data if d["page"] in ("5", "6") and "fiscales" in d["titre"].lower()), None)

if recettes and recettes_fiscales:
    print("\n Données détectées pour la feuille 'Recette'")

    recettes_val = safe_float(recettes["valeur"])
    recettes_var = safe_float(recettes["pourcentage"])
    fiscales_val = safe_float(recettes_fiscales["valeur"])
    fiscales_var = safe_float(recettes_fiscales["pourcentage"])
    part_percent = (fiscales_val / recettes_val * 100) if recettes_val else None
    recettes_prec = safe_float(recettes["valeur_ancienne"])
    fiscales_prec = safe_float(recettes_fiscales["valeur_ancienne"])
    if recettes_var is None and recettes_val is not None and recettes_prec is not None:
        recettes_var = (recettes_val - recettes_prec) / abs(recettes_prec)*100

    if fiscales_var is None and fiscales_val is not None and fiscales_prec is not None:
        fiscales_var = (fiscales_val - fiscales_prec) / abs(fiscales_prec)*100

    print(f" Recettes : {recettes_val}")
    print(f" Variation : {recettes_var}")
    print(f" Fiscales : {fiscales_val}")
    print(f" Part % : {part_percent}")
    print(f" Var Fiscale : {fiscales_var}")

    ws.cell(row=next_row, column=1, value=DatePerso).number_format = "mmm-yy"
    ws.cell(row=next_row, column=2, value=recettes_val)
    cell_var_rec = ws.cell(row=next_row, column=3, value=recettes_var / 100 if recettes_var is not None else None)
    cell_var_rec.number_format = '0.0%' 
    if recettes_prec is not None:         
        ws.cell(row=date_prec, column=2, value=recettes_prec)

    ws.cell(row=next_row, column=4, value=fiscales_val)
    ws.cell(row=next_row, column=5, value=part_percent / 100 if part_percent is not None else None).number_format = '0.0%'
    cell_var_fisc = ws.cell(row=next_row, column=6, value=fiscales_var / 100 if fiscales_var is not None else None)
    cell_var_fisc.number_format = '0.0%' 
    if fiscales_prec is not None:     
        ws.cell(row=date_prec, column=4, value=fiscales_prec)

else:
    logging.error(" Les données pour 'Recettes' ou 'Recettes fiscales' sont manquantes dans all_data.")





sheet_name = "Charges"
if sheet_name not in wb.sheetnames:
    ws = wb.create_sheet(sheet_name)
else:
    ws = wb[sheet_name]

next_row = ws.max_row + 1 if ws.max_row > 1 else 2

charges_budget = next((d for d in all_data if d["page"] in ("8", "9") and "charges" in d["titre"].lower()), None)
remuneration = next((d for d in all_data if d["page"] in ("8", "9") and "rému" in d["titre"].lower()), None)
intervention = next((d for d in all_data if d["page"] in ("8", "9") and "intervention" in d["titre"].lower()), None)
financement = next((d for d in all_data if d["page"] in ("8", "9") and "financement" in d["titre"].lower()), None)


if all([charges_budget, remuneration, intervention, financement]):
    
    v1 = safe_float(charges_budget["valeur"])
    p1 = safe_float(charges_budget["pourcentage"])
    v1_prec = safe_float(charges_budget["valeur_ancienne"])

    v2 = safe_float(remuneration["valeur"])
    p2 = safe_float(remuneration["pourcentage"])
    v2_prec = safe_float(remuneration["valeur_ancienne"])

    v3 = safe_float(intervention["valeur"])
    p3 = safe_float(intervention["pourcentage"])
    v3_prec = safe_float(intervention["valeur_ancienne"])

    v4 = safe_float(financement["valeur"])
    p4 = safe_float(financement["pourcentage"])
    v4_prec = safe_float(financement["valeur_ancienne"])

    if p1 is None and v1 is not None and v1_prec is not None:
        p1 = (v1 - v1_prec) / abs(v1_prec) *100

    if p2 is None and v2 is not None and v2_prec is not None:
        p2 = (v2 - v2_prec) / abs(v2_prec) *100

    if p3 is None and v3 is not None and v3_prec is not None:
        p3 = (v3 - v3_prec) / abs(v3_prec) *100

    if p4 is None and v4 is not None and v4_prec is not None:
        p4 = (v4 - v4_prec) / abs(v4_prec) *100
    ws.cell(row=next_row, column=1, value=DatePerso).number_format = "mmm-yy"           
    ws.cell(row=next_row, column=2, value=v1)                    
    ws.cell(row=next_row, column=3, value=p1 / 100 if p1 else None).number_format = '0.0%'
    if v1_prec is not None:    
        ws.cell(row=date_prec, column=2, value=v1_prec)                    

    ws.cell(row=next_row, column=4, value=v2)                     
    ws.cell(row=next_row, column=5, value=p2 / 100 if p2 else None).number_format = '0.0%'
    if v2_prec is not None:    
        ws.cell(row=date_prec, column=4, value=v2_prec)                     

    ws.cell(row=next_row, column=6, value=v3)                     
    ws.cell(row=next_row, column=7, value=p3 / 100 if p3 else None).number_format = '0.0%'
    if v3_prec is not None:    
        ws.cell(row=date_prec, column=6, value=v3_prec)                     

    ws.cell(row=next_row, column=8, value=v4)                     
    ws.cell(row=next_row, column=9, value=p4 / 100 if p4 else None).number_format = '0.0%'
    if v4_prec is not None:    
        ws.cell(row=date_prec, column=8, value=v4_prec)                     

else:
    logging.error(" Données manquantes pour la feuille 'Charges'.")






sheet_name = "Dettes"

if sheet_name not in wb.sheetnames:
    ws = wb.create_sheet(sheet_name)
else:
    ws = wb[sheet_name]

next_row = ws.max_row + 1 if ws.max_row > 1 else 2

dettes_data = [d for d in all_data if d["page"] in ("11", "12")]

dette_etat = next((d for d in dettes_data if "outstanding" in d["titre"].lower()), None)
dette_service = next((d for d in dettes_data if "service" in d["titre"].lower()), None)
dette_interieure = next((d for d in dettes_data if "intérieure" in d["titre"].lower()), None)
dette_exterieure = next((d for d in dettes_data if "extérieure" in d["titre"].lower()), None)

def write_percentage(ws, row, col, value):
    if value is not None:
        ws.cell(row=row, column=col, value=value / 100)
        ws.cell(row=row, column=col).number_format = '0.0%'

def write_variation(ws, row, col, current, previous):
    if current is not None and previous:
        variation = (current - previous) / abs(previous)
        ws.cell(row=row, column=col, value=variation)
        ws.cell(row=row, column=col).number_format = '0.0%'

ws.cell(row=next_row, column=1, value=DatePerso).number_format = "mmm-yy"

if dette_etat:
    val = safe_float(dette_etat["valeur"])
    pct = safe_float(dette_etat["pourcentage"])
    prec = safe_float(dette_etat["valeur_ancienne"])
    ws.cell(row=next_row, column=2, value=val)
    write_percentage(ws, next_row, 3, pct)
    write_variation(ws, next_row, 4, val, prec)
    if prec is not None:
        ws.cell(row=date_prec, column=2, value=prec)

if dette_interieure:
    val = safe_float(dette_interieure["valeur"])
    pct = safe_float(dette_interieure["pourcentage"])
    prec = safe_float(dette_interieure["valeur_ancienne"])
    pct_prec = safe_float(dette_interieure["pourcentage_ancienne"])

    ws.cell(row=next_row, column=5, value=val)

    if pct is None and dette_etat:
        etat_val = safe_float(dette_etat["valeur"])
        if etat_val:
            pct = (val / etat_val) * 100
    write_percentage(ws, next_row, 6, pct)

    write_variation(ws, next_row, 7, val, prec)
    if prec is not None:
        ws.cell(row=date_prec, column=5, value=prec)
    if pct_prec is not None:
        write_percentage(ws, date_prec, 6, pct_prec)

if dette_exterieure:
    val = safe_float(dette_exterieure["valeur"])
    pct = safe_float(dette_exterieure["pourcentage"])
    prec = safe_float(dette_exterieure["valeur_ancienne"])
    ws.cell(row=next_row, column=8, value=val)
    pct_prec = safe_float(dette_exterieure["pourcentage_ancienne"])

    if pct is None and dette_etat:
        etat_val = safe_float(dette_etat["valeur"])
        if etat_val:
            pct = (val / etat_val) * 100
    write_percentage(ws, next_row, 9, pct)

    write_variation(ws, next_row, 10, val, prec)
    if prec is not None:
        ws.cell(row=date_prec, column=8, value=prec)
    if pct_prec is not None:
        write_percentage(ws, date_prec, 9, pct_prec)
if dette_service:
    val = safe_float(dette_service["valeur"])
    prec = safe_float(dette_service["valeur_ancienne"])
    ws.cell(row=next_row, column=11, value=val)
    write_percentage(ws, next_row, 12, safe_float(dette_service["pourcentage"]))
    if prec is not None:
        ws.cell(row=date_prec, column=11, value=prec)


sheet_name = "Solde Budgetaire"
if sheet_name not in wb.sheetnames:
    ws = wb.create_sheet(sheet_name)
else:
    ws = wb[sheet_name]

solde_data = next((d for d in all_data if d["page"] in ("13", "14")), None)

if solde_data:
    valeur = safe_float(solde_data["valeur"])
    pourcentage = safe_float(solde_data["pourcentage"])
    valeur_prec = safe_float(solde_data["valeur_ancienne"])

    variation = ((valeur - valeur_prec) / abs(valeur_prec)) if valeur is not None and valeur_prec is not None else None

    next_row = ws.max_row + 1 if ws.max_row > 1 else 2
    ws.cell(row=next_row, column=1, value=DatePerso).number_format = "mmm-yy"
    ws.cell(row=next_row, column=2, value=valeur)
    ws.cell(row=next_row, column=3, value=pourcentage / 100 if pourcentage is not None else None)
    ws.cell(row=next_row, column=4, value=variation if variation is not None else None)

    ws.cell(row=next_row, column=3).number_format = '0.00%'
    ws.cell(row=next_row, column=4).number_format = '0.00%'
    if valeur_prec is not None:
        ws.cell(row=date_prec, column=2, value=valeur_prec)

    print(f" Données enregistrées dans la feuille 'Solde Budgetaire' à la ligne {next_row}")
else:
    logging.error(" Aucune donnée trouvée pour 'Solde Budgetaire' dans la page 13.")
    sys.exit(1)

wb.save(excel_path)
wb.close()
