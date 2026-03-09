import pandas as pd
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import time
from calendar import month_name
import os
import gc
import sys
from openpyxl.styles import Font
from fuzzywuzzy import fuzz
from openpyxl.styles import Font, PatternFill
from openpyxl.styles import Alignment
import re
import logging

if not os.path.exists("logs"):
    os.makedirs("logs")
open("logs/errorBalance.log", "w", encoding="utf-8").close()
logging.basicConfig(
    filename="logs/errorBalance.log",
    level=logging.ERROR,
    format="%(asctime)s - %(levelname)s - %(message)s",
    encoding="utf-8"
)
mois_nom =sys.argv[1].capitalize()    
annee =int(sys.argv[2]) 
mois_fr_to_num = {
    "Janvier": 1, "Février": 2, "Mars": 3, "Avril": 4,
    "Mai": 5, "Juin": 6, "Juillet": 7, "Août": 8,
    "Septembre": 9, "Octobre": 10, "Novembre": 11, "Décembre": 12
}

if mois_nom not in mois_fr_to_num:
    raise ValueError(f" Mois '{mois_nom}' invalide. Choisissez un mois français correct.")

mois = mois_fr_to_num[mois_nom]
mois_num = str(mois)
annee_courte = str(annee)[-2:]
date_val = datetime(annee, mois, 1) 

if mois == 12:
    v1, v1c = f"Année{annee-1}", f"Année{int(annee_courte)-1}"
    v2, v2c = f"Année{annee}",   f"Année{annee_courte}"
else:
    v1, v1c = f"{mois_num}mois{annee-1}", f"{mois_num}mois{int(annee_courte)-1}"
    v2, v2c = f"{mois_num}mois{annee}",   f"{mois_num}mois{annee_courte}"


date_formats = [
    date_val.strftime("%d/%m/%Y"),   
    date_val.strftime("%d/%m/%y"),   
    date_val.strftime("%m/%Y"),      
    date_val.strftime("%Y-%m"),      
    date_val.strftime("%b-%y").lower(), 
    date_val.strftime("%b %y").lower(), 
    date_val.strftime("%b/%y").lower(), 
    date_val.strftime("%b %Y").lower(),  
    date_val.strftime("%B-%Y").lower(),  
    date_val.strftime("%B %Y").lower(),  
    str(date_val.date()),              
]
date_val_annee_prec = datetime(annee - 1, mois, 1)

date_formats_annee_prec = [
    date_val_annee_prec.strftime("%d/%m/%Y"), 
    date_val_annee_prec.strftime("%d/%m/%y"), 
    date_val_annee_prec.strftime("%m/%Y"),     
    date_val_annee_prec.strftime("%Y-%m"),     
    date_val_annee_prec.strftime("%b-%y").lower(),
    date_val_annee_prec.strftime("%b %y").lower(), 
    date_val_annee_prec.strftime("%b/%y").lower(), 
    date_val_annee_prec.strftime("%b %Y").lower(), 
    date_val_annee_prec.strftime("%B-%Y").lower(), 
    date_val_annee_prec.strftime("%B %Y").lower(), 
    str(date_val_annee_prec.date()),             
]
der_mois =["année", "annee"]
mois_avec_num=f"{mois_num} mois"
terms_prec = [v1, v1c,mois_avec_num,mois_nom] + date_formats_annee_prec 
terms_act  = [v2, v2c,mois_avec_num,mois_nom] + date_formats
fautes_prec = [v1, v1c]
fautes_act = [v2, v2c]

def est_annee_proche(val: str, cible: str) -> bool:
    val = val.strip().lower().replace(" ", "")
    cible = cible.strip().lower().replace(" ", "")

    if not val or not cible:
        return False

    fuzzy_score = fuzz.ratio(val, cible)
    car_val = val[-1]
    car_cible = cible[-1]

    return fuzzy_score >= 80 and car_val == car_cible

def nettoyer_cellule_date(cell):
    """Nettoie une cellule en supprimant l'heure si présente, sans planter sur les types non-str."""
    cell_str = str(cell).strip()  
    return re.sub(r"\s*00:00:00", "", cell_str)

fichier = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\Telechargements\Balance.xlsx"
fichier_cible = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Balance\Balance.xlsx"

def Balance():
    with pd.ExcelFile(fichier) as xl:
        feuilles = xl.sheet_names

        if "Globale" in feuilles:
            df = xl.parse("Globale", header=None)
        elif "Ensemble" in feuilles:
            df = xl.parse("Ensemble", header=None)
        else:
            logging.error(" Feuille 'Globale' ou 'Ensemble' introuvable.")
            sys.exit(1)

        def chercher_ligne(terme):
            for idx, row in df.iterrows():
                for col in row:
                    if isinstance(col, str) and terme.lower() in col.lower():
                        return idx
            logging.error(f" Ligne '{terme}' introuvable.")
            sys.exit(1)
        ligne_ensemble = df[df.apply(lambda row: row.astype(str).str.contains("ENSEMBLE", case=False).any(), axis=1)].index
        if ligne_ensemble.empty:
            logging.error(" 'ENSEMBLE' introuvable.")
            sys.exit(1)
        ligne_ensemble = ligne_ensemble[0]


        valeur_md_pos = None
        for i in range(df.shape[0]):
            for j in range(df.shape[1]):
                val = str(df.iat[i, j]).strip().lower()
                if "valeur en md" in val:
                    valeur_md_pos = (i, j)
                    break
            if valeur_md_pos:
                break

        if valeur_md_pos is None:
            logging.error(" 'Valeur en MD' non trouvée.")
            sys.exit(1)

        ligne_valeur_md, col_depart = valeur_md_pos
        col_prec = col_act = None
        ligne_limite = min(ligne_valeur_md + 10, df.shape[0])

        for row in range(ligne_valeur_md, ligne_limite):
            for col in range(col_depart + 1, df.shape[1]):
                cell = str(df.iat[row, col]).lower().replace(" ", "")
                if col_prec is None and any(nettoyer_cellule_date(cell) == k.lower().replace(" ", "") for k in terms_prec):
                    print(f" col_prec détecté (strict) : {cell}")
                    col_prec = col

                if col_act is None and any(nettoyer_cellule_date(cell) == k.lower().replace(" ", "") for k in terms_act):
                    print(f" col_act détecté (strict) : {cell}")
                    col_act = col

            if col_prec is not None and col_act is not None:
                break


        if col_prec is None:
            print(" Fallback fuzzy pour col_prec...")
            for row in range(ligne_valeur_md, ligne_limite):
                for col in range(col_depart + 1, df.shape[1]):
                    cell = str(df.iat[row, col]).strip().replace(" ", "").lower()

                    if any(est_annee_proche(cell, f.lower().replace(" ", "")) for f in fautes_prec):
                        col_prec = col
                        print(f" col_prec détecté (fuzzy) : [{row},{col}] = {cell}")
                        break
                if col_prec is not None:
                    break


            if col_prec is None:
                logging.error(f" Impossible de détecter la colonne de l’année précédente ({annee-1}) même en mode fuzzy.")
                sys.exit(1)

        if col_act is None:
            print(" Fallback fuzzy pour col_act...")
            for row in range(ligne_valeur_md, ligne_limite):
                for col in range(col_depart + 1, df.shape[1]):
                    cell = str(df.iat[row, col]).strip().replace(" ", "").lower()

                    if any(est_annee_proche(cell, f.lower().replace(" ", "")) for f in fautes_act):
                        col_act = col
                        print(f" col_act détecté (fuzzy) : [{row},{col}] = {cell}")
                        break
                if col_act is not None:
                    break


            if col_act is None:
                logging.error(f" Impossible de détecter la colonne de l’année actuelle ({annee}) même en mode fuzzy.")
                sys.exit(1)
        ligne_export = chercher_ligne("Exportations")
        ligne_import = chercher_ligne("Importations")
        ligne_solde = chercher_ligne("Solde") 
        val_export = df.iat[ligne_export, col_act]
        val_import = df.iat[ligne_import, col_act]
        val_solde = df.iat[ligne_solde, col_act]
        val_export_prec = df.iat[ligne_export, col_prec]
        val_import_prec = df.iat[ligne_import, col_prec]
        val_solde_prec = df.iat[ligne_solde, col_prec]


    try:
        with open(fichier_cible, "a"):
            pass
    except PermissionError:
        raise Exception(" Le fichier est ouvert. Fermez-le pour continuer.")


    wb = load_workbook(fichier_cible)
    if "Balance" not in wb.sheetnames:
        logging.error(" La feuille 'Balance' est introuvable dans le fichier cible.")
        sys.exit(1)
    ws = wb["Balance"]
    next_row = ws.max_row + 1
    titre = f"{mois_nom} {annee}"
    ws.cell(row=next_row, column=1, value=titre)


    ws.merge_cells(start_row=next_row, start_column=1, end_row=next_row, end_column=4)


    cell = ws.cell(row=next_row, column=1)
    cell.value = f"{mois_nom} {annee}"


    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center")

    var_exp = None
    try:
        v11 = float(str(val_export).replace(',', '.'))
        v22 = float(str(val_export_prec).replace(',', '.'))
        var_exp = (v11 - v22) / abs(v22) if v22 != 0 else None
    except:
        var_exp = None
    ws.cell(row=next_row +1, column=1, value="Exportations")
    cell_date = ws.cell(row=next_row + 1, column=2, value=date_val)
    cell_date.number_format = "mmm-yy"
    cell_export = ws.cell(row=next_row +1, column=3)
    cell_export.value = val_export
    cell_export.number_format = '0.0'
    cell_taux = ws.cell(row=next_row +1, column=4)
    cell_taux.value = var_exp
    cell_taux.number_format = '0.0%'


    var_imp = None
    try:
        v11 = float(str(val_import).replace(',', '.'))
        v22 = float(str(val_import_prec).replace(',', '.'))
        var_imp = (v11 - v22) / abs(v22) if v22 != 0 else None
    except:
        var_imp = None
    ws.cell(row=next_row + 2, column=1, value="Importations")
    cell_date = ws.cell(row=next_row + 2, column=2, value=date_val)
    cell_date.number_format = "mmm-yy"   
    cell_import = ws.cell(row=next_row + 2, column=3)
    cell_import.value = val_import
    cell_import.number_format = '0.0'
    cell_import = ws.cell(row=next_row + 2, column=4)
    cell_import.value = var_imp
    cell_import.number_format = '0.0%'



    var_solde = None

    try:
        v11 = float(str(val_solde).replace(',', '.'))
        v22 = float(str(val_solde_prec).replace(',', '.'))
        var_solde = (v11 - v22) / abs(v22) if v22 != 0 else None
    except:
        var_imp = None
    ws.cell(row=next_row + 3, column=1, value="Solde")
    cell_date = ws.cell(row=next_row + 3, column=2, value=date_val)
    cell_date.number_format = "mmm-yy"   
    cell_solde = ws.cell(row=next_row + 3, column=3)
    cell_solde.value = val_solde
    cell_solde.number_format = '0.0'
    cell_solde = ws.cell(row=next_row + 3, column=4)
    cell_solde.value = var_solde
    cell_solde.number_format = '0.0%'

    taux_couverture = val_export / val_import
    taux_couverture_prec = val_export_prec / val_import_prec
    taux = taux_couverture - taux_couverture_prec
    ws.cell(row=next_row + 4, column=1, value="Taux de Couverture")
    cell_date = ws.cell(row=next_row + 4, column=2, value=date_val)
    cell_date.number_format = "mmm-yy"
    cell_taux = ws.cell(row=next_row + 4, column=3)
    cell_taux.value = taux_couverture
    cell_taux.number_format = '0.0%'
    cell_taux = ws.cell(row=next_row + 4, column=4)
    cell_taux.value = taux
    cell_taux.number_format = '0.0%'





    wb.save(fichier_cible)
    gc.collect()




GSA_PRODUCTS = [
    "Agriculture et Ind. Agro. Alim.",
    "Energie et Lubrifiants",
    "Mines, Phosphates et Derivés",
    "Textiles, Habillements et cuirs",
    "Industries Mécaniques et Elect."
]

def chercher_ligne_fuzzy(df, mot_cle, start_row, seuil=70):
    """
    Cherche à partir de start_row jusqu'à la fin, dans TOUTES les colonnes,
    la première ligne dont AU MOINS une cellule fuzzy‐matche mot_cle à >= seuil.
    """
    for i in range(start_row, df.shape[0]):
        for val in df.iloc[i]:
            if isinstance(val, str):
                score = fuzz.partial_ratio(val.lower(), mot_cle.lower())
                if score >= seuil:
                    return i
    logging.error(f" Mot-clé '{mot_cle}' introuvable à partir de la ligne {start_row}.")
    sys.exit(1)
def chercher_ligne_fuzzy_colA(df, mot_cle, start_row, seuil=70):

    for i in range(start_row, df.shape[0]):
        val = df.iloc[i, 1]
        if isinstance(val, str):
            score = fuzz.partial_ratio(val.lower(), mot_cle.lower())
            if score >= seuil:
                return i

    for i in range(start_row, df.shape[0]):
        for j in range(df.shape[1]):
            val = df.iat[i, j]
            if isinstance(val, str):
                score = fuzz.partial_ratio(val.lower(), mot_cle.lower())
                if score >= seuil:
                    return i
    logging.error(f" Mot-clé '{mot_cle}' introuvable à partir de la ligne {start_row}.")
    sys.exit(1)

def GSA():


    with pd.ExcelFile(fichier) as xl:
        if "GSA" not in xl.sheet_names:
            logging.error(" Feuille 'GSA' introuvable.")
            sys.exit(1)
        df = xl.parse("GSA", header=None)



    col_export = None
    ligne_export = chercher_ligne_fuzzy(df, "Exportations",0)
    for row in range(min(20, df.shape[0])):
        for col in range(df.shape[1]):
            if "exportations" in str(df.iat[row, col]).strip().lower():
                col_export = col
                break
        if col_export is not None:
            break
    if col_export is None:
        logging.error(" Colonne 'Exportations' non trouvée.")
        sys.exit(1)

    print(f"'Exportations' en colonne {col_export}")


    debut, fin = max(0, col_export-3), min(df.shape[1], col_export+5)


    col_prec = col_act = None
    for row in range(ligne_export,df.shape[0]):
        for col in range(debut, fin):
            cell = str(df.iat[row, col]).lower().replace(" ", "")
            if col_prec is None and any(nettoyer_cellule_date(cell) == k.lower().replace(" ", "") for k in terms_prec):
                col_prec = col
            if col_act  is None and any(nettoyer_cellule_date(cell) == k.lower().replace(" ", "") for k in terms_act):
                col_act = col
        if col_prec is not None and col_act is not None:
            break

    if col_prec is None:
        print(" Fallback fuzzy pour col_prec...")
        for row in range(ligne_export,df.shape[0]):
            for col in range(debut, fin):
                cell = str(df.iat[row, col]).strip().replace(" ", "").lower()

                if any(est_annee_proche(cell, f.lower().replace(" ", "")) for f in fautes_prec):
                    col_prec = col
                    print(f" col_prec détecté (fuzzy) : [{row},{col}] = {cell}")
                    break
            if col_prec is not None:
                break


        if col_prec is None:
            logging.error(f" Impossible de détecter la colonne de l’année précédente ({annee-1}) même en mode fuzzy.")
            sys.exit(1)

    if col_act is None:
        print(" Fallback fuzzy pour col_act...")
        for row in range(ligne_export,df.shape[0]):
            for col in range(debut, fin):
                cell = str(df.iat[row, col]).strip().replace(" ", "").lower()

                if any(est_annee_proche(cell, f.lower().replace(" ", "")) for f in fautes_act):
                    col_act = col
                    print(f" col_act détecté (fuzzy) : [{row},{col}] = {cell}")
                    break
            if col_act is not None:
                break


        if col_act is None:
            logging.error(f" Impossible de détecter la colonne de l’année actuelle ({annee}) même en mode fuzzy.")
            sys.exit(1)

    wb = load_workbook(fichier_cible)
    if "GSA" in wb.sheetnames:
        ws = wb["GSA"]

        for r in range(2, ws.max_row+1):
            for c in (2,3,4):
                ws.cell(row=r, column=c).value = None
    else:
        ws = wb.create_sheet("GSA")

        ws.cell(row=1, column=1).value = "Produits"
        ws.cell(row=1, column=2).value = f"{mois_nom} {annee-1}"
        ws.cell(row=1, column=3).value = f"{mois_num}/{annee}"
        ws.cell(row=1, column=4).value = "Variation"


    for idx, prod in enumerate(GSA_PRODUCTS, start=2):

        ws.cell(row=idx, column=1).value = prod


        cell_date = ws.cell(row=idx, column=2, value=date_val)
        cell_date.number_format = "mmm-yy"

        ligne = chercher_ligne_fuzzy_colA(df, prod, start_row=ligne_export)

        val1 = df.iat[ligne, col_prec]
        val2 = df.iat[ligne, col_act]
        print(f"{prod}  ligne {ligne} | val1={val1}, val2={val2}")


        c1 = ws.cell(row=idx, column=3)
        c1.value = val1
        c1.number_format = '0.0'
        c1.font = Font(bold=True)


        c2 = ws.cell(row=idx, column=4)
        c2.value = val2
        c2.number_format = '0.0'
        c2.font = Font(bold=True)


        try:
            v11 = float(str(val1).replace(',', '.'))
            v22 = float(str(val2).replace(',', '.'))
            var = (v22 - v11) / abs(v11) if v11 != 0 else None
        except:
            var = None

        c3 = ws.cell(row=idx, column=5)
        c3.value = var
        c3.number_format = '0.0%'
        c3.font = Font(bold=True)

    wb.save(fichier_cible)
    print(" GSA avec décalage + date insérée.")



PRODUCTS = [
        "ALIMENTATION",
        "MAT.1ére & DEMI-PRODUITS",
        "BIENS D'EQUIPEMENT",
        "BIENS DE CONSOMMATION",
        "ENERGIE"
    ]

def GP():


    with pd.ExcelFile(fichier) as xl:
        if "GP" not in xl.sheet_names:
            logging.error(" Feuille 'GP' introuvable.")
            sys.exit(1)
        df = xl.parse("GP", header=None)

    col_prec = col_act = None

    mois_avec_espace = f"{mois_num} mois"
    mois_sans_espace = f"{mois_num}mois"
    terms_variants = [
        mois_avec_espace,
        mois_sans_espace,
        f"{mois_avec_espace} {annee}",
        f"{mois_avec_espace} {annee - 1}",
        f"{mois_sans_espace}{annee}",
        f"{mois_sans_espace}{annee - 1}"
    ]


    all_terms = [k.lower().replace(" ", "") for k in terms_act + der_mois + terms_variants]


    for i in range(df.shape[0] - 1):
        for j in range(df.shape[1]):
            if any(term in str(df.iat[i, j]).lower().replace(" ", "") for term in all_terms):
                dessous = str(df.iat[i + 1, j]).strip()

                if dessous == str(annee - 1) or est_annee_proche(dessous, str(annee - 1)):
                    col_prec = j
                elif dessous == str(annee) or est_annee_proche(dessous, str(annee)):
                    col_act = j

        if col_prec is not None and col_act is not None:
            break

    if col_prec is None or col_act is None:
        logging.error(f" Colonnes pour années {annee-1} et {annee} non trouvées.")
        sys.exit(1)
    wb = load_workbook(fichier_cible)
    if "GP" in wb.sheetnames:
        ws = wb["GP"]
    else:
        ws = wb.create_sheet("GP")


    for idx, prod in enumerate(PRODUCTS, start=2):

        ligne_prod = chercher_ligne_fuzzy_colA(df, prod,5)

        ligne_import = None


        ligne_limit = min(ligne_prod + 4, df.shape[0])

        for r in range(ligne_prod + 1, ligne_limit):
            row_vals = df.iloc[r].astype(str).str.lower()
            if any(fuzz.partial_ratio(v, "import") >= 85 for v in row_vals if v):
                ligne_import = r
                break
        if ligne_import is None:
            logging.error(f" Ligne IMPORT non trouvée pour le produit '{prod}'.")
            sys.exit(1)
        val1 = df.iat[ligne_import, col_prec]
        val2 = df.iat[ligne_import, col_act]
        cell_date = ws.cell(row=idx, column=2, value=date_val)
        cell_date.number_format = "mmm-yy"
        cell_date.font = Font(bold=True)
        c1 = ws.cell(row=idx, column=3); c1.value = val1; c1.number_format = '0.0'; c1.font = Font(bold=True)
        c2 = ws.cell(row=idx, column=4); c2.value = val2; c2.number_format = '0.0'; c2.font = Font(bold=True)
        try:
            v11 = float(str(val1).replace(',', '.'))
            v22 = float(str(val2).replace(',', '.'))
            var = (v22 - v11) / abs(v11) if v11 != 0 else None
        except:
            var = None
        c3 = ws.cell(row=idx, column=5); c3.value = var; c3.number_format = '0.0%'; c3.font = Font(bold=True)

    wb.save(fichier_cible)
    print(" GP mise à jour avec succès.")

Balance()
GSA()
GP()
time.sleep(15)
os.remove(fichier)