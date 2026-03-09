import openpyxl
from datetime import datetime
from AnalyseurGeneral import moteur_analyse
from openpyxl.utils import column_index_from_string
from date_config import configurer_dates_francais
import locale

def configurer_dates_francais():
    try:
        locale.setlocale(locale.LC_TIME, "fr_FR.UTF-8")   
    except:
        locale.setlocale(locale.LC_TIME, "French_France.1252")  

configurer_dates_francais()


def get_value_in_million(val):
    try:
        return round(float(val) / 1000, 2)
    except:
        return None

def get_percentage(val):
    try:
        return round(float(val) * 100, 1)
    except:
        return None
MOIS_FR = {
    1: "janvier", 2: "février", 3: "mars", 4: "avril",
    5: "mai", 6: "juin", 7: "juillet", 8: "août",
    9: "septembre", 10: "octobre", 11: "novembre", 12: "décembre"
}
def format_date(date_excel):
    if isinstance(date_excel, datetime):
        mois = MOIS_FR[date_excel.month]
        return date_excel.strftime("%B %Y").capitalize()
    return str(date_excel)

def get_last_row(sheet, col="A"):
    for row in range(sheet.max_row, 0, -1):
        if sheet[f"{col}{row}"].value:
            return row
    return None

def get_named_dict(sheet, row_idx):
    values = {}
    for col in range(2, sheet.max_column + 1):
        header = sheet.cell(row=1, column=col).value
        val = sheet.cell(row=row_idx, column=col).value
        if header and val is not None:
            values[header] = val
    return values
def get_old_row(sheet, row_latest, col="A"):
    """
    Retourne le numéro de ligne correspondant à la même période de l'année précédente.
    
    Exemple :
    Si la ligne 'row_latest' contient une date '01/03/2025',
    la fonction renvoie la ligne contenant '01/03/2024' dans la colonne 'A'.
    """
    date_latest = sheet[f"{col}{row_latest}"].value
    if not isinstance(date_latest, datetime):
        raise ValueError(f"La cellule {col}{row_latest} ne contient pas une date valide : {date_latest}")

    
    mois = date_latest.month
    annee_prec = date_latest.year - 1

    
    for i in range(sheet.max_row, 1, -1):
        cell_val = sheet[f"{col}{i}"].value
        if isinstance(cell_val, datetime) and cell_val.month == mois and cell_val.year == annee_prec:
            return i

    print(f"⚠️ Aucune ligne trouvée pour le mois {mois:02d}/{annee_prec}")
    return None



excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\MIF\MIF.xlsx"
wb = openpyxl.load_workbook(excel_path, data_only=True)


result = {}

ws_solde = wb["Solde Budgetaire"]
max_row = ws_solde.max_row
raw_date = ws_solde[f"A{max_row}"].value
annee =raw_date
mois = MOIS_FR[annee.month]
result["annee"] = f"{mois.capitalize()} {annee.year}"

row_solde = get_last_row(ws_solde)
date_solde = format_date(ws_solde[f"A{row_solde}"].value)
solde_data = get_named_dict(ws_solde, row_solde)

result["Valeur_Solde"] = get_value_in_million(solde_data.get("Solde Budgetaire"))
target_date = datetime(annee.year - 1, annee.month, 1)
solde_prec = None
for row in range(2, ws_solde.max_row + 1):  
    cell_date = ws_solde[f"A{row}"].value
    if isinstance(cell_date, datetime):
        if cell_date.year == target_date.year and cell_date.month == target_date.month:
            solde_prec = ws_solde[f"B{row}"].value  
            break

result["solde_prec"] = get_value_in_million(solde_prec)
if result["Valeur_Solde"] is not None and result["solde_prec"] is not None:
    result["Valeur_dif"] = round(result["Valeur_Solde"] - result["solde_prec"], 2)
else:
    result["Valeur_dif"] = None

ws_recette = wb["Recette"]
row_recette_latest = get_last_row(ws_recette)
row_recette_act = row_recette_latest
row_recette_old = get_old_row(ws_recette, row_recette_act)
row_recette_prec = row_recette_old

recette_prec = get_named_dict(ws_recette, row_recette_prec)

recette_act = get_named_dict(ws_recette, row_recette_act)
val_prec = ws_recette.cell(row=row_recette_prec, column=2).value  
result["Recette_Prec"] = get_value_in_million(val_prec)
for k, v in recette_act.items():
    nom = str(k)
    nom_clean = nom.replace(" ", "_")

    if "variation" in nom.lower() or "part" in nom.lower():
        result[nom_clean] = get_percentage(v)
    else:
        result[nom_clean + "_Act"] = get_value_in_million(v)


ws_charges = wb["Charges"]
row_charges_latest = get_last_row(ws_charges)
row_charges_act = row_charges_latest
row_charges_old = get_old_row(ws_charges, row_charges_latest)
row_charges_prec = row_charges_old



charges_act = get_named_dict(ws_charges, row_charges_act)
charges_prec = get_named_dict(ws_charges, row_charges_prec)


charges_detail = {}


charges_detail["variation"] = get_percentage(charges_act.get("Variation_Charges_Budgetaire"))


col_d = column_index_from_string("D")
val_remu_act = ws_charges.cell(row=row_charges_act, column=col_d).value
val_remu_prec = ws_charges.cell(row=row_charges_prec, column=col_d).value
variation_remu = get_percentage(charges_act.get("Variation_Rémunération"))
diff_remu = round((val_remu_act - val_remu_prec) / 1000, 1)  
charges_detail["rémunération"] = [variation_remu, f"dif_{diff_remu}"]


col_f = column_index_from_string("F")
val_interv_act = ws_charges.cell(row=row_charges_act, column=col_f).value
val_interv_prec = ws_charges.cell(row=row_charges_prec, column=col_f).value
variation_interv = get_percentage(charges_act.get("Variation_D_interventions"))
diff_interv = round((val_interv_act - val_interv_prec) / 1000, 1)
charges_detail["dépenses d'intervention"] = [variation_interv, f"dif_{diff_interv}"]


col_h = column_index_from_string("H")
val_finan_act = ws_charges.cell(row=row_charges_act, column=col_h).value
val_finan_prec = ws_charges.cell(row=row_charges_prec, column=col_h).value
variation_finan = get_percentage(charges_act.get("Variation_C_Financement"))
diff_finan = round((val_finan_act - val_finan_prec) / 1000, 1)
charges_detail["charges de financement"] = [variation_finan, f"dif_{diff_finan}"]


result["Depense_Act"] = get_value_in_million(charges_act.get("Charges Budgetaires"))
result["Depense_Act_Details"] = charges_detail
result["Depense_Prec"] = get_value_in_million(charges_prec.get("Charges Budgetaires"))



import json
print("\n Données extraites:\n")
print(json.dumps(result, indent=4, ensure_ascii=False))
print("\nAnalyse automatique :\n")
print(moteur_analyse(result, "solde_budgetaire"))