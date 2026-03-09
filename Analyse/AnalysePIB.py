import pandas as pd
import openpyxl
from pprint import pprint
from AnalyseurGeneral import moteur_analyse


fichier_sortie = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\PIB\PIB.xlsx"
wb = openpyxl.load_workbook(fichier_sortie, data_only=True)


ws_pib = wb["PIB"]
last_row_pib = ws_pib.max_row
valeur_pib_brut = ws_pib[f"B{last_row_pib}"].value
valeur_pib = round(valeur_pib_brut * 100, 1)


def extraire_annee_formatee(cell_value):
    if not isinstance(cell_value, str):
        return "Date inconnue"
    if cell_value.startswith("Annuel-"):
        return cell_value.split("-")[1]
    elif cell_value.startswith("T1-"):
        return f"le premier trimestre {cell_value.split('-')[1]}"
    elif cell_value.startswith("T2-"):
        return f"le deuxième trimestre {cell_value.split('-')[1]}"
    elif cell_value.startswith("T3-"):
        return f"le troisième trimestre {cell_value.split('-')[1]}"
    elif cell_value.startswith("T4-"):
        return f"le quatrième trimestre {cell_value.split('-')[1]}"
    elif cell_value.startswith("T-"):
        return f"le trimestre {cell_value.split('-')[1]}"
    else:
        return cell_value

periode_brute = ws_pib[f"A{last_row_pib}"].value
annee = extraire_annee_formatee(periode_brute)


ws_decomp = wb["Décomposition"]
last_row_decomp = ws_decomp.max_row


data_json = {
    "annee": annee,
    "pib": {
        "variation": valeur_pib
    }
}

for col in ['C', 'D', 'E', 'F']:
    nom = ws_decomp[f"{col}1"].value
    val = ws_decomp[f"{col}{last_row_decomp}"].value
    if not isinstance(val, (int, float)):
        continue
    val_percent = round(val * 100, 1)

    nom_clean = nom.strip().lower()
    if nom_clean == "demande intérieure":
        data_json["pib"]["demande Intérieure"] = val_percent
    elif nom_clean == "solde commercial":
        data_json["variation_decomposition"] = val_percent
    elif "exportation" in nom_clean:
        data_json["variation_exportations"] = val_percent
    elif "importation" in nom_clean:
        data_json["variation_importations"] = val_percent


pprint(data_json, sort_dicts=False)
print(moteur_analyse(data_json, "pib"))
