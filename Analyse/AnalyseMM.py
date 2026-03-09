import openpyxl
import json
import os
import sys
from datetime import datetime


sys.path.append(os.path.dirname(os.path.abspath(__file__)))

from AnalyseurGen import moteur_analyse
from date_config import configurer_dates_francais
configurer_dates_francais()  


def chercher_bmc(date_actuelle, date_precedente):
    """Cherche les valeurs BMC et calcule les variations (actuel vs precedent, precedent vs precedent-1)."""
    fichier_bmc = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\BILLETS_ET_MONNAIES_EN_CIRCULATION.xlsx"
    wb_bmc = openpyxl.load_workbook(fichier_bmc, data_only=True)
    ws_bmc = wb_bmc.active

    
    def mois_annee(val):
        if isinstance(val, datetime):
            return val.month, val.year
        return None

    cible = {
        "actuel": (date_actuelle.month, date_actuelle.year),
        "precedent": (date_precedente.month, date_precedente.year),
        "precedent2": (date_precedente.month, date_precedente.year - 1),  
    }

    valeurs = {"actuel": None, "precedent": None, "precedent2": None}

    
    for row in range(ws_bmc.max_row, 1, -1):
        date_cell = ws_bmc.cell(row=row, column=2).value  
        valeur = ws_bmc.cell(row=row, column=3).value     

        mois_annee_val = mois_annee(date_cell)
        if not mois_annee_val:
            continue

        if mois_annee_val == cible["actuel"] and valeurs["actuel"] is None:
            valeurs["actuel"] = valeur
        elif mois_annee_val == cible["precedent"] and valeurs["precedent"] is None:
            valeurs["precedent"] = valeur
        elif mois_annee_val == cible["precedent2"] and valeurs["precedent2"] is None:
            valeurs["precedent2"] = valeur

        if all(v is not None for v in valeurs.values()):
            break

    wb_bmc.close()

    
    try:
        v_act = valeurs["actuel"]
        v_prec = valeurs["precedent"]
        v_prec2 = valeurs["precedent2"]

        variation_actuelle = (v_act - v_prec) / v_prec * 100 if v_act and v_prec else None
        variation_precedente = (v_prec - v_prec2) / v_prec2 * 100 if v_prec and v_prec2 else None

        return {
            "actuel": round(variation_actuelle, 1) if variation_actuelle is not None else None,
            "precedent": round(variation_precedente, 1) if variation_precedente is not None else None,
        }
    except Exception as e:
        print("Erreur calcul BMC:", e)
        return {"actuel": None, "precedent": None}


def lancer_analyse_mm():
    fichier_excel = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\MM\MM.xlsx"
    wb = openpyxl.load_workbook(fichier_excel, data_only=True)
    ws = wb["Variation"]

    donnees_masse = {}
    date_actuelle = ws["A2"].value
    date_precedente = ws["A3"].value

    donnees_masse["annee_actuelle"] = date_actuelle.strftime("%B %Y")
    donnees_masse["annee_precedente"] = date_precedente.strftime("%B %Y")

    colonnes = ['B', 'C', 'E']
    for col in colonnes:
        titre = ws[f"{col}1"].value or ""
        val_actuel = ws[f"{col}2"].value
        val_precedent = ws[f"{col}3"].value

        if "M3" in titre:
            cle = "M3"
        elif "M1" in titre:
            cle = "M1"
        elif "Dépôts" in titre or "Depots" in titre:
            cle = "Depots"
        else:
            cle = titre.strip().replace(" ", "_")

        donnees_masse[cle] = {
            "actuel": round(val_actuel * 100, 1) if isinstance(val_actuel, (int, float)) else val_actuel,
            "precedent": round(val_precedent * 100, 1) if isinstance(val_precedent, (int, float)) else val_precedent
        }

    
    valeurs_bmc = chercher_bmc(date_actuelle, date_precedente)
    donnees_masse["BMC"] = {
        "actuel": valeurs_bmc["actuel"],
        "precedent": valeurs_bmc["precedent"]
    }

    print("Données finales extraites :")
    print(json.dumps(donnees_masse, indent=2, ensure_ascii=False))

    print("\nAnalyse générée :")
    print(moteur_analyse(donnees_masse, "MM"))


if __name__ == "__main__":
    lancer_analyse_mm()
