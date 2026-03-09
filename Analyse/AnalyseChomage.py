import openpyxl
from pprint import pprint
from AnalyseurGeneral import moteur_analyse


fichier = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Chomage\Chomage.xlsx"
feuille = "chomage"


def extraire_annee_formatee(cell_value):
    if not isinstance(cell_value, str):
        return "Date inconnue"
    if cell_value.startswith("Annuel-"):
        return cell_value.split("-")[1]
    elif cell_value.startswith("T1-"):
        return f"au premier trimestre {cell_value.split('-')[1]}"
    elif cell_value.startswith("T2-"):
        return f"au deuxième trimestre {cell_value.split('-')[1]}"
    elif cell_value.startswith("T3-"):
        return f"au troisième trimestre {cell_value.split('-')[1]}"
    elif cell_value.startswith("T4-"):
        return f"au quatrième trimestre {cell_value.split('-')[1]}"
    elif cell_value.startswith("T-"):
        return f"au trimestre {cell_value.split('-')[1]}"
    else:
        return cell_value


wb = openpyxl.load_workbook(fichier, data_only=True)
ws = wb[feuille]

last_row = ws.max_row
before_last_row = last_row - 1


annee = extraire_annee_formatee(ws[f"A{last_row}"].value)
annee_prec = extraire_annee_formatee(ws[f"A{before_last_row}"].value)


population = float(ws[f"C{last_row}"].value)
population_prec = float(ws[f"C{before_last_row}"].value)
variation_population = round(((population - population_prec) / population_prec) * 100, 2) if population_prec != 0 else None

chomeurs = float(ws[f"D{last_row}"].value)
chomeurs_prec = float(ws[f"D{before_last_row}"].value)
variation_chomeurs = round(((chomeurs - chomeurs_prec) / chomeurs_prec) * 100, 2) if chomeurs_prec != 0 else None

taux_chomage = float(ws[f"E{last_row}"].value)
taux_chomage_prec = float(ws[f"E{before_last_row}"].value)
variation_taux = round(((taux_chomage - taux_chomage_prec) / taux_chomage_prec) * 100, 2) if taux_chomage_prec != 0 else None


resultat = {
    "annee": annee,
    "annee_prec": annee_prec,
    "population": population,
    "population_prec": population_prec,
    "variation_population": variation_population,
    "chomeurs": chomeurs,
    "chomeurs_prec": chomeurs_prec,
    "valeur_chomeurs": variation_chomeurs,
    "taux_chomage": taux_chomage,
    "taux_chomage_prec": taux_chomage_prec,
    "variation_taux": variation_taux
}


pprint(resultat, sort_dicts=False)
print(moteur_analyse(resultat, "chomage"))