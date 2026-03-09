import openpyxl
from datetime import datetime
from AnalyseurGeneral import moteur_analyse
from pprint import pprint
from date_config import configurer_dates_francais
configurer_dates_francais()  


fichier_excel = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Balance\Balance.xlsx"
wb = openpyxl.load_workbook(fichier_excel, data_only=True)
ws = wb["Balance"]

def format_date_excel(cell_value):
    if isinstance(cell_value, datetime):
        return cell_value.strftime("%B %Y").capitalize()
    else:
        return str(cell_value)

def format_percentage(val):
    if isinstance(val, (float, int)):
        return f"{round(val * 100, 1)}%"
    return str(val)

def format_millions(val):
    if isinstance(val, (float, int)):
        return f"{round(val / 1000, 1)} M"
    return str(val)


max_row = ws.max_row
raw_date = ws[f"B{max_row}"].value
annee = raw_date.strftime("%B %Y")

balance_commerciale = []


for i in range(ws.max_row, 0, -1):
    type_val = ws[f"A{i}"].value
    date_val = ws[f"B{i}"].value
    if type_val and date_val:
        ligne = {
            "type": type_val.strip(),
            "annee": annee
        }

        if "Taux de Couverture" in type_val:
            ligne["valeur"] = format_percentage(ws[f"C{i}"].value)
        else:
            ligne["valeur"] = format_millions(ws[f"C{i}"].value)

        ligne["variation"] = format_percentage(ws[f"D{i}"].value)
        balance_commerciale.insert(0, ligne)

        if len(balance_commerciale) == 4:
            break


ws_export = wb["GSA"]
exportations = []
for row in ws_export.iter_rows(min_row=2, values_only=True):
    produit = row[0]
    valeur = row[4]
    if isinstance(valeur, float):
        produit_formate = str(produit).capitalize()
        exportations.append({
            "produit": produit_formate,
            "Variation": f"{round(valeur * 100, 1)}%"
        })


ws_import = wb["GP"]
importations = []
for row in ws_import.iter_rows(min_row=2, values_only=True):
    produit = row[0]
    valeur = row[4]
    if isinstance(valeur, float):
        produit_formate = str(produit).capitalize()
        importations.append({
            "produit": produit_formate,
            "Variation": f"{round(valeur * 100, 1)}%"
        })


data_json = {
    "annee": annee
}


for item in balance_commerciale:
    type_cle = item["type"]
    var = item["variation"].replace("%", "").replace(",", ".")
    valeur = item["valeur"].replace("%", "").replace(" M", "").replace(",", ".")

    if "Solde" in type_cle:
        data_json["Variation Solde"] = float(var)

    elif "Taux de Couverture" in type_cle:
        data_json["Valeur taux de couverture"] =float(valeur)
        data_json["variation Taux de couverture"]= float(var)
        

    elif "Exportation" in type_cle:
        data_json["Exportations"] = {
            "variation": float(var)
        }

    elif "Importation" in type_cle:
        data_json["Importations"] = {
            "variation": float(var)
        }


for item in exportations:
    var = item["Variation"].replace("%", "").replace(",", ".")
    data_json["Exportations"][item["produit"]] = float(var)


for item in importations:
    var = item["Variation"].replace("%", "").replace(",", ".")
    data_json["Importations"][item["produit"]] = float(var)






pprint(data_json, sort_dicts=False)
print(moteur_analyse(data_json, "balance_commerciale"))