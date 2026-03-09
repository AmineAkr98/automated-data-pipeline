import openpyxl
from datetime import datetime
from AnalyseurGeneral import moteur_analyse


from date_config import configurer_dates_francais
configurer_dates_francais() 

excel_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\MIF\MIF.xlsx"
wb = openpyxl.load_workbook(excel_path, data_only=True)
ws_dettes = wb["Dettes"]

def format_date(date_excel):
    if isinstance(date_excel, datetime):
        return date_excel.strftime("%B %Y")
    return str(date_excel)

def get_last_row(sheet, col="A"):
    for row in range(sheet.max_row, 0, -1):
        if sheet[f"{col}{row}"].value:
            return row
    return None

def extract_named_values(sheet, row_idx):
    values = {}
    for col in range(2, sheet.max_column + 1):
        header = sheet.cell(row=1, column=col).value
        val = sheet.cell(row=row_idx, column=col).value

        if header and val is not None:
            header_lower = str(header).lower()
            if "variation" in header_lower or "part" in header_lower:
                try:
                    val = f"{round(val * 100, 1)}%"
                except:
                    pass
            else:
                try:
                    val = f"{round(val / 1000, 1)} M"
                except:
                    pass
            values[header] = val
    return values


row_latest = get_last_row(ws_dettes)
date_latest = ws_dettes[f"A{row_latest}"].value
date_mois = date_latest.month if isinstance(date_latest, datetime) else None


row_old = None
for i in range(row_latest - 1, 0, -1):
    val = ws_dettes[f"A{i}"].value
    if isinstance(val, datetime) and val.month == date_mois and val.year == date_latest.year - 1:
        row_old = i
        break


dettes_data = {
    format_date(ws_dettes[f"A{row_latest}"].value): extract_named_values(ws_dettes, row_old),
    format_date(ws_dettes[f"A{row_old}"].value): extract_named_values(ws_dettes, row_latest),
}

result = {
    "annee_actuelle": format_date(ws_dettes[f"A{row_latest}"].value),
    "annee_precedente": format_date(ws_dettes[f"A{row_old}"].value)
}


ligne_actuelle = extract_named_values(ws_dettes,  row_latest)
ligne_prec = extract_named_values(ws_dettes, row_old )


cles = [
    "Variation_Dette_Etat",
    "Variation_Dette_Interieur",
    "Variation_Dette_Exterieur",
    "Variation_Service_de_Dettes",
    "Part_Dette_Interieur %",
    "Part_Dette Exterieur%",
    "Service de Dettes"
]


for cle in cles:
    if cle in ligne_actuelle:
        if "Part_Dette_Interieur" in cle:
            result["Part_Interieur_Actuel"] = ligne_actuelle[cle]
        elif "Part_Dette Exterieur" in cle:
            result["Part_Exterieur_Actuel"] = ligne_actuelle[cle]
        elif "Service de Dettes" in cle and "Variation" not in cle:
            result["Service_de_Dettes_Actuel"] = ligne_actuelle[cle]
        else:
            result[cle] = ligne_actuelle[cle]

    if cle in ligne_prec:
        if "Part_Dette_Interieur" in cle:
            result["Part_Interieur_Prec"] = ligne_prec[cle]
        elif "Part_Dette Exterieur" in cle:
            result["Part_Exterieur_Prec"] = ligne_prec[cle]
        elif "Service de Dettes" in cle and "Variation" not in cle:
            result["Service_de_Dettes_Prec"] = ligne_prec[cle]


if "Service_de_Dettes_Actuel" in result and "Service_de_Dettes_Prec" in result:
    try:
        val_actuel = float(result["Service_de_Dettes_Actuel"].replace(" M", ""))
        val_prec = float(result["Service_de_Dettes_Prec"].replace(" M", ""))
        diff = round(val_actuel - val_prec, 1)
        result["Valeur_deference"] = diff

    except:
        result["Valeur_deference"] = None


import json
print("\n Résultat formaté :\n")
print(json.dumps(result, indent=4, ensure_ascii=False))
print("\n Analyse automatique :\n")
print(moteur_analyse(result, "Dettes"))