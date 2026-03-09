import openpyxl
from pprint import pprint
from datetime import datetime
from AnalyseurGeneral import moteur_analyse
from date_config import configurer_dates_francais
configurer_dates_francais() 

fichier = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\Deficit.xlsx"

wb = openpyxl.load_workbook(fichier, data_only=True)
ws_def = wb["Deficit"]
dernier_def_row = ws_def.max_row


dernier_def = [ws_def.cell(row=dernier_def_row, column=c).value for c in range(1, ws_def.max_column+1)]
dernier_date = dernier_def[0]  


annee_prec_date = dernier_date.replace(year=dernier_date.year - 1)  

ligne_prec_def = None
for row in ws_def.iter_rows(min_row=2, max_row=dernier_def_row-1, values_only=True):
    if isinstance(row[0], datetime) and row[0] == annee_prec_date:
        ligne_prec_def = row
        break


deficit = round(float(dernier_def[1])/1000,1)
deficit_prec = round(float(ligne_prec_def[1])/1000,1)
valeur_def = round(deficit - deficit_prec,1)

pib = round(float(dernier_def[2]),1)
pib_prec = round(float(ligne_prec_def[2]),1)


ws_an = wb["Analyse"]
dernier_an = None
ligne_prec_an = None
for row in ws_an.iter_rows(min_row=2, max_row=ws_an.max_row, values_only=True):
    if row[0] == dernier_date:
        dernier_an = row
    if row[0] == annee_prec_date:
        ligne_prec_an = row
    if dernier_an and ligne_prec_an:
        break


trousime = round(float(dernier_an[1])/1000,1)
trousime_prec = round(float(ligne_prec_an[1])/1000,1)
variation_trousime = round(trousime - trousime_prec,1)

diaspora = round(float(dernier_an[2])/1000,1)
diaspora_prec = round(float(ligne_prec_an[2])/1000,1)
variation_dias = round(diaspora - diaspora_prec,1)

couples = trousime + diaspora
dette =float(dernier_an[3])/1000
part_couple = round(couples / dette *100 ,1)if dernier_an[3] != 0 else None
dernier_date_str = dernier_date.strftime("%B %Y")      
annee_prec_date_str = annee_prec_date.strftime("%B %Y") 




fichier_balance = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Balance\Balance.xlsx"
wb_balance = openpyxl.load_workbook(fichier_balance, data_only=True)
ws_balance = wb_balance.active  


variation_balance = None
for row in ws_balance.iter_rows(min_row=2, max_row=ws_balance.max_row, values_only=True):
    if row[0] == "Solde" and row[1] == dernier_date:
        variation_balance = round(float(row[3]) *100,1)  
        break

resultat = {
    "annee": dernier_date_str,
    "annee_prec": annee_prec_date_str,
    "deficit": deficit,
    "deficit_prec": deficit_prec,
    "valeur_def": valeur_def,
    "pib": pib,
    "pib_prec": pib_prec,
    "tourisme": trousime,
    "tourisme_prec": trousime_prec,
    "variation_tourisme": variation_trousime,
    "diaspora": diaspora,
    "diaspora_prec": diaspora_prec,
    "variation_dias": variation_dias,
    "couples": couples,
    "part_couple": part_couple,
    "variation_balance": variation_balance

}

pprint(resultat, sort_dicts=False)
print(moteur_analyse(resultat, "deficit"))