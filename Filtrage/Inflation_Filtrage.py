import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import openpyxl
from datetime import datetime
import sys
import time
import os
import gc
from fuzzywuzzy import fuzz
import logging
import pythoncom
import win32com.client


def convertir_excel_avec_openpyxl(fichier_path):
    try:
        wb = openpyxl.load_workbook(fichier_path)
        
        for sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.data_type == 'f':  
                        
                        cell.value = cell.value
        
        
        wb.save(fichier_path)
        wb.close()
        return True
    except Exception as e:
        print(f"Erreur conversion openpyxl: {e}")
        return False

if not os.path.exists("logs"):
    os.makedirs("logs")
open("logs/errorInflation.log", "w", encoding="utf-8").close()
logging.basicConfig(
    filename="logs/errorInflation.log",
    level=logging.ERROR,
    format="%(asctime)s - %(levelname)s - %(message)s",
    encoding="utf-8"
)


mois_nom =sys.argv[1].capitalize() 
annee =int(sys.argv[2]) 
mois_fr_map = {
    "Janvier": 1, "Février": 2, "Mars": 3, "Avril": 4,
    "Mai": 5, "Juin": 6, "Juillet": 7, "Août": 8,
    "Septembre": 9, "Octobre": 10, "Novembre": 11, "Décembre": 12
}

mois = mois_fr_map[mois_nom]

mois_m1 = pd.Timestamp(year=annee, month=mois, day=1)


mois_m1_str = mois_m1.strftime("01/%m/%Y")                  
mois_m1_annee_m1_str = mois_m1.replace(year=annee - 1).strftime("01/%m/%Y")  
if mois == 1:  
    mois_precedent = pd.Timestamp(year=annee - 2, month=12, day=1).strftime("01/%m/%Y")
else:
    mois_precedent = pd.Timestamp(year=annee-1, month=mois - 1, day=1).strftime("01/%m/%Y")

fichier_source = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Filtrage\Telechargements\Inflation.xlsx"

fichier_cible = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Inflation\Inflation.xlsx"
convertir_excel_avec_openpyxl(fichier_source)

def Inflation():
    wb = load_workbook(fichier_cible)
    ws = wb.active

    
    lignes_a_supprimer = []

    for row in range(2, ws.max_row + 1):
        val = ws.cell(row=row, column=2).value  
        if val is None:
            continue

        try:
            val_date = pd.to_datetime(val, dayfirst=True).date()
            cible_date = pd.to_datetime(mois_precedent, dayfirst=True).date()

            if val_date == cible_date:
                lignes_a_supprimer.append(row)
        except Exception:
            continue

    
    try:
        with open(fichier_cible, "a"):
            pass
    except PermissionError:
        raise Exception(" Le fichier est ouvert dans une autre application. Fermez-le avant de relancer le script.")

    
    for row in sorted(lignes_a_supprimer, reverse=True):
        ws.delete_rows(row)

    
    wb.save(fichier_cible)

    print(f" {len(lignes_a_supprimer)} ligne(s) supprimée(s) contenant {mois_precedent}.")

    with pd.ExcelFile(fichier_source) as xl:
        feuilles = xl.sheet_names
        df = xl.parse("Resultat", header=None)
        annuel = None

        print(f" Mois actuel : {mois_m1_str}")

        colonne_valide = None
        ligne_m1 = ligne_m1_annee_m1 = None

        for i in range(len(df) - 1):
            for j in range(df.shape[1]):
                val1 = df.iat[i, j]
                val2 = df.iat[i + 1, j]
                if pd.notna(val1) and pd.notna(val2):
                    try:
                        if pd.to_datetime(val1).strftime('01/%m/%Y') == mois_m1_str and \
                           pd.to_datetime(val2).strftime('01/%m/%Y') == mois_m1_annee_m1_str:
                            ligne_m1_annee_m1 = i + 1
                            colonne_valide = j
                            break
                    except:
                        continue
            if colonne_valide is not None:
                break

        ligne_ensemble = colonne_ensemble = None
        for i in range(df.shape[0]):
            for j in range(df.shape[1]):
                if str(df.iat[i, j]).strip().upper() == "ENSEMBLE":
                    ligne_ensemble = i
                    colonne_ensemble = j
                    break
            if ligne_ensemble is not None:
                break
        donnees_a_sauvegarder = []
        for i in range(ligne_m1_annee_m1 + 1, ligne_ensemble):
            val_nom = df.iat[i, colonne_ensemble]
            val_valeur = df.iat[i, colonne_valide]
            if pd.notna(val_nom) and pd.notna(val_valeur):
                try:
                    val_arrondi = float(val_valeur)
                except:
                    val_arrondi = val_valeur
                donnees_a_sauvegarder.append([val_nom, mois_m1_str, val_arrondi])

        val_ensemble = df.iat[ligne_ensemble, colonne_ensemble]
        val_valeur_ensemble = df.iat[ligne_ensemble, colonne_valide]
        if mois == 12 :
            annuel = Annuel(val_valeur_ensemble)    
        donnees_a_sauvegarder.append([val_ensemble, mois_m1_str, val_valeur_ensemble])

        
        ligne_hors_energie = None
        for i in range(ligne_ensemble + 1, df.shape[0]):
            val_candidat = df.iat[i, colonne_ensemble]
            if isinstance(val_candidat, str):
                score = fuzz.partial_ratio(val_candidat.lower(), "energie et alimentaires")
                if score >= 98:
                    ligne_hors_energie = i
                    break
        
        if ligne_hors_energie is not None:
            val_nom_hors = df.iat[ligne_hors_energie, colonne_ensemble]
            val_valeur_hors = df.iat[ligne_hors_energie, colonne_valide]
            if pd.notna(val_nom_hors) and pd.notna(val_valeur_hors):
                val_arrondi_hors =float(val_valeur_hors)
                donnees_a_sauvegarder.append([val_nom_hors, mois_m1_str, val_arrondi_hors])
        if mois == 12 :
            val_nom = f"Annuel-{annee}"
            donnees_a_sauvegarder.append([val_nom, mois_m1_str,annuel])
    print(" Données à sauvegarder :")
    
    try:
        with open(fichier_cible, "a"):
            pass
    except PermissionError:
        raise Exception(" Le fichier est ouvert dans une autre application. Fermez-le avant de relancer le script.")

    
    wb = load_workbook(fichier_cible)
    ws = wb.active
    next_row = ws.max_row + 1

    fill_bleu = PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid")    
    fill_orange = PatternFill(start_color="FFD580", end_color="FFD580", fill_type="solid")  
    fill_vert = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")    
    longueur = len(donnees_a_sauvegarder)

    for idx, (nom, mois_ins, valeur) in enumerate(donnees_a_sauvegarder):
        
        ws.cell(row=next_row, column=1, value=nom)

        
        if isinstance(mois_ins, str):
            try:
                mois_ins = datetime.strptime(mois_ins, "%d/%m/%Y")
            except:
                mois_ins = datetime.strptime(mois_ins, "%Y-%m-%d")  

        cell_date = ws.cell(row=next_row, column=2, value=mois_ins)
        cell_date.number_format = 'mmm-yy'

        
        try:
            valeur_float = float(valeur)
        except:
            valeur_float = valeur  

        cell_val = ws.cell(row=next_row, column=3, value=valeur_float)
        cell_val.number_format = '0.0'
    
        ligne_relative = idx - longueur

        if mois == 12:
            if ligne_relative == -1:  
                couleur = fill_vert
            elif ligne_relative == -2:  
                couleur = fill_orange
            elif ligne_relative == -3:  
                couleur = fill_bleu
            else:
                couleur = None
        else:
            if ligne_relative == -1:
                couleur = fill_orange
            elif ligne_relative == -2:
                couleur = fill_bleu
            else:
                couleur = None

        if couleur:
            for col in range(1, 5):
                ws.cell(row=next_row, column=col).fill = couleur

        next_row +=1
    wb.save(fichier_cible)
    gc.collect()
    print(" Données ajoutées avec succès à la prochaine ligne disponible.")
    time.sleep(5)



def Annuel(valeur):
    df = pd.read_excel(fichier_cible, header=None)
    total = 0.0
    count = 1

    for i in range(df.shape[0]):
        ligne = df.iloc[i]
        col_a = str(ligne[0]).strip().lower()
        col_b = ligne[1]
        col_c = ligne[2]

        if col_a == "ensemble":
            try:
                
                date_parsed = pd.to_datetime(str(col_b), format="%b-%y", errors="coerce")

                if pd.isna(date_parsed):
                    
                    date_parsed = pd.to_datetime(str(col_b), dayfirst=True, errors="coerce")

                if pd.notna(date_parsed) and date_parsed.year == annee:
                    try:
                        val = float(col_c)
                        total += val
                        count += 1
                    except:
                        continue
            except:
                continue

    total += valeur 
    if count == 12:
        moy = total / 12
        return moy
    else:
        logging.error(f" Données incomplètes pour l'année {annee} (trouvé {count} mois)")
        sys.exit(1)



def Variation():
    wb = openpyxl.load_workbook(fichier_cible)
    ws = wb.active

    max_row = ws.max_row
    max_col = ws.max_column

    
    lignes_a_supprimer = []
    for row in range(2, max_row + 1):
        val = ws.cell(row=row, column=2).value

        try:
            val_date = pd.to_datetime(val, dayfirst=True)
            if val_date.strftime("%d/%m/%Y") == mois_precedent:
                lignes_a_supprimer.append(row)
        except:
            continue

    for idx in sorted(lignes_a_supprimer, reverse=True):
        ws.delete_rows(idx)

    
    max_row = ws.max_row

    
    lignes_2025 = []
    lignes_2024 = []

    for row in range(2, max_row + 1):
        val = ws.cell(row=row, column=2).value

        try:
            val_date = pd.to_datetime(val, dayfirst=True)
            date_str = val_date.strftime("%d/%m/%Y")

            if date_str == mois_m1_str:
                lignes_2025.append(row)
            elif date_str == mois_m1_annee_m1_str:
                lignes_2024.append(row)
        except:
            continue

    if len(lignes_2025) != len(lignes_2024):
        logging.error(f" Attention : lignes différentes ({len(lignes_2025)} vs {len(lignes_2024)})")
        sys.exit(1)


    wb.save(fichier_cible)
    print(" Variation calculée et ajoutée avec succès.")

Inflation()
Variation()

time.sleep(10)
os.remove(fichier_source)
print(" Données sauvegardées avec succès dans le fichier cible.")
