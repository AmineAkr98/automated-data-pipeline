import openpyxl
import random
import os
import sys

sys.path.append(os.path.dirname(os.path.abspath(__file__)))

from AnalyseurGen import moteur_analyse
from AnalyseurGen import moteur_analyse
from date_config import configurer_dates_francais
configurer_dates_francais() 
def lancer_analyse_cp():
    fichier_cp = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\MM\CP.xlsx"
    fichier_mm = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\MM\MM.xlsx"

    wb_cp = openpyxl.load_workbook(fichier_cp, data_only=True)
    ws_cp = wb_cp["Variation"]

    date1 = ws_cp["A3"].value.strftime("%B %Y")
    date2 = ws_cp["A2"].value.strftime("%B %Y")

    donnees_cp = {
        "annee_actuelle": date2,
        "annee_precedente": date1
    }

    for col in ['B', 'C', 'D']:
        titre = ws_cp[f"{col}1"].value.strip()
        actuel = ws_cp[f"{col}2"].value
        precedent = ws_cp[f"{col}3"].value
        try:
            actuel = round(actuel * 100, 1)
        except:
            actuel = None
        try:
            precedent = round(precedent * 100, 1)
        except:
            precedent = None

        donnees_cp[titre] = {"actuel": actuel, "precedent": precedent}

    wb_mm = openpyxl.load_workbook(fichier_mm, data_only=True)
    ws_mm = wb_mm["Variation"]
    variation_m3 = ws_mm["B2"].value
    variation_m1 = ws_mm["C2"].value

    def detect_etat(val):
        if val is None:
            return "indéterminé"
        val = val * 100
        if val >= 1.0:
            return "hausse"
        elif val <= -1.0:
            return "baisse"
        else:
            return "stable"

    etat_m3 = detect_etat(variation_m3)
    etat_m1 = detect_etat(variation_m1)

    intro_phrases = {
        ("hausse", "hausse"): [
            "L’évolution observée au niveau de la masse monétaire est principalement attribuable à",
            "La dynamique monétaire reste soutenue, en lien avec",
            "La croissance de la masse monétaire résulte notamment de"
        ],
        ("baisse", "baisse"): [
            "Le ralentissement monétaire constaté s'explique essentiellement par",
            "La baisse de la masse monétaire est attribuable à",
            "Le repli monétaire résulte principalement de"
        ],
        ("hausse", "baisse"): [
            "Une orientation divergente est observée, traduisant",
            "La masse monétaire a connu une évolution mitigée, en raison de",
            "Cette situation reflète des tendances contrastées entre les agrégats monétaires, notamment"
        ],
        ("baisse", "hausse"): [
            "Un profil contrasté se dessine entre M1 et M3, soulignant",
            "Malgré une progression du M1, la baisse du M3 conduit à",
            "La dynamique monétaire apparaît hétérogène, traduisant"
        ],
        ("stable", "stable"): [
            "La stabilité globale de la masse monétaire s’explique par",
            "L’absence de variation significative résulte de",
            "Le maintien de niveaux stables reflète"
        ],
        ("indéterminé", "indéterminé"): [
            "L’évolution de la masse monétaire reste difficile à interpréter en l’absence de données claires sur M1 et M3.",
            "La situation monétaire est incertaine faute d’indicateurs disponibles sur les agrégats principaux.",
            "Aucune tendance nette ne peut être dégagée en raison de l’indisponibilité des données."
        ]
    }

    cle = (etat_m3, etat_m1)
    if cle in intro_phrases:
        phrase_masse = random.choice(intro_phrases[cle])
        if not phrase_masse.endswith("."):
            phrase_masse += " :"
    else:
        phrase_masse = "L’évolution monétaire n’a pas pu être déterminée avec précision."

    donnees_cp["etat_masse"] = phrase_masse

    print(moteur_analyse(donnees_cp, "CP"))

if __name__ == "__main__":
    lancer_analyse_cp()
