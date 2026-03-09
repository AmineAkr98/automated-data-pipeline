import pandas as pd
from pprint import pprint
from AnalyseurGeneral import moteur_analyse


fichier = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\PIB\PIB.xlsx"


wb = pd.ExcelFile(fichier)
df_pib = wb.parse("PIB")


colonne_b = df_pib.iloc[:, 1].dropna()
variation_pib = round(colonne_b.iloc[-1] * 100, 1) if not colonne_b.empty else None

feuille = "Secteurs"

df = pd.read_excel(fichier, sheet_name=feuille)


structure = [
    {"nom_secteur": "Agriculture", "ligne_somme": 2, "sous_secteurs": [], "nb_top_activites": 0},
    {"nom_secteur": "Industries non manufacturières", "ligne_somme": 8, "sous_secteurs": list(range(4, 8)), "nb_top_activites": 2},
    {"nom_secteur": "Industries manufacturières", "ligne_somme": 17, "sous_secteurs": list(range(10, 17)), "nb_top_activites": 3},
    {"nom_secteur": "Construction", "ligne_somme": 19, "sous_secteurs": [], "nb_top_activites": 0},
    {"nom_secteur": "Services", "ligne_somme": 33, "sous_secteurs": list(range(22, 33)), "nb_top_activites": 3}
]


result = {"Variation_Pib": float(variation_pib)}

for bloc in structure:
    nom = bloc["nom_secteur"]
    variation_val = df.iloc[bloc["ligne_somme"], -1]
    var_float = float(variation_val) * 100 if pd.notna(variation_val) else None

    if not bloc["sous_secteurs"]:
        key = f"variation_{nom.lower().replace(' ', '_')}"
        result[key] = round(var_float, 1) if var_float is not None else None
    else:
        secteur_dict = {"variation": round(var_float, 1) if var_float is not None else None}
        activites = []
        for i in bloc["sous_secteurs"]:
            nom_act = str(df.iloc[i, 0])
            val_act = df.iloc[i, -1]
            if pd.notna(val_act):
                activites.append((nom_act.strip(), float(val_act) * 100))

        top = sorted(activites, key=lambda x: abs(x[1]), reverse=True)[:bloc["nb_top_activites"]]
        for nom_act, val in top:
            secteur_dict[nom_act] = round(val, 1)
        result[nom] = secteur_dict


print("\nRésultat JSON formaté :")
pprint(result, sort_dicts=False)
print(moteur_analyse(result, "secteurs"))

