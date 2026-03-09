import json
import locale
import os
from llama_cpp import Llama
import logging
import subprocess
logging.basicConfig(level=logging.INFO)
import tkinter
from tkinter import messagebox
try:
    from win10toast import ToastNotifier
except ImportError:
    ToastNotifier = None

def notifier(titre: str, message: str, duree: int = 5):

    if ToastNotifier:
        try:
            toaster = ToastNotifier()
            toaster.show_toast(title=titre, msg=message, duration=duree, threaded=True)
        except Exception as e:
            print(f" Erreur lors de l'affichage de la notification : {e}")
    else:
        print(f" {titre} - {message}")

def configurer_dates_francais():
    try:
        locale.setlocale(locale.LC_TIME, "fr_FR.UTF-8")   
    except:
        locale.setlocale(locale.LC_TIME, "French_France.1252")  

configurer_dates_francais()

def notifier_windows(title):
    
    ps_script = f'''
    [Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] > $null
    $template = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent([Windows.UI.Notifications.ToastTemplateType]::ToastText02)
    $template.GetElementsByTagName("text")[0].AppendChild($template.CreateTextNode("{title}")) > $null
    $toast = [Windows.UI.Notifications.ToastNotification]::new($template)
    $notifier = [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier("Python Script")
    $notifier.Show($toast)
    '''

    subprocess.run(["powershell", "-Command", ps_script])

RESULT_PATH = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\analyses_resultats.json"



BASE_DIR = os.path.dirname(os.path.abspath(__file__))


RESSOURCES_DIR = os.path.join(BASE_DIR, "ressources")


with open(os.path.join(RESSOURCES_DIR, "linguistique.json"), "r", encoding="utf-8") as f:
    linguistique_data = json.load(f)
    vocabulaire = linguistique_data["vocabulaire"]
    couples_phrases = linguistique_data["couples_phrases_par_intensite"]

with open(os.path.join(RESSOURCES_DIR, "Templates.json"), "r", encoding="utf-8") as f:
    templates = json.load(f)
    
def parse_percent_string(val):
    """Convertit une chaîne comme '0.3%' en float"""
    if isinstance(val, str) and val.endswith('%'):
        try:
            return float(val.replace('%', '').strip())
        except:
            return 0.0
    elif isinstance(val, (int, float)):
        return val
    return 0.0



def qualifier_variation(diff, type_clef="variation"):
    """
    Retourne un libellé textuel pour une variation, en choisissant aléatoirement si plusieurs options.
    """
    diff_val = parse_percent_string(diff)
    direction = "positif" if diff_val > 0 else "negatif"
    seuil = abs(diff_val)

    if type_clef == "valeur":
        options = vocabulaire["valeur"].get(direction, ["s'établit à"])
        return options if isinstance(options, list) else options

    for lim, label in vocabulaire[direction]:
        if seuil <= lim:
            return label
    return "variation"


def qualifier_variation_avec_intensite(diff, type_clef="variation"):
    """
    Retourne un tuple : (libellé_variation, intensité)
    Intensité = 'faible', 'moyen' ou 'fort'
    """
    diff_val = parse_percent_string(diff)
    direction = "positif" if diff_val > 0 else "negatif"
    seuil = abs(diff_val)

    if type_clef == "valeur":
        options = vocabulaire["valeur"].get(direction, ["s'établit à"])
        return (options if isinstance(options, list) else options), "moyen"

    if seuil <= 2.0:
        intensite = "faible"
    elif seuil <= 4.0:
        intensite = "moyen"
    else:
        intensite = "fort"

    for lim, label in vocabulaire[direction]:
        if seuil <= lim:
            return label, intensite

    return "variation", intensite
def generer_phrase_avec_intensite(positifs, negatifs, variation_principale):
    """
    Génère une phrase adaptée à l'intensité de la variation principale
    """
    
    _, intensite = qualifier_variation_avec_intensite(variation_principale)
    
    nb_pos = len(positifs)
    nb_neg = len(negatifs)
    
    
    couples_data = linguistique_data["couples_phrases_par_intensite"][intensite]
    print(variation_principale)
    if variation_principale >= 0:
        phrase_pos, phrase_neg = couples_data["positif"]
    else:
        phrase_pos, phrase_neg = couples_data["negatif"]
    
    details_phrase = ""
    
    if variation_principale >= 0:
        if positifs:
            details_phrase += phrase_pos + ", ".join(positifs)
        if negatifs:
            details_phrase += " " + phrase_neg + ", ".join(negatifs)
    else:
        if negatifs:
            details_phrase += phrase_pos + ", ".join(negatifs)
        if positifs:
            details_phrase += " " + phrase_neg + ", ".join(positifs)
    
    return details_phrase.strip()

def enrichir_analyse_sectorielle(nom_courbe, texte_base):
    """
    Enrichit l'analyse avec des formulations spécifiques au secteur
    """
    
    secteur = "general"
    if "inflation" in nom_courbe.lower() or "prix" in nom_courbe.lower():
        secteur = "inflation"
    elif "commerce" in nom_courbe.lower() or "export" in nom_courbe.lower():
        secteur = "commerce_exterieur"
    elif "budget" in nom_courbe.lower() or "fiscal" in nom_courbe.lower():
        secteur = "budget"
    
    
    if secteur in linguistique_data.get("qualificatifs_sectoriels", {}):
        qualificatifs = linguistique_data["qualificatifs_sectoriels"][secteur]
        
        
    
    return texte_base

def ajouter_conclusion_synthetique(texte_analyse, tendance_generale):
    """
    Ajoute une conclusion synthétique à l'analyse
    """
    if tendance_generale > 2:
        conclusion_type = "positive"
    elif tendance_generale < -2:
        conclusion_type = "negative"
    else:
        conclusion_type = "mixte"
    
    intro_conclusion =linguistique_data["formulations_conclusion"][conclusion_type]
    
    
    
    return texte_analyse + f"\n\n{intro_conclusion} situation contrastée."
def generer_mapping(donnees, nom_courbe):
    mapping = {}
    variation_principale = None  

    
    if "Taux de couverture" in donnees and isinstance(donnees["Taux de couverture"], dict):
        mapping["valeur_taux_de_couverture"] = donnees["Taux de couverture"].get("Taux de couverture", "")

    for key, val in donnees.items():
        key_fmt = key.lower().replace(" ", "_")
        if key_fmt.endswith("_mds"):
            try:
                val = float(val)
                mapping[key_fmt] = f"{round(val / 1000, 1)}"
            except:
                mapping[key_fmt] = val
            continue

        
        if not isinstance(val, dict):
            mapping[key_fmt] = val

            
            if "variation" in key_fmt and variation_principale is None:
                variation_principale = val

            
            if "variation" in key_fmt:
                label, intensite = qualifier_variation_avec_intensite(val, type_clef="variation")
                mapping[f"mot_{key_fmt}"] = label
                mapping[f"intensite_{key_fmt}"] = intensite
            
            
            elif key_fmt.startswith("valeur_"):
                label, intensite = qualifier_variation_avec_intensite(val, type_clef="valeur")
                mapping[f"mot_{key_fmt}"] = label

        else:
            
            variation = val.get("variation")
            
            
            if variation is not None:
                mapping[f"variation_{key_fmt}"] = variation
                label, intensite = qualifier_variation_avec_intensite(variation)
                mapping[f"mot_{key_fmt}"] = label

                
                variation_principale_section = variation
            else:
                variation_principale_section = 0.0
            positifs, negatifs = [], []

            for subk, subv in val.items():

                if subk == "variation":
                    continue
    
                detail_str = None

                if (
                    isinstance(subv, list) and len(subv) == 2
                    and isinstance(subv[0], (int, float)) and isinstance(subv[1], str)
                    and subv[1].startswith("var_")
                ):
                    var_act = subv[0]
                    var_prec = float(subv[1].replace("var_", ""))
                    detail_str = f"{subk} ({var_act:.1f}% contre {var_prec:.1f}%)"
                    (positifs if var_act >= 0 else negatifs).append(detail_str)

                
                if isinstance(subv, list) and len(subv) == 2 and isinstance(subv[0], (int, float)) and isinstance(subv[1], str):
                    variation_sous = subv[0]
                    difference = float(subv[1].split("_")[1])
                    detail_str = (
                        f"{subk} (+{difference:.1f} Mds DT, soit +{variation_sous:.1f}%)"
                        if variation_sous >= 0 else
                        f"{subk} (-{abs(difference):.1f} Mds DT, soit -{abs(variation_sous):.1f}%)"
                    )
                    (positifs if variation_sous >= 0 else negatifs).append(detail_str)

                
                elif isinstance(subv, (int, float)):
                    detail_str = f"{subk} ({subv:+.1f}%)"
                    (positifs if subv >= 0 else negatifs).append(detail_str)

            
            details_phrase = generer_phrase_avec_intensite(positifs, negatifs, variation_principale_section)
            mapping[f"details_{key_fmt}"] = details_phrase.strip()

    return mapping

def analyse_avec_template(donnees, nom_courbe):
    tpl = templates.get(nom_courbe, {}).get("template")
    if not tpl:
        return f"⚠ Aucun template pour '{nom_courbe}'"
    mapping = generer_mapping(donnees, nom_courbe)
    result = []
    for line in tpl:
        try:
            result.append(line.format(**mapping))
        except KeyError as e:
            result.append(f"⚠ Clé manquante {e} pour '{nom_courbe}'")
    return "\n".join(result)



def sauvegarder_analyse(nom_courbe: str, texte_analyse: str):
    
    if os.path.exists(RESULT_PATH):
        try:
            with open(RESULT_PATH, "r", encoding="utf-8") as f:
                anciennes = json.load(f)
        except json.JSONDecodeError:
            print(f" Fichier JSON vide ou corrompu. On crée un nouveau.")
            anciennes = {}
    else:
        anciennes = {}

    
    anciennes[nom_courbe] = {
        "nom": nom_courbe,
        "analyses": texte_analyse
    }

    
    try:
        with open(RESULT_PATH, "w", encoding="utf-8") as f:
            json.dump(anciennes, f, indent=2, ensure_ascii=False)
        print(f" Analyse de '{nom_courbe}' sauvegardée dans {RESULT_PATH}")
    except Exception as e:
        print(f" Erreur d'écriture JSON : {e}")

llm = Llama(
    model_path=r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\BCT\RPA\Llama\deepseek-llm-7b-chat.Q6_K.gguf",
    n_ctx=2048,
    n_threads=8
)

def corriger_texte_francais(texte_original: str):
    prompt = f"""
Tu es un correcteur expert de textes en français.

Corrige le texte suivant uniquement sur le plan orthographique, grammatical, syntaxique et de ponctuation. Ne modifie pas le sens ni la structure générale du texte.  
Si le texte contient des noms de mois en anglais, remplace-les par leurs équivalents français.  
Si le texte est déjà correct, confirme-le sans le modifier inutilement.
Ne fais **aucune autre sortie**.  
Ne liste **aucune correction**, ne donne **aucun commentaire**, ne commence **pas par "Corrigés :"**, retourne uniquement le **texte corrigé final**.

Voici le texte à corriger :

{texte_original}


""".strip()

    output = llm(prompt, max_tokens=1024)
    texte_corrige = output["choices"][0]["text"].strip()
    return texte_corrige
import re
def remplacer_point_par_virgule(texte):
    """
    Remplace tous les nombres décimaux au format 'X.Y' par 'X,Y' dans un texte.
    Ex: '7.7%' devient '7,7%'
    """
    def repl(match):
        nombre = match.group(0)
        return nombre.replace('.', ',')
    
    pattern = re.compile(r'\d+\.\d+')
    return pattern.sub(repl, texte)

def moteur_analyse(donnees, nom_courbe):
    texte = analyse_avec_template(donnees, nom_courbe)
    
    texte = remplacer_point_par_virgule(texte)

    sauvegarder_analyse(nom_courbe, texte)
    notifier("Nouvelle analyse générée", f"Vous pouvez consulter l’analyse pour : {nom_courbe}")
    notifier_windows(f"Nouvelle analyse générée pour: {nom_courbe}")
    return texte