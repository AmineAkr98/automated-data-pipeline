import json
import re
from tkinter import messagebox
import os
from llama_cpp import Llama
import subprocess

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


template_path = os.path.join(BASE_DIR, "ressources", "Templates.json")
linguistique_path = os.path.join(BASE_DIR, "ressources", "linguistique.json")
try:
    from win10toast import ToastNotifier
except ImportError:
    ToastNotifier = None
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
def notifier(titre: str, message: str, duree: int = 5):

    if ToastNotifier:
        try:
            toaster = ToastNotifier()
            toaster.show_toast(title=titre, msg=message, duration=duree, threaded=True)
        except Exception as e:
            print(f" Erreur lors de l'affichage de la notification : {e}")
    else:
        print(f"{titre} - {message}")


RESULT_PATH = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\analyses_resultats.json"



def qualifier_variation(diff):
    direction = "positif" if diff > 0 else "negatif"
    seuil = abs(diff)
    for lim, label in vocabulaire.get(direction, []):
        if seuil <= lim:
            return label
    return "variation"


def generer_mapping(donnees, nom_courbe):
    mapping = {}
    if "etat_masse" in donnees:
        mapping["etat_masse"] = donnees["etat_masse"]

    if "annee_actuelle" in donnees:
        mapping["annee"] = donnees["annee_actuelle"]
    if "annee_precedente" in donnees:
        mapping["annee_precedente"] = donnees["annee_precedente"]
    
    for key, val in donnees.items():
        key_fmt = re.sub(r"[^\w]+", "_", key.lower()).strip("_")
        if isinstance(val, dict) and 'actuel' in val and 'precedent' in val:
            a, p = val['actuel'], val['precedent']
            diff = a - p
            mapping[f"{key_fmt}_actuel"] = a
            mapping[f"{key_fmt}_prec"] = p
            mapping[f"variation_{key_fmt}"] = diff
            mapping[f"mot_{key_fmt}"] = qualifier_variation(diff)
    return mapping

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


template_path = os.path.join(BASE_DIR, "ressources", "Templates.json")
linguistique_path = os.path.join(BASE_DIR, "ressources", "linguistique.json")


with open(template_path, "r", encoding="utf-8") as f:
    templates = json.load(f)

with open(linguistique_path, "r", encoding="utf-8") as f:
    linguistique_data = json.load(f)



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
Tu es un correcteur orthographique expert en français,Ne donne aucune explication, analyse, reformulation ou commentaire.

Corrige uniquement les fautes d'orthographe dans le texte suivant.
Si le texte contient des noms de mois en anglais, remplace-les par leurs équivalents français.  
Ne fais aucune autre modification.
Ne donne aucune explication, analyse, reformulation ou commentaire.
Ne corrige pas la grammaire, la ponctuation, ou la syntaxe, uniquement l’orthographe.
Ne commence pas par "Corrigés :", "Analyse", ou tout autre titre.
Retourne **exclusivement** le texte corrigé, rien d'autre.

Texte à corriger :

{texte_original}

Texte corrigé strictement orthographique :
""".strip()

    output = llm(prompt, max_tokens=1024)
    texte_corrige = output["choices"][0]["text"].strip()
    return texte_corrige


vocabulaire = linguistique_data.get("vocabulaire", {})

def moteur_analyse(donnees, nom_courbe):
    template_lignes = templates.get(nom_courbe, {}).get("template", [])
    if not template_lignes:
        return f" Aucun template trouvé pour : {nom_courbe}"
    
    mapping = generer_mapping(donnees, nom_courbe)
    lignes_finales = []
    for ligne in template_lignes:
        try:
            lignes_finales.append(ligne.format(**mapping))
        except KeyError as e:
            lignes_finales.append(f" Clé manquante : {e}")
    
    texte_final = "\n".join(lignes_finales)  
    
    sauvegarder_analyse(nom_courbe, texte_final)  
    notifier("✅ Nouvelle analyse générée", f"Vous pouvez consulter l’analyse pour : {nom_courbe}")
    notifier_windows(f"Nouvelle donnée et analyse générées pour: {nom_courbe}")

    return texte_final



