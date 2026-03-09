from playwright.sync_api import sync_playwright
import pandas as pd
import openpyxl
import os

EXCEL_PATH = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\InsData\Chomage\Chomage.xlsx"

with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)
    page = browser.new_page()
    page.goto("https://www.ins.tn/", timeout=60000)
    page.wait_for_selector("div.field-content", timeout=10000)

    divs = page.query_selector_all("div.field-content")

    for i, div in enumerate(divs):
        a = div.query_selector("a")
        if a and "CHÔMAGE" in a.inner_text().strip().upper():
            texte_avant = divs[i - 1].inner_text().strip() if i > 0 else ""
            texte_apres = divs[i + 1].inner_text().strip() if i < len(divs) - 1 else ""
            break
    else:
        print(" Lien CHÔMAGE non trouvé.")
        exit()

    
    try:
        valeur = float(texte_avant.replace("%", "").replace(",", "."))
    except:
        print(f" Impossible de convertir la valeur : {texte_avant}")
        exit()

    date_kpi = texte_apres.strip()

    
    if os.path.exists(EXCEL_PATH):
        df = pd.read_excel(EXCEL_PATH)
    else:
        df = pd.DataFrame(columns=["Type-KPI", "Date", "Valeur"])

    
    nouvelle_ligne = {"Type-KPI": "Par sexe", "Date": date_kpi, "Valeur": valeur}
    df = pd.concat([df, pd.DataFrame([nouvelle_ligne])], ignore_index=True)

    
    df.to_excel(EXCEL_PATH, index=False)
    print(" Données sauvegardées dans Excel.")
