import os, sys
import openpyxl
from openpyxl.styles import numbers
from datetime import datetime
from playwright.sync_api import sync_playwright
from rapidfuzz import fuzz

save_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\\"
file_name = "Avoirs.xlsx"

def convert_cell_value(val):
    try: return float(val.replace(",", "."))
    except: return val

def append_row_to_excel(file_path, row_data):
    wb = openpyxl.load_workbook(file_path)
    sheet = wb.active
    last_date_cell = sheet.cell(row=sheet.max_row, column=2).value if sheet.max_row > 1 else None
    new_data_added = False

    for row in row_data:
        today_year = datetime.today().year
        raw_date = row[1]

        
        if len(raw_date.split("/")) == 2:
            raw_date = f"{raw_date}/{today_year}"

        try:
            parsed_date = datetime.strptime(raw_date, "%d/%m/%Y").date()
        except:
            parsed_date = None

        converted = [convert_cell_value(val) for val in row]

        
        converted[1] = parsed_date

        if last_date_cell != parsed_date:
            sheet.append(converted)
            
            cell = sheet.cell(row=sheet.max_row, column=2)
            cell.number_format = "dd-mmm-yy"
            new_data_added = True

    wb.save(file_path)
    wb.close()
    return new_data_added

with sync_playwright() as p:
    browser = p.chromium.launch(headless=False)
    page = browser.new_page()
    page.goto("https://www.bct.gov.tn/bct/siteprod/indicateurs.jsp", timeout=60000)
    page.wait_for_load_state("networkidle")

    all_tbodies = page.locator("xpath=//table//tbody")
    cible_index = None
    for i in range(all_tbodies.count()):
        current_text = all_tbodies.nth(i).inner_text().strip()
        if fuzz.partial_ratio(current_text.lower(), "ix- avoirs nets en devises de la bct") > 85:
            cible_index = i + 1; break

    collected_rows = []
    if cible_index is not None and cible_index + 1 < all_tbodies.count():
        for offset in range(2):
            tbody = all_tbodies.nth(cible_index + offset)
            rows = tbody.locator("tr")
            for r in range(rows.count()):
                cells = rows.nth(r).locator("td")
                row_data = [cells.nth(k).inner_text().strip() for k in range(min(3, cells.count()))]
                if row_data and any(val.strip() for val in row_data):
                    collected_rows.append(row_data)
        if collected_rows:
            added = append_row_to_excel(save_path + file_name, collected_rows)
            if added:
                print(" Données ajoutées dans Excel.")
                sys.exit(0)
            else:
                print(" Données déjà présentes dans Excel.")
                sys.exit(1)
        else:
            print(" Ligne vide ou invalide trouvée.")
            sys.exit(2)
    else:
        print(" Section 'Avoirs' non trouvée.")
        sys.exit(1)
    browser.close()
