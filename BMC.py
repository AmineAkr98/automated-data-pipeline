import os, re, sys
import openpyxl
from openpyxl.styles import numbers
from datetime import datetime
from playwright.sync_api import sync_playwright
from rapidfuzz import fuzz
from datetime import datetime, date

save_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\\"
file_name = "BILLETS_ET_MONNAIES_EN_CIRCULATION.xlsx"

def convert_cell_value(val):
    val = val.strip()
    try: return float(val.replace(",", "."))
    except ValueError: pass
    match = re.match(r"^(\d{1,2})/(\d{1,2})$", val)
    if match:
        day, month = int(match.group(1)), int(match.group(2))
        return datetime(datetime.now().year, month, day)
    return val

def append_row_to_excel(file_path, row_data):
    wb = openpyxl.load_workbook(file_path)
    sheet = wb.active
    is_single_row = isinstance(row_data[0], str) or isinstance(row_data[0], float)
    last_date_cell = sheet.cell(row=sheet.max_row, column=2).value if sheet.max_row > 1 else None
    new_data_added = False

    if is_single_row:
        converted = [convert_cell_value(val) for val in row_data]

        
        today_year = datetime.today().year
        raw_date = row_data[1]

        
        if isinstance(raw_date, str) and len(raw_date.split("/")) == 2:
            raw_date = f"{raw_date}/{today_year}"

        try:
            parsed_date = datetime.strptime(raw_date, "%d/%m/%Y").date()
        except:
            parsed_date = None

        converted[1] = parsed_date  

        
        if not (
            isinstance(last_date_cell, datetime) and parsed_date and
            (last_date_cell.day, last_date_cell.month) == (parsed_date.day, parsed_date.month)
        ):
            sheet.append(converted)

            for i, val in enumerate(converted, start=1):
                cell = sheet.cell(row=sheet.max_row, column=i)
                if isinstance(val, float):
                    cell.number_format = numbers.FORMAT_NUMBER_00
                elif isinstance(val,date):  
                    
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
        if fuzz.partial_ratio(current_text.lower(), "iii- billets et monnaies en circulation") > 85:
            cible_index = i + 1
            break

    if cible_index is not None and cible_index < all_tbodies.count():
        tbody_cible = all_tbodies.nth(cible_index)
        row = tbody_cible.locator("tr").first
        cells = row.locator("td")
        row_data = ["BILLETS ET MONNAIES EN CIRCULATION"]
        count_valid = 0
        for i in range(cells.count()):
            value = cells.nth(i).inner_text().strip()
            if value and not re.search(r"[A-Za-z]", value):
                row_data.append(value)
                count_valid += 1
            if count_valid == 2: break
        if row_data:
            added = append_row_to_excel(save_path + file_name, row_data)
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
        print(" Section 'BILLETS ET MONNAIES EN CIRCULATION' non trouvée.")
        sys.exit(1)
    browser.close()
