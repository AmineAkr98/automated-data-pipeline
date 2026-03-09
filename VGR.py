import os, re, sys
import openpyxl
from openpyxl.styles import numbers
from datetime import datetime
from playwright.sync_api import sync_playwright
from rapidfuzz import fuzz
from datetime import datetime, date

save_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\\"
file_name = "Volume_global_du_refinancement.xlsx"

def convert_cell_value(val):
    val = val.strip()
    try: return float(val.replace(",", "."))
    except ValueError: return val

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
    try:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()
        page.goto("https://www.bct.gov.tn/bct/siteprod/indicateurs.jsp", timeout=60000)
        page.wait_for_load_state("networkidle")

        tbodies = page.locator("xpath=//table//tbody")
        found = False

        for i in range(tbodies.count()):
            rows = tbodies.nth(i).locator("tr")
            for j in range(rows.count()):
                row = rows.nth(j)
                first_cell = row.locator("td").first.inner_text().strip()
                if fuzz.partial_ratio(first_cell.lower(), "volume global du refinancement") >= 85:
                    tds = row.locator("td")
                    row_data = [tds.nth(k).inner_text().strip() for k in range(min(3, tds.count()))]

                    if row_data:
                        added = append_row_to_excel(save_path + file_name, row_data)
                        browser.close()
                        if added:
                            print("0 - Données ajoutées dans Excel.")
                            sys.exit(0)
                        else:
                            print("1 - Données déjà présentes dans Excel.")
                            sys.exit(1)

                    found = True
                    break
            if found:
                break

        browser.close()
        print("2 - Section 'Volume global du refinancement' non trouvée ou ligne vide.")
        sys.exit(2)

    except Exception as e:
        print("2 - Erreur lors du scraping :", e)
        try: browser.close()
        except: pass
        sys.exit(2)

