from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.wait import WebDriverWait
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.chart import PieChart, Reference
import os
import time
import json
import fizz_infos
import re
from datetime import date
from webdriver_manager.chrome import ChromeDriverManager


# ============================
# ===  UTILITAIRES GÉNÉRAUX ===
# ============================

def wait_for(driver, xpath, timeout=50):
    return WebDriverWait(driver, timeout).until(EC.presence_of_element_located((By.XPATH, xpath)))

def js_click(driver, element):
    driver.execute_script("arguments[0].scrollIntoView(true);", element)
    time.sleep(0.5)
    driver.execute_script("window.scrollBy(0, -50);")
    time.sleep(0.5)
    driver.execute_script("arguments[0].click();", element)

def save_json(data, filename="fichier_json.json"):
    with open(filename, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print(f"✅ Données sauvegardées dans {filename}")


def extract_cycle_days_remaining(driver):
    day_count_ids = (
        "plan-usage-days-left-payment-cycle-text",
        "plan-usage-days-left-payment-cycle-text2",
        "plan-usage-days-left-payment-cycle-text3",
    )
    for element_id in day_count_ids:
        for element in driver.find_elements(By.ID, element_id):
            match = re.search(r"\d+", element.text)
            if match:
                return int(match.group())

    page_text = driver.find_element(By.TAG_NAME, "body").text
    visible_count = re.search(
        r"\b(\d+)\s+days left in this payment cycle\b",
        page_text,
        re.IGNORECASE,
    )
    if visible_count:
        return int(visible_count.group(1))

    cycle_text = wait_for(driver, '//*[@id="billing-cycle"]').text
    iso_dates = re.findall(r"\b\d{4}-\d{2}-\d{2}\b", cycle_text)
    if len(iso_dates) >= 2:
        try:
            cycle_end = date.fromisoformat(iso_dates[-1])
        except ValueError:
            pass
        else:
            return max((cycle_end - date.today()).days + 1, 0)

    month_numbers = {
        "jan": 1, "january": 1, "janv": 1, "janvier": 1,
        "feb": 2, "february": 2, "févr": 2, "fevr": 2, "février": 2, "fevrier": 2,
        "mar": 3, "march": 3, "mars": 3,
        "apr": 4, "april": 4, "avr": 4, "avril": 4,
        "may": 5, "mai": 5,
        "jun": 6, "june": 6, "juin": 6,
        "jul": 7, "july": 7, "juil": 7, "juillet": 7,
        "aug": 8, "august": 8, "août": 8, "aout": 8,
        "sep": 9, "sept": 9, "september": 9, "septembre": 9,
        "oct": 10, "october": 10, "octobre": 10,
        "nov": 11, "november": 11, "novembre": 11,
        "dec": 12, "december": 12, "déc": 12, "décembre": 12, "decembre": 12,
    }
    date_pattern = re.compile(
        r"(?:(?P<month>[A-Za-zÀ-ÿ.]+)\s+(?P<day>\d{1,2})(?:,?\s+(?P<year>\d{4}))?"
        r"|(?P<day_first>\d{1,2})(?:er)?\s+(?P<month_first>[A-Za-zÀ-ÿ.]+)"
        r"(?:\s+(?P<year_first>\d{4}))?)",
        re.IGNORECASE,
    )
    cycle_dates = []
    for match in date_pattern.finditer(cycle_text):
        month_name = (match.group("month") or match.group("month_first")).rstrip(".").lower()
        month = month_numbers.get(month_name)
        if month is None:
            continue
        day = int(match.group("day") or match.group("day_first"))
        year_text = match.group("year") or match.group("year_first")
        cycle_dates.append((month, day, int(year_text) if year_text else None))

    if len(cycle_dates) >= 2:
        start_month, start_day, start_year = cycle_dates[0]
        end_month, end_day, end_year = cycle_dates[-1]
        current_date = date.today()
        start_year = start_year or current_date.year
        end_year = end_year or start_year + (end_month < start_month)
        try:
            cycle_end = date(end_year, end_month, end_day)
            date(start_year, start_month, start_day)
        except ValueError:
            cycle_end = None
        if cycle_end is not None:
            return max((cycle_end - current_date).days + 1, 0)

    raise ValueError(
        f"Impossible de déterminer les jours restants du cycle à partir de la page Fizz : {cycle_text!r}"
    )


# ============================
# ===  CONNEXION FIZZ ===
# ============================

def fizz_login(driver):
    driver.get("https://zone.fizz.ca/dce/customer-ui-prod/login")
    username_field = WebDriverWait(driver, 50).until(
        EC.visibility_of_element_located((By.NAME, "identifier"))
    )
    password_field = WebDriverWait(driver, 50).until(
        EC.visibility_of_element_located((By.NAME, "credentials.passcode"))
    )
    username_field.send_keys(fizz_infos.fizz_login)
    password_field.send_keys(fizz_infos.fizz_password)
    password_field.send_keys(Keys.RETURN)
    wait_for(driver, '//*[contains(text(),"usage")]')
    print("✅ Connexion réussie.")


# =====================================
# ===  EXTRACTION DES BLOCS USAGES  ===
# =====================================

def extract_usage_blocks(driver):
    button_xpath = (
        '//*[@id="planRecommendationSeeUsageButton-btn" '
        'or @id="planSubstatusSeeUsageButton-btn" '
        'or @id="planRecommendationSeeUsageButton" '
        'or @id="planSubstatusSeeUsageButton"]'
    )
    infos_all_numbers = []

    buttons = WebDriverWait(driver, 50).until(
        lambda current_driver: current_driver.find_elements(By.XPATH, button_xpath),
        "Aucun bouton d'usage détecté après la connexion; vérifiez que le tableau de bord Fizz est chargé."
    )

    for i in range(len(buttons)):
        wait_for(driver, button_xpath)
        buttons = driver.find_elements(By.XPATH, button_xpath) #pourquoi cette ligne?
        button_i = buttons[i] # à modifier pour mettre directement Buttons[i]
        js_click(driver, button_i)
        wait_for(driver, '//*[@id="plan-usage-p"]')

        infos = {}
        infos["num_telephonne"] = driver.find_element(By.ID, "plan-usage-p").text
        infos["jours_restants_cycle"] = extract_cycle_days_remaining(driver)
        # infos["grand_total_usage"] = float(driver.find_element(By.ID, "planUsageLeftHeading").text.split(" ")[0])
        infos["grand_total_usage"] = float(driver.find_element(By.CSS_SELECTOR, "#planUsageLeftHeading, #plan-usage-left-heading").text.split(" ")[0])
        data_blocks = driver.find_elements(
            By.XPATH,
            '//div[contains(@class,"data-block") and not(contains(@class,"data-blocks")) and div[1][contains(@class,"usage-grade z-index-1")]]'
        )
        """
        ### DEBUG ###
        print()
        print(infos["num_telephonne"])
        for i in data_blocks:
            print()
            print("iteration: ",i)
            print(i.get_attribute("outerHTML"))
        print()
        ### DEBUG ###
        """
        data_list = []
        for bloc in data_blocks:
            dict_data = extract_data_block(bloc, infos["jours_restants_cycle"])
            data_list.append(dict_data)

        infos["data_details"] = data_list
        infos_all_numbers.append(infos)

        driver.back()
        wait_for(driver, button_xpath)

    print("✅ Extraction des usages complétée.")
    return infos_all_numbers


def extract_wallet_balances(driver, infos_all_numbers):
    action_button_xpath = '//*[@id="planRecommendationActionNameButton2-btn"]'
    back_to_management_xpath = '//*[@id="back-button-link-router-link"]'
    wallet_link_xpath = (
        '//*[self::span or self::a]'
        '[normalize-space(.)="Portefeuille" or normalize-space(.)="Wallet"]'
    )

    action_buttons = WebDriverWait(driver, 50).until(
        lambda current_driver: current_driver.find_elements(By.XPATH, action_button_xpath),
        "Aucun bouton de gestion de numéro détecté sur le tableau de bord Fizz."
    )
    if len(action_buttons) != len(infos_all_numbers):
        raise ValueError(
            "Le nombre de boutons de gestion ne correspond pas au nombre de numéros "
            f"extraits ({len(action_buttons)} boutons, {len(infos_all_numbers)} numéros)."
        )

    for i, info in enumerate(infos_all_numbers):
        action_buttons = driver.find_elements(By.XPATH, action_button_xpath)
        js_click(driver, action_buttons[i])

        WebDriverWait(driver, 50).until(
            lambda current_driver: (
                current_driver.find_elements(By.XPATH, wallet_link_xpath)
                or current_driver.find_elements(By.XPATH, back_to_management_xpath)
            ),
            f"Ni le lien portefeuille ni le bouton de gestion n'a été trouvé pour {info['num_telephonne']}.",
        )
        back_navigation_count = 2
        if not driver.find_elements(By.XPATH, wallet_link_xpath):
            js_click(driver, wait_for(driver, back_to_management_xpath))
            back_navigation_count += 1

        wallet_link = wait_for(driver, wallet_link_xpath)
        js_click(driver, wallet_link)

        balance_text = wait_for(driver, '//*[@id="wallet-balance2"]').text
        balance_raw = re.sub(r"[\s\u00a0\u202f]", "", balance_text).replace("$", "")
        balance_match = re.search(r"\d+(?:[,.]\d{1,2})?", balance_raw)
        if not balance_match:
            raise ValueError(
                f"Solde du portefeuille introuvable pour {info['num_telephonne']} : "
                f"{balance_text!r}"
            )
        info["wallet_balance"] = round(
            float(balance_match.group().replace(",", ".")), 2
        )

        if i < len(infos_all_numbers) - 1:
            for _ in range(back_navigation_count):
                driver.back()
            wait_for(driver, action_button_xpath)

    print("✅ Extraction des soldes de portefeuille complétée.")
    return infos_all_numbers


def extract_data_block(bloc, jours_restants_cycle):
    bloc_percent = bloc.find_element(By.XPATH, './/div[contains(@class,"usage-grade-level")]')
    percent_float = float(bloc_percent.get_attribute("aria-valuenow"))
    try:
        bloc_amount_and_type = bloc.find_element(By.XPATH, './/div[contains(@class,"usage-amount")]')
        lines = bloc_amount_and_type.text.split("\n")
    except:
        lines = ['0 MB', 'DataIllimite24H']
    amount_with_unit, data_type = lines[0], lines[1]
    qty, unit = amount_with_unit.split(" ")
    total_amount = round(float(qty) / 1024, 2) if unit == "MB" else round(float(qty), 2)

    used_amount = round(total_amount * (percent_float / 100), 2)

    try:
        bloc_days_left = bloc.find_element(By.XPATH, './/div[contains(@class,"usage-status")]')
        nb_day_left_dirty = bloc_days_left.text
        nb_day_left = 0 if nb_day_left_dirty == "Used" else int(nb_day_left_dirty.split("\n")[0])
    except:
        nb_day_left = 90 + jours_restants_cycle

    return {
        "percent": int(percent_float),
        "amount_total": total_amount,
        "amount_used": used_amount,
        "data_type": data_type,
        "Bloc_jours_restants": nb_day_left
    }


# =======================================
# ===  EXTRACTION DES TARIFS ===
# =======================================

def extract_plan_prices(driver, infos_all_numbers):
    driver.get("https://zone.fizz.ca/dce/customer-ui-prod/account/plan")
    wait_for(driver, '//*[@class="dizz-plan"]')
    bloc_numbers = driver.find_elements(By.XPATH, '//*[@class="dizz-plan"]')

    diff = len(bloc_numbers) - len(infos_all_numbers)
    if diff > 0:
        bloc_numbers = bloc_numbers[:-diff]

    for bloc in bloc_numbers:
        tel_number = bloc.find_element(By.XPATH, ".//*[contains(@class, 'text-underground-gray')]").text.strip()
        price_elements = bloc.find_elements(
            By.CSS_SELECTOR,
            'dizz-price [id$="-heading-2-heading"]'
        )
        if not price_elements:
            price_elements = bloc.find_elements(
                By.XPATH,
                ".//div[contains(@class, 'h4')]/span"
            )
        if not price_elements:
            raise ValueError(f"Prix introuvable pour le numéro {tel_number}.")

        price_raw = price_elements[0].text.strip()
        price_match = re.search(r"\d+(?:[,.]\d{1,2})?", price_raw)
        if not price_match:
            raise ValueError(f"Format de prix Fizz non reconnu pour {tel_number} : {price_raw!r}")
        price_clean = round(float(price_match.group().replace(",", ".")), 2)

        change_pending_blocs = bloc.find_elements(By.XPATH, './/*[@class="dizz-alert-message text-left"]')

        pending = False
        for b in change_pending_blocs:
            if b.text.startswith("Pending"):
                pending = True
                break

        user_name = fizz_infos.users.get(tel_number, "Utilisateur inconnu")

        for info in infos_all_numbers:
            if info["num_telephonne"] == tel_number:
                info["prix"] = price_clean
                info["pending"] = pending
                info["utilisateur"] = user_name

    print("✅ Extraction des tarifs complétée.")
    return infos_all_numbers


# ==========================================
# ===  CREATION DU FICHIER EXCEL STYLÉ ===
# ==========================================

def create_excel_file(data, filename="fichier_fizz.xlsx"):
    if not data:
        raise ValueError("Aucune donnée d'usage extraite; le fichier Excel n'a pas été créé.")

    wb = Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    bold_font = Font(bold=True)
    border = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    align_center = Alignment(horizontal="center", vertical="center")

    for info in data:
        raw_name = info.get("utilisateur", "Utilisateur inconnu")
        safe_name = re.sub(r'[:\\/*?\[\]]', "_", raw_name)  # remplace caractères interdits
        sheet_name = safe_name[:31]
        sheet = wb.create_sheet(title=sheet_name)

        # Informations principales
        sheet.append(["Nom de l'utilisateur", info["utilisateur"]])
        sheet.append(["Numéro de téléphone", info["num_telephonne"]])
        sheet.append(["Solde du portefeuille ($)", info["wallet_balance"]])
        sheet.append(["Prix ($)", info.get("prix", 0)])
        sheet.append(["Changement en attente", info.get("pending", False)])
        sheet.append(["Jours restants du cycle", info["jours_restants_cycle"]])
        sheet.append(["Grand total GB restants", info["grand_total_usage"]])
        sheet.append([])

        # Entête tableau
        headers = ["Type de données", "Total (GB)", "Restants (GB)", "Restants (%)", "Jours restants"]
        sheet.append(headers)
        for cell in sheet[9]:
            cell.fill = header_fill
            cell.font = bold_font
            cell.border = border
            cell.alignment = align_center

        # Données
        for bloc in info["data_details"]:
            sheet.append([
                bloc["data_type"],
                bloc["amount_total"],
                bloc["amount_used"],
                bloc["percent"],
                bloc["Bloc_jours_restants"]
            ])

        # Ajustement colonnes
        for col in sheet.columns:
            max_len = max(len(str(c.value)) if c.value else 0 for c in col)
            sheet.column_dimensions[get_column_letter(col[0].column)].width = max(12, max_len + 2)

        # Création du graphique
        chart = PieChart()
        chart.title = "Utilisation des données"
        #chart.y_axis.title = "GB"
        #chart.x_axis.title = "Type de données"

        data_ref = Reference(sheet, min_col=2, max_col=3, min_row=9, max_row=9 + len(info["data_details"]))
        cats_ref = Reference(sheet, min_col=1, max_col=1, min_row=10, max_row=9 + len(info["data_details"]))
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)

        sheet.add_chart(chart, "G3")

    wb.save(filename)
    print(f"✅ Fichier Excel stylé créé : {filename}")

    # Ouvre automatiquement le fichier Excel (Windows)
    try:
        os.startfile(filename)
        print("📂 Fichier Excel ouvert automatiquement.")
    except Exception:
        print("ℹ️ Ouvre manuellement le fichier :", filename)


# ===============================
# ===  MAIN SCRIPT EXECUTION  ===
# ===============================

def main():
    service = Service(ChromeDriverManager().install()) # pour mettre à jour le chrome driver
    driver = webdriver.Chrome(service=service) # ouvrir le navigateur à l'aide du chrome driver

    base = f"Fizz_{date.today()}"
    excel_filename = f"{base}.xlsx"
    i = 1
    while os.path.isfile(excel_filename): # si le fichier existe, ajoute un numéro au nom
        excel_filename = f"{base}_{i}.xlsx"
        i += 1

    try:
        fizz_login(driver)
        infos_all_numbers = extract_usage_blocks(driver)
        infos_all_numbers = extract_wallet_balances(driver, infos_all_numbers)
        infos_all_numbers = extract_plan_prices(driver, infos_all_numbers)
        #save_json(infos_all_numbers)
        create_excel_file(infos_all_numbers, excel_filename)
    finally:
        #input("Appuyez sur Entrée pour quitter...")
        driver.quit()
        print("🚪 Navigateur fermé.")


if __name__ == "__main__":
    main()

