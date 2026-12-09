import importlib.util
import json
import os
import re
import sys
import time
from datetime import date

from openpyxl import Workbook
from openpyxl.chart import PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.common.exceptions import NoSuchElementException
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.wait import WebDriverWait
from webdriver_manager.chrome import ChromeDriverManager

import fizz_infos


if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

if importlib.util.find_spec("fizz_infos_private") is not None:
    import fizz_infos_private
else:
    fizz_infos_private = None


TRANSLATIONS = {
    "en": {
        "saved_json": "Data saved to {filename}",
        "cycle_days_not_found": (
            "Could not determine the days remaining in the billing cycle "
            "from the Fizz page: {cycle_text!r}"
        ),
        "login_success": "Successfully logged in.",
        "usage_button_missing": (
            "No usage button was found after logging in. "
            "Check that the Fizz dashboard has loaded."
        ),
        "usage_extraction_complete": "Usage data extraction complete.",
        "management_button_missing": (
            "No phone number management button was found on the Fizz dashboard."
        ),
        "management_count_mismatch": (
            "The number of management buttons does not match the number of "
            "extracted phone numbers ({button_count} buttons, {phone_count} numbers)."
        ),
        "wallet_or_management_missing": (
            "Neither the wallet link nor the management button was found "
            "for {phone_number}."
        ),
        "wallet_balance_missing": (
            "Could not find the wallet balance for {phone_number}: {balance_text!r}"
        ),
        "wallet_extraction_complete": "Wallet balance extraction complete.",
        "price_missing": "Could not find a plan price for {phone_number}.",
        "price_unrecognized": (
            "Unrecognized Fizz price format for {phone_number}: {price_text!r}"
        ),
        "price_extraction_complete": "Plan price extraction complete.",
        "no_usage_data": "No usage data was extracted; the Excel file was not created.",
        "excel_created": "Excel report created: {filename}",
        "excel_opened": "Excel report opened automatically.",
        "excel_open_manually": "Open the Excel report manually: {filename}",
        "unknown_user": "Unknown user",
        "missing_credentials": (
            "Private credentials are not configured. Copy "
            "fizz_infos_private.example.py to fizz_infos_private.py and add "
            "your Fizz login details."
        ),
        "browser_closed": "Browser closed.",
        "unknown_language": "Unknown language: {language}",
        "user_name": "User",
        "phone_number": "Phone number",
        "wallet_balance": "Wallet balance ($)",
        "plan_price": "Plan price ($)",
        "pending_change": "Pending change",
        "cycle_days_remaining": "Days left in billing cycle",
        "total_usage_remaining": "Total data remaining (GB)",
        "data_type": "Data type",
        "total_gb": "Total (GB)",
        "remaining_gb": "Remaining (GB)",
        "remaining_percent": "Remaining (%)",
        "days_remaining": "Days remaining",
        "chart_title": "Data usage",
        "unlimited_data": "Unlimited data (24 hours)",
    },
    "fr": {
        "saved_json": "Données enregistrées dans {filename}",
        "cycle_days_not_found": (
            "Impossible de déterminer les jours restants du cycle à partir "
            "de la page Fizz : {cycle_text!r}"
        ),
        "login_success": "Connexion réussie.",
        "usage_button_missing": (
            "Aucun bouton d'utilisation détecté après la connexion. "
            "Vérifiez que le tableau de bord Fizz est chargé."
        ),
        "usage_extraction_complete": "Extraction des données d'utilisation terminée.",
        "management_button_missing": (
            "Aucun bouton de gestion de numéro détecté sur le tableau de bord Fizz."
        ),
        "management_count_mismatch": (
            "Le nombre de boutons de gestion ne correspond pas au nombre de "
            "numéros extraits ({button_count} boutons, {phone_count} numéros)."
        ),
        "wallet_or_management_missing": (
            "Ni le lien du portefeuille ni le bouton de gestion n'a été trouvé "
            "pour {phone_number}."
        ),
        "wallet_balance_missing": (
            "Solde du portefeuille introuvable pour {phone_number} : {balance_text!r}"
        ),
        "wallet_extraction_complete": "Extraction des soldes du portefeuille terminée.",
        "price_missing": "Prix introuvable pour le numéro {phone_number}.",
        "price_unrecognized": (
            "Format de prix Fizz non reconnu pour {phone_number} : {price_text!r}"
        ),
        "price_extraction_complete": "Extraction des tarifs terminée.",
        "no_usage_data": (
            "Aucune donnée d'utilisation extraite ; le fichier Excel n'a pas été créé."
        ),
        "excel_created": "Fichier Excel créé : {filename}",
        "excel_opened": "Le fichier Excel a été ouvert automatiquement.",
        "excel_open_manually": "Ouvrez manuellement le fichier Excel : {filename}",
        "unknown_user": "Utilisateur inconnu",
        "missing_credentials": (
            "Les identifiants privés ne sont pas configurés. Copiez "
            "fizz_infos_private.example.py vers fizz_infos_private.py et "
            "ajoutez vos identifiants Fizz."
        ),
        "browser_closed": "Navigateur fermé.",
        "unknown_language": "Langue inconnue : {language}",
        "user_name": "Utilisateur",
        "phone_number": "Numéro de téléphone",
        "wallet_balance": "Solde du portefeuille ($)",
        "plan_price": "Prix du forfait ($)",
        "pending_change": "Changement en attente",
        "cycle_days_remaining": "Jours restants au cycle",
        "total_usage_remaining": "Données totales restantes (Go)",
        "data_type": "Type de données",
        "total_gb": "Total (Go)",
        "remaining_gb": "Restants (Go)",
        "remaining_percent": "Restants (%)",
        "days_remaining": "Jours restants",
        "chart_title": "Utilisation des données",
        "unlimited_data": "Données illimitées (24 heures)",
    },
}

USAGE_BUTTON_XPATH = (
    '//*[@id="planRecommendationSeeUsageButton-btn" '
    'or @id="planSubstatusSeeUsageButton-btn" '
    'or @id="planRecommendationSeeUsageButton" '
    'or @id="planSubstatusSeeUsageButton"]'
)

LANGUAGE = fizz_infos.language
if LANGUAGE not in TRANSLATIONS:
    raise ValueError(
        f"fizz_infos.language must be 'en' or 'fr'. "
        f"Received: {LANGUAGE!r}"
    )


def translate(message_key, language=None, **values):
    selected_language = language or LANGUAGE
    if selected_language not in TRANSLATIONS:
        raise ValueError(
            TRANSLATIONS[LANGUAGE]["unknown_language"].format(
                language=selected_language
            )
        )
    return TRANSLATIONS[selected_language][message_key].format(**values)


def wait_for_element(driver, xpath, timeout=50):
    return WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((By.XPATH, xpath))
    )


def click_with_javascript(driver, element):
    driver.execute_script("arguments[0].scrollIntoView(true);", element)
    time.sleep(0.5)
    driver.execute_script("window.scrollBy(0, -50);")
    time.sleep(0.5)
    driver.execute_script("arguments[0].click();", element)


def save_json_file(data, filename="fizz_data.json"):
    with open(filename, "w", encoding="utf-8") as json_file:
        json.dump(data, json_file, ensure_ascii=False, indent=2)
    print(translate("saved_json", filename=filename))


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
        r"\b(\d+)\s+(?:days left in this payment cycle|"
        r"jours restants dans ce cycle de facturation)\b",
        page_text,
        re.IGNORECASE,
    )
    if visible_count:
        return int(visible_count.group(1))

    cycle_text = wait_for_element(driver, '//*[@id="billing-cycle"]').text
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
        "feb": 2, "february": 2, "fevr": 2, "févr": 2, "fevrier": 2, "février": 2,
        "mar": 3, "march": 3, "mars": 3,
        "apr": 4, "april": 4, "avr": 4, "avril": 4,
        "may": 5, "mai": 5,
        "jun": 6, "june": 6, "juin": 6,
        "jul": 7, "july": 7, "juil": 7, "juillet": 7,
        "aug": 8, "august": 8, "aout": 8, "août": 8,
        "sep": 9, "sept": 9, "september": 9, "septembre": 9,
        "oct": 10, "october": 10, "octobre": 10,
        "nov": 11, "november": 11, "novembre": 11,
        "dec": 12, "december": 12, "déc": 12,
        "decembre": 12, "décembre": 12,
    }
    date_pattern = re.compile(
        r"(?:(?P<month>[A-Za-zÀ-ÿ.]+)\s+(?P<day>\d{1,2})(?:,?\s+(?P<year>\d{4}))?"
        r"|(?P<day_first>\d{1,2})(?:er)?\s+(?P<month_first>[A-Za-zÀ-ÿ.]+)"
        r"(?:\s+(?P<year_first>\d{4}))?)",
        re.IGNORECASE,
    )
    cycle_dates = []
    for match in date_pattern.finditer(cycle_text):
        month_name = (
            match.group("month") or match.group("month_first")
        ).rstrip(".").lower()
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
        translate("cycle_days_not_found", cycle_text=cycle_text)
    )


def log_in_to_fizz(driver):
    if fizz_infos_private is None:
        raise RuntimeError(translate("missing_credentials"))
    username = getattr(fizz_infos_private, "fizz_login", "")
    password = getattr(fizz_infos_private, "fizz_password", "")
    if not username or not password:
        raise RuntimeError(translate("missing_credentials"))

    driver.get("https://zone.fizz.ca/dce/customer-ui-prod/login")
    username_field = WebDriverWait(driver, 50).until(
        EC.visibility_of_element_located((By.NAME, "identifier"))
    )
    password_field = WebDriverWait(driver, 50).until(
        EC.visibility_of_element_located((By.NAME, "credentials.passcode"))
    )
    username_field.send_keys(username)
    password_field.send_keys(password)
    password_field.send_keys(Keys.RETURN)
    wait_for_element(driver, USAGE_BUTTON_XPATH)
    print(translate("login_success"))


def extract_usage_data(driver):
    all_phone_data = []

    buttons = WebDriverWait(driver, 50).until(
        lambda current_driver: current_driver.find_elements(
            By.XPATH, USAGE_BUTTON_XPATH
        ),
        translate("usage_button_missing"),
    )

    for button_index in range(len(buttons)):
        wait_for_element(driver, USAGE_BUTTON_XPATH)
        buttons = driver.find_elements(By.XPATH, USAGE_BUTTON_XPATH)
        click_with_javascript(driver, buttons[button_index])
        wait_for_element(driver, '//*[@id="plan-usage-p"]')

        phone_data = {
            "phone_number": driver.find_element(By.ID, "plan-usage-p").text,
            "cycle_days_remaining": extract_cycle_days_remaining(driver),
            "total_usage_remaining": float(
                driver.find_element(
                    By.CSS_SELECTOR,
                    "#planUsageLeftHeading, #plan-usage-left-heading",
                ).text.split(" ")[0]
            ),
        }
        data_blocks = driver.find_elements(
            By.XPATH,
            '//div[contains(@class,"data-block") and '
            'not(contains(@class,"data-blocks")) and '
            'div[1][contains(@class,"usage-grade z-index-1")]]',
        )
        phone_data["data_details"] = [
            extract_data_block(block, phone_data["cycle_days_remaining"])
            for block in data_blocks
        ]
        all_phone_data.append(phone_data)

        driver.back()
        wait_for_element(driver, USAGE_BUTTON_XPATH)

    print(translate("usage_extraction_complete"))
    return all_phone_data


def extract_wallet_balances(driver, all_phone_data):
    action_button_xpath = '//*[@id="planRecommendationActionNameButton2-btn"]'
    back_to_management_xpath = '//*[@id="back-button-link-router-link"]'
    wallet_link_xpath = (
        '//*[self::span or self::a]'
        '[normalize-space(.)="Portefeuille" or normalize-space(.)="Wallet"]'
    )

    action_buttons = WebDriverWait(driver, 50).until(
        lambda current_driver: current_driver.find_elements(
            By.XPATH, action_button_xpath
        ),
        translate("management_button_missing"),
    )
    if len(action_buttons) != len(all_phone_data):
        raise ValueError(
            translate(
                "management_count_mismatch",
                button_count=len(action_buttons),
                phone_count=len(all_phone_data),
            )
        )

    for phone_index, phone_data in enumerate(all_phone_data):
        action_buttons = driver.find_elements(By.XPATH, action_button_xpath)
        click_with_javascript(driver, action_buttons[phone_index])

        WebDriverWait(driver, 50).until(
            lambda current_driver: (
                current_driver.find_elements(By.XPATH, wallet_link_xpath)
                or current_driver.find_elements(By.XPATH, back_to_management_xpath)
            ),
            translate(
                "wallet_or_management_missing",
                phone_number=phone_data["phone_number"],
            ),
        )
        back_navigation_count = 2
        if not driver.find_elements(By.XPATH, wallet_link_xpath):
            click_with_javascript(
                driver, wait_for_element(driver, back_to_management_xpath)
            )
            back_navigation_count += 1

        wallet_link = wait_for_element(driver, wallet_link_xpath)
        click_with_javascript(driver, wallet_link)

        balance_text = wait_for_element(driver, '//*[@id="wallet-balance2"]').text
        balance_raw = re.sub(r"[\s\u00a0\u202f]", "", balance_text).replace("$", "")
        balance_match = re.search(r"\d+(?:[,.]\d{1,2})?", balance_raw)
        if not balance_match:
            raise ValueError(
                translate(
                    "wallet_balance_missing",
                    phone_number=phone_data["phone_number"],
                    balance_text=balance_text,
                )
            )
        phone_data["wallet_balance"] = round(
            float(balance_match.group().replace(",", ".")), 2
        )

        if phone_index < len(all_phone_data) - 1:
            for _ in range(back_navigation_count):
                driver.back()
            wait_for_element(driver, action_button_xpath)

    print(translate("wallet_extraction_complete"))
    return all_phone_data


def extract_data_block(data_block, cycle_days_remaining):
    percent_element = data_block.find_element(
        By.XPATH, './/div[contains(@class,"usage-grade-level")]'
    )
    percent_remaining = float(percent_element.get_attribute("aria-valuenow"))
    try:
        amount_element = data_block.find_element(
            By.XPATH, './/div[contains(@class,"usage-amount")]'
        )
        amount_lines = amount_element.text.split("\n")
    except NoSuchElementException:
        amount_lines = ["0 MB", translate("unlimited_data")]

    amount_with_unit, data_type = amount_lines[0], amount_lines[1]
    quantity, unit = amount_with_unit.split(" ")
    quantity_value = float(quantity.replace(",", "."))
    normalized_unit = unit.casefold()
    if normalized_unit in ("mb", "mo"):
        total_amount = round(quantity_value / 1024, 2)
    elif normalized_unit in ("kb", "ko"):
        total_amount = round(quantity_value / (1024 * 1024), 2)
    else:
        total_amount = round(quantity_value, 2)
    used_amount = round(total_amount * (percent_remaining / 100), 2)

    try:
        days_element = data_block.find_element(
            By.XPATH, './/div[contains(@class,"usage-status")]'
        )
        days_text = days_element.text
        normalized_days_text = days_text.casefold()
        used_labels = ("used", "utilisé", "utilisée", "utilise", "utilisee")
        days_remaining = (
            0
            if normalized_days_text in used_labels
            else int(days_text.split("\n")[0])
        )
    except NoSuchElementException:
        days_remaining = 90 + cycle_days_remaining

    return {
        "percent_remaining": int(percent_remaining),
        "total_amount": total_amount,
        "used_amount": used_amount,
        "data_type": data_type,
        "days_remaining": days_remaining,
    }


def extract_plan_prices(driver, all_phone_data):
    driver.get("https://zone.fizz.ca/dce/customer-ui-prod/account/plan")
    wait_for_element(driver, '//*[@class="dizz-plan"]')
    plan_blocks = driver.find_elements(By.XPATH, '//*[@class="dizz-plan"]')

    extra_block_count = len(plan_blocks) - len(all_phone_data)
    if extra_block_count > 0:
        plan_blocks = plan_blocks[:-extra_block_count]

    private_users = getattr(fizz_infos_private, "users", {}) if fizz_infos_private else {}
    user_names = {**fizz_infos.users, **private_users}

    for plan_block in plan_blocks:
        phone_number = plan_block.find_element(
            By.XPATH, ".//*[contains(@class, 'text-underground-gray')]"
        ).text.strip()
        price_elements = plan_block.find_elements(
            By.CSS_SELECTOR, 'dizz-price [id$="-heading-2-heading"]'
        )
        if not price_elements:
            price_elements = plan_block.find_elements(
                By.XPATH, ".//div[contains(@class, 'h4')]/span"
            )
        if not price_elements:
            raise ValueError(
                translate("price_missing", phone_number=phone_number)
            )

        price_text = price_elements[0].text.strip()
        price_match = re.search(r"\d+(?:[,.]\d{1,2})?", price_text)
        if not price_match:
            raise ValueError(
                translate(
                    "price_unrecognized",
                    phone_number=phone_number,
                    price_text=price_text,
                )
            )
        price = round(float(price_match.group().replace(",", ".")), 2)

        pending_blocks = plan_block.find_elements(
            By.XPATH, './/*[@class="dizz-alert-message text-left"]'
        )
        pending = any(
            block.text.casefold().startswith(("pending", "en attente"))
            for block in pending_blocks
        )
        user_name = user_names.get(
            phone_number, translate("unknown_user")
        )

        for phone_data in all_phone_data:
            if phone_data["phone_number"] == phone_number:
                phone_data["price"] = price
                phone_data["pending"] = pending
                phone_data["user"] = user_name

    print(translate("price_extraction_complete"))
    return all_phone_data


def create_excel_report(data, filename="fizz_data.xlsx"):
    if not data:
        raise ValueError(translate("no_usage_data"))

    workbook = Workbook()
    workbook.remove(workbook.active)
    header_fill = PatternFill(
        start_color="DDEBF7", end_color="DDEBF7", fill_type="solid"
    )
    bold_font = Font(bold=True)
    border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    centered_alignment = Alignment(horizontal="center", vertical="center")

    for phone_data in data:
        user_name = phone_data.get("user", translate("unknown_user"))
        safe_name = re.sub(r'[:\\/*?\[\]]', "_", user_name)
        worksheet = workbook.create_sheet(title=safe_name[:31])

        worksheet.append([translate("user_name"), user_name])
        worksheet.append(
            [translate("phone_number"), phone_data["phone_number"]]
        )
        worksheet.append(
            [translate("wallet_balance"), phone_data["wallet_balance"]]
        )
        worksheet.append(
            [translate("plan_price"), phone_data.get("price", 0)]
        )
        worksheet.append(
            [translate("pending_change"), phone_data.get("pending", False)]
        )
        worksheet.append(
            [
                translate("cycle_days_remaining"),
                phone_data["cycle_days_remaining"],
            ]
        )
        worksheet.append(
            [
                translate("total_usage_remaining"),
                phone_data["total_usage_remaining"],
            ]
        )
        worksheet.append([])

        headers = [
            translate("data_type"),
            translate("total_gb"),
            translate("remaining_gb"),
            translate("remaining_percent"),
            translate("days_remaining"),
        ]
        worksheet.append(headers)
        for cell in worksheet[9]:
            cell.fill = header_fill
            cell.font = bold_font
            cell.border = border
            cell.alignment = centered_alignment

        for data_block in phone_data["data_details"]:
            worksheet.append(
                [
                    data_block["data_type"],
                    data_block["total_amount"],
                    data_block["used_amount"],
                    data_block["percent_remaining"],
                    data_block["days_remaining"],
                ]
            )

        for column in worksheet.columns:
            max_length = max(
                len(str(cell.value)) if cell.value else 0 for cell in column
            )
            worksheet.column_dimensions[
                get_column_letter(column[0].column)
            ].width = max(12, max_length + 2)

        chart = PieChart()
        chart.title = translate("chart_title")
        data_reference = Reference(
            worksheet,
            min_col=2,
            max_col=3,
            min_row=9,
            max_row=9 + len(phone_data["data_details"]),
        )
        categories_reference = Reference(
            worksheet,
            min_col=1,
            max_col=1,
            min_row=10,
            max_row=9 + len(phone_data["data_details"]),
        )
        chart.add_data(data_reference, titles_from_data=True)
        chart.set_categories(categories_reference)
        worksheet.add_chart(chart, "G3")

    workbook.save(filename)
    print(translate("excel_created", filename=filename))
    open_file = getattr(os, "startfile", None)
    if open_file is None:
        print(translate("excel_open_manually", filename=filename))
        return
    try:
        open_file(filename)
        print(translate("excel_opened"))
    except OSError:
        print(translate("excel_open_manually", filename=filename))


def main():
    if fizz_infos_private is None or not getattr(
        fizz_infos_private, "fizz_login", ""
    ) or not getattr(fizz_infos_private, "fizz_password", ""):
        raise RuntimeError(translate("missing_credentials"))

    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service)

    base_filename = f"Fizz_{date.today()}"
    excel_filename = f"{base_filename}.xlsx"
    suffix = 1
    while os.path.isfile(excel_filename):
        excel_filename = f"{base_filename}_{suffix}.xlsx"
        suffix += 1

    try:
        log_in_to_fizz(driver)
        phone_data = extract_usage_data(driver)
        phone_data = extract_wallet_balances(driver, phone_data)
        phone_data = extract_plan_prices(driver, phone_data)
        create_excel_report(phone_data, excel_filename)
    finally:
        driver.quit()
        print(translate("browser_closed"))


if __name__ == "__main__":
    main()
