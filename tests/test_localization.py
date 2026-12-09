import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl
from selenium.common.exceptions import NoSuchElementException

import fizz_scrap_excel


class FakeElement:
    def __init__(self, text="", attribute_value=None):
        self.text = text
        self.attribute_value = attribute_value

    def get_attribute(self, name):
        return self.attribute_value


class FakeDataBlock:
    def find_element(self, by, selector):
        if "usage-grade-level" in selector:
            return FakeElement(attribute_value="50")
        if "usage-amount" in selector:
            return FakeElement(text="1024 Mo\nDonnées mobiles")
        if "usage-status" in selector:
            return FakeElement(text="Utilisé")
        raise NoSuchElementException(selector)


class LocalizationTests(unittest.TestCase):
    def test_translation_uses_requested_language(self):
        self.assertEqual(
            fizz_scrap_excel.translate("login_success", language="en"),
            "Successfully logged in.",
        )
        self.assertEqual(
            fizz_scrap_excel.translate("login_success", language="fr"),
            "Connexion réussie.",
        )

    def test_excel_report_uses_requested_language(self):
        report_data = [
            {
                "user": "Example User",
                "phone_number": "+1 555-0101",
                "wallet_balance": 10.0,
                "price": 25.0,
                "pending": False,
                "cycle_days_remaining": 12,
                "total_usage_remaining": 5.0,
                "data_details": [
                    {
                        "data_type": "Example data",
                        "total_amount": 5.0,
                        "used_amount": 2.5,
                        "percent_remaining": 50,
                        "days_remaining": 12,
                    }
                ],
            }
        ]

        with tempfile.TemporaryDirectory() as temporary_directory:
            for language, expected_title, expected_header in (
                ("en", "Data usage", "Phone number"),
                ("fr", "Utilisation des données", "Numéro de téléphone"),
            ):
                report_path = Path(temporary_directory) / f"{language}.xlsx"
                with (
                    patch.object(fizz_scrap_excel, "LANGUAGE", language),
                    patch.object(fizz_scrap_excel.os, "startfile", create=True),
                ):
                    fizz_scrap_excel.create_excel_report(
                        report_data, str(report_path)
                    )

                workbook = openpyxl.load_workbook(report_path)
                worksheet = workbook["Example User"]
                self.assertEqual(worksheet["A2"].value, expected_header)
                self.assertEqual(
                    worksheet._charts[0].title.tx.rich.p[0].r[0].t,
                    expected_title,
                )

    def test_extracts_french_data_units_and_status(self):
        result = fizz_scrap_excel.extract_data_block(FakeDataBlock(), 8)

        self.assertEqual(result["total_amount"], 1.0)
        self.assertEqual(result["days_remaining"], 0)


if __name__ == "__main__":
    unittest.main()
