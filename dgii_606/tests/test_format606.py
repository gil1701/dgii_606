import importlib.util
import unittest
from datetime import date
from io import BytesIO
from zipfile import ZipFile

from dgii_606.format606 import (
    build_excel,
    build_txt,
    infer_identification_type,
    parse_excel,
    submission_total,
    validate_submission,
)


def make_detail(**updates):
    detail = {
        "supplier_tax_id": "101000000",
        "identification_type": "1",
        "goods_service_type": "02 - Trabajos, suministros y servicios",
        "invoice_number": "B0100000001",
        "modified_invoice_number": "",
        "purchase_date": date(2025, 1, 15),
        "payment_date": None,
        "services_amount": "100.00",
        "goods_amount": None,
        "itbis_billed": "18.00",
        "itbis_withheld": None,
        "itbis_proportionality": None,
        "itbis_cost": None,
        "itbis_perceived": None,
        "income_withholding_type": "",
        "income_withheld": None,
        "isr_perceived": None,
        "selective_consumption_tax": None,
        "other_taxes": None,
        "legal_tip": None,
        "payment_method": "02 - Cheque / transferencia",
    }
    detail.update(updates)
    return detail


def make_submission(*details):
    return {"tax_id": "123456789", "period": "202501", "details": list(details or [make_detail()])}


class Format606Tests(unittest.TestCase):
    def test_infers_identification_type_from_identifier_pattern(self):
        self.assertEqual(infer_identification_type("101000000"), "1")
        self.assertEqual(infer_identification_type("00100000000"), "2")
        self.assertEqual(infer_identification_type("P1234567"), "3")
        self.assertEqual(infer_identification_type("1234567890"), "3")

    def test_accepts_passport_identifier_and_exports_its_type(self):
        submission = make_submission(make_detail(supplier_tax_id="P1234567", identification_type="3"))
        numeric_passport = make_submission(make_detail(supplier_tax_id="1234567890", identification_type="3"))

        self.assertEqual(validate_submission(submission), [])
        self.assertEqual(build_txt(submission).splitlines()[1].split("|")[:2], ["P1234567", "3"])
        self.assertEqual(validate_submission(numeric_passport), [])
        self.assertEqual(build_txt(numeric_passport).splitlines()[1].split("|")[:2], ["1234567890", "3"])

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_imports_passport_identifier_without_padding(self):
        submission = make_submission(make_detail(supplier_tax_id="P1234567", identification_type="3"))

        imported = parse_excel(build_excel(submission))
        self.assertEqual(imported["details"][0]["supplier_tax_id"], "P1234567")
        self.assertEqual(imported["details"][0]["identification_type"], "3")

    def test_preserves_manually_selected_identification_type(self):
        submission = make_submission(make_detail(identification_type="2"))

        self.assertEqual(build_txt(submission).splitlines()[1].split("|")[1], "2")

    def test_builds_txt_header_and_23_detail_fields(self):
        result = build_txt(make_submission()).splitlines()

        self.assertEqual(result[0], "606|123456789|202501|1")
        fields = result[1].split("|")
        self.assertEqual(len(fields), 23)
        self.assertEqual(fields[0:7], ["101000000", "1", "02", "B0100000001", "", "20250115", ""])
        self.assertEqual(fields[7:11], ["100.00", "", "100.00", "18.00"])
        self.assertEqual(fields[14], "18.00")
        self.assertEqual(fields[-1], "02")

    def test_rejects_duplicate_ncf_for_same_supplier(self):
        submission = make_submission(make_detail(), make_detail())

        errors = validate_submission(submission)

        self.assertTrue(any("NCF repetido" in error for error in errors))

    def test_same_ncf_for_different_supplier_is_allowed(self):
        submission = make_submission(make_detail(), make_detail(supplier_tax_id="102000000"))

        self.assertEqual(validate_submission(submission), [])

    def test_accepts_electronic_ncf_type_e31(self):
        submission = make_submission(make_detail(invoice_number="E310008778098"))

        self.assertEqual(validate_submission(submission), [])

    def test_minor_expense_ncf_must_use_filer_identification(self):
        submission = make_submission(make_detail(invoice_number="B1300000001"))

        errors = validate_submission(submission)

        self.assertTrue(any("Gastos menores" in error for error in errors))

    def test_invalid_period_and_date_are_reported(self):
        submission = make_submission(make_detail(purchase_date="2025-02-31"))
        submission["period"] = "202513"

        errors = validate_submission(submission)

        self.assertTrue(any("Período" in error for error in errors))
        self.assertTrue(any("Fecha del comprobante" in error for error in errors))

    def test_submission_total_subtracts_credit_note_04(self):
        submission = make_submission(
            make_detail(),
            make_detail(invoice_number="B0400000001", supplier_tax_id="102000000", services_amount="25.50"),
        )

        self.assertEqual(submission_total(submission), 74.50)

    def test_exports_block_invalid_reports(self):
        with self.assertRaisesRegex(ValueError, "No se puede generar"):
            build_txt(make_submission(make_detail(invoice_number="invalido")))

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_creates_excel_workbook_with_format_headers(self):
        content = build_excel(make_submission())

        with ZipFile(BytesIO(content)) as workbook:
            self.assertIn("xl/worksheets/sheet1.xml", workbook.namelist())
            sheet = workbook.read("xl/worksheets/sheet1.xml").decode("utf-8")
            self.assertIn("B9:Z9", sheet)

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_imports_generated_excel_and_ignores_empty_template_rows(self):
        content = build_excel(make_submission(make_detail(payment_date=date(2025, 1, 20))))

        result = parse_excel(content)

        self.assertEqual(result["tax_id"], "123456789")
        self.assertEqual(result["period"], "202501")
        self.assertEqual(len(result["details"]), 1)
        self.assertEqual(result["details"][0]["supplier_tax_id"], "101000000")
        self.assertEqual(result["details"][0]["identification_type"], "1")
        self.assertEqual(result["details"][0]["goods_service_type"], "02 - Trabajos, suministros y servicios")
        self.assertEqual(result["details"][0]["invoice_number"], "B0100000001")
        self.assertEqual(result["details"][0]["purchase_date"], "2025-01-15")
        self.assertEqual(result["details"][0]["payment_date"], "2025-01-20")
        self.assertEqual(result["details"][0]["services_amount"], "100.00")
        self.assertEqual(result["details"][0]["itbis_billed"], "18.00")
        self.assertEqual(result["details"][0]["payment_method"], "02 - Cheque / transferencia")
        self.assertNotIn("invoice_amount", result["details"][0])
        self.assertEqual(validate_submission(result), [])

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_imports_compact_dgii_606_table(self):
        from openpyxl import Workbook

        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "Herramienta Formato 606"
        worksheet.append([
            "RNC / Cédula", "Tipo de identificación", "Tipo bienes y servicios", "NCF",
            "NCF modificado", "Fecha comprobante (AAAAMM)", "Día",
            "Fecha de pago (AAAAMM)", "Día", "Monto facturado Servicios",
            "Monto facturado Bienes", "Monto facturado", "ITBIS facturado",
            "Forma de pago", "Estatus",
        ])
        worksheet.append([
            "101019921", "1", "01", "E310008778098", "", "202612", 3, "", "",
            0, 1942.57, 1942.57, 180.77, 3, "",
        ])
        buffer = BytesIO()
        workbook.save(buffer)

        result = parse_excel(buffer.getvalue())

        self.assertEqual(result["tax_id"], "")
        self.assertEqual(result["period"], "202612")
        self.assertEqual(len(result["details"]), 1)
        self.assertEqual(result["details"][0]["supplier_tax_id"], "101019921")
        self.assertEqual(result["details"][0]["goods_service_type"], "01 - Gastos de personal")
        self.assertEqual(result["details"][0]["invoice_number"], "E310008778098")
        self.assertEqual(result["details"][0]["purchase_date"], "2026-12-03")
        self.assertEqual(result["details"][0]["services_amount"], "0")
        self.assertEqual(result["details"][0]["goods_amount"], "1942.57")
        self.assertEqual(result["details"][0]["payment_method"], "03 - Tarjeta de crédito / débito")

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_restores_leading_zeroes_from_numeric_tax_ids(self):
        from openpyxl import load_workbook

        content = build_excel(make_submission())
        workbook = load_workbook(BytesIO(content))
        workbook.active["B4"] = 12345678
        workbook.active["B12"] = 10100000
        buffer = BytesIO()
        workbook.save(buffer)

        result = parse_excel(buffer.getvalue())

        self.assertEqual(result["tax_id"], "012345678")
        self.assertEqual(result["details"][0]["supplier_tax_id"], "010100000")

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_rejects_invalid_split_date(self):
        from openpyxl import load_workbook

        content = build_excel(make_submission())
        workbook = load_workbook(BytesIO(content))
        workbook.active["G12"] = "202502"
        workbook.active["H12"] = "31"
        buffer = BytesIO()
        workbook.save(buffer)

        with self.assertRaisesRegex(ValueError, "Fila 12: la fecha del comprobante no es una fecha válida"):
            parse_excel(buffer.getvalue())

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_rejects_excel_without_606_headers(self):
        from openpyxl import Workbook

        workbook = Workbook()
        buffer = BytesIO()
        workbook.save(buffer)

        with self.assertRaisesRegex(ValueError, "no parece una plantilla del formato 606"):
            parse_excel(buffer.getvalue())

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_rejects_excel_with_too_many_rows(self):
        from openpyxl import load_workbook

        content = build_excel(make_submission())
        workbook = load_workbook(BytesIO(content))
        workbook.active.cell(10_012, 2, "registro fuera del límite")
        buffer = BytesIO()
        workbook.save(buffer)

        with self.assertRaisesRegex(ValueError, "supera el máximo de 10000 registros"):
            parse_excel(buffer.getvalue())


if __name__ == "__main__":
    unittest.main()