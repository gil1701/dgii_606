import importlib.util
import json
import unittest
from io import BytesIO
from pathlib import Path

from dgii_606 import format607
from dgii_606.format607 import build_excel, calculate_607_report


def make_detail(**updates):
    detail = {
        "invoice_date": "2026-10-01",
        "customer_tax_id": "101712325",
        "ncf": "E310000000047",
        "subtotal": "38474.58",
        "itbis": "6925.42",
        "customer_name": "CATALONIA",
        "status": "PAGADO",
        "payment_date": "2026-11-13",
        "amount_paid": "32703.39",
    }
    detail.update(updates)
    return detail


class Format607Tests(unittest.TestCase):
    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_imports_excel_with_reference_headers_and_day_first_dates(self):
        from openpyxl import Workbook

        workbook = Workbook()
        worksheet = workbook.active
        worksheet.append([
            "FECHA COMPROBANTE", "RNC CLIENTE", "NCF EMITIDO", "SUBTOTAL", "ITBIS",
            "TOTAL", "NOMBRE EMPRESA", "ESTATUS", "FECHA DE PAGO", "MONTO PAGADO",
        ])
        worksheet.append([
            "1/10/2026", 101712325, "E310000000047", 38474.58, 6925.42, 45400,
            "CATALONIA", "PAGADO", "13/11/2026", 32703.39,
        ])
        worksheet.append([
            "1/11/2026", 131217559, "E310000000062", 15000, 2700, 17700,
            "INVERSIONES GINARK SAS", None, None, None,
        ])
        buffer = BytesIO()
        workbook.save(buffer)

        result = format607.parse_excel_607(buffer.getvalue())

        self.assertEqual(len(result["details"]), 2)
        self.assertEqual(result["details"][0]["invoice_date"], "2026-10-01")
        self.assertEqual(result["details"][0]["payment_date"], "2026-11-13")
        self.assertEqual(result["details"][0]["customer_tax_id"], "101712325")
        self.assertEqual(result["details"][0]["total"], "45400.00")
        self.assertEqual(result["details"][1]["invoice_date"], "2026-11-01")
        self.assertEqual(result["details"][1]["status"], "PENDIENTE")
        self.assertEqual(result["details"][1]["payment_date"], "")
        self.assertEqual(result["details"][1]["amount_paid"], "")

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_import_rejects_workbook_without_607_headers(self):
        from openpyxl import Workbook

        workbook = Workbook()
        workbook.active.append(["Fecha", "Importe"])
        buffer = BytesIO()
        workbook.save(buffer)

        with self.assertRaisesRegex(ValueError, "encabezados del 607"):
            format607.parse_excel_607(buffer.getvalue())
    def test_sales_and_withholdings_use_different_month_dates(self):
        report = calculate_607_report({
            "period": "202611",
            "isr_rate": "15",
            "details": [
                make_detail(),
                make_detail(
                    invoice_date="2026-11-02",
                    ncf="E310000000048",
                    subtotal="100.00",
                    itbis="18.00",
                    customer_name="CLIENTE NOVIEMBRE",
                    payment_date="2026-12-01",
                    amount_paid="118.00",
                ),
            ],
        })

        self.assertEqual(report["summary"]["invoice_count"], 1)
        self.assertEqual(report["summary"]["sales_subtotal"], "100.00")
        self.assertEqual(report["summary"]["sales_itbis"], "18.00")
        self.assertEqual(report["summary"]["sales_total"], "118.00")
        self.assertEqual(report["summary"]["income_withheld_total"], "5771.19")
        self.assertEqual(report["summary"]["itbis_withheld_total"], "6925.42")
        self.assertEqual(report["details"][0]["expected_payment"], "32703.39")
        self.assertEqual(report["details"][1]["itbis_withheld"], "0.00")

    def test_payment_and_pending_credit_classifications_use_period_dates(self):
        report = calculate_607_report({
            "period": "202611",
            "isr_rate": "15",
            "details": [
                make_detail(
                    invoice_date="2026-10-01",
                    amount_paid="32000.00",
                ),
                make_detail(
                    invoice_date="2026-11-02",
                    ncf="E310000000048",
                    subtotal="100.00",
                    itbis="18.00",
                    total="118.00",
                    payment_date=None,
                    amount_paid="",
                    status="PENDIENTE",
                ),
                make_detail(
                    invoice_date="2026-11-03",
                    ncf="E310000000049",
                    subtotal="200.00",
                    itbis="36.00",
                    total="236.00",
                    payment_date="2026-11-20",
                    amount_paid="200.00",
                    status="PENDIENTE",
                ),
                make_detail(
                    invoice_date="2026-11-04",
                    ncf="E310000000050",
                    subtotal="300.00",
                    itbis="54.00",
                    total="354.00",
                    payment_date=None,
                    amount_paid="",
                    status="PAGADO",
                ),
            ],
        })

        summary = report["summary"]
        self.assertEqual(summary["paid_invoice_count"], 2)
        self.assertEqual(summary["paid_amount_total"], "32200.00")
        self.assertEqual(summary["credit_pending_invoice_count"], 2)
        self.assertEqual(summary["credit_pending_total"], "472.00")

    def test_invoices_paid_after_period_are_classified_as_credit(self):
        report = calculate_607_report({
            "period": "202611",
            "isr_rate": "15",
            "details": [
                make_detail(
                    invoice_date="2026-11-01",
                    ncf="E310000000059",
                    subtotal="38474.58",
                    itbis="6925.42",
                    total="45400.00",
                    payment_date="2026-12-10",
                    amount_paid="32703.39",
                ),
                make_detail(
                    invoice_date="2026-11-01",
                    ncf="E310000000062",
                    subtotal="15000.00",
                    itbis="2700.00",
                    total="17700.00",
                    status="PENDIENTE",
                    payment_date=None,
                    amount_paid="",
                ),
                make_detail(
                    invoice_date="2026-11-01",
                    ncf="E310000000065",
                    subtotal="12000.00",
                    itbis="2160.00",
                    total="14160.00",
                    payment_date="2026-12-09",
                    amount_paid="10200.00",
                ),
                make_detail(
                    invoice_date="2026-11-23",
                    ncf="E310000000068",
                    subtotal="2817.50",
                    itbis="507.15",
                    total="3324.65",
                    payment_date="2026-12-02",
                    amount_paid="3324.00",
                ),
            ],
        })

        self.assertEqual(report["summary"]["credit_pending_invoice_count"], 4)
        self.assertEqual(report["summary"]["credit_pending_total"], "80584.65")
        self.assertEqual(report["summary"]["paid_invoice_count"], 0)
        self.assertEqual(report["summary"]["paid_amount_total"], "0.00")

    def test_payment_difference_identifies_invoice_paid_without_withholding(self):
        report = calculate_607_report({
            "period": "202611",
            "isr_rate": "15",
            "details": [make_detail(
                invoice_date="2026-10-01",
                subtotal="100.00",
                itbis="18.00",
                amount_paid="118.00",
            )],
        })

        self.assertEqual(len(report["payment_differences"]), 1)
        difference = report["payment_differences"][0]
        self.assertEqual(difference["expected_payment"], "85.00")
        self.assertEqual(difference["payment_difference"], "33.00")
        self.assertEqual(difference["diagnosis"], "No se reflejan retenciones")
        self.assertIn("Dejado fuera por diferencia entre el monto pagado y el monto de pago esperado", difference["review_note"])
        self.assertEqual(difference["income_withheld"], "0.00")
        self.assertEqual(difference["itbis_withheld"], "0.00")
        self.assertFalse(difference["withholding_included"])

    def test_payment_difference_matching_isr_is_excluded(self):
        report = calculate_607_report({
            "period": "202611",
            "isr_rate": "15",
            "details": [make_detail(
                subtotal="100.00",
                itbis="18.00",
                total="118.00",
                amount_paid="100.00",
            )],
        })

        detail = report["details"][0]
        self.assertEqual(detail["payment_difference"], "15.00")
        self.assertEqual(detail["income_withheld"], "0.00")
        self.assertEqual(detail["itbis_withheld"], "0.00")
        self.assertFalse(detail["withholding_included"])
        self.assertIn("Dejado fuera por diferencia entre el monto pagado y el monto de pago esperado", detail["review_note"])
        self.assertEqual(len(report["payment_differences"]), 1)

    def test_payment_difference_matching_itbis_is_excluded(self):
        report = calculate_607_report({
            "period": "202611",
            "isr_rate": "15",
            "details": [make_detail(
                subtotal="100.00",
                itbis="18.00",
                total="118.00",
                amount_paid="103.00",
            )],
        })

        detail = report["details"][0]
        self.assertEqual(detail["payment_difference"], "18.00")
        self.assertEqual(detail["income_withheld"], "0.00")
        self.assertEqual(detail["itbis_withheld"], "0.00")
        self.assertFalse(detail["withholding_included"])
        self.assertIn("Dejado fuera por diferencia entre el monto pagado y el monto de pago esperado", detail["review_note"])

    def test_unmatched_payment_difference_is_excluded_for_review(self):
        report = calculate_607_report({
            "period": "202611",
            "isr_rate": "15",
            "details": [make_detail(
                subtotal="100.00",
                itbis="18.00",
                total="118.00",
                amount_paid="96.00",
            )],
        })

        detail = report["details"][0]
        self.assertEqual(detail["payment_difference"], "11.00")
        self.assertEqual(detail["income_withheld"], "0.00")
        self.assertEqual(detail["itbis_withheld"], "0.00")
        self.assertFalse(detail["withholding_included"])
        self.assertEqual(detail["diagnosis"], "Pago distinto del valor esperado")
        self.assertIn("Dejado fuera por diferencia entre el monto pagado y el monto de pago esperado", detail["review_note"])
        self.assertIn(detail, report["payment_differences"])

    def test_screenshot_period_totals_exclude_discrepancies_and_out_of_period_payments(self):
        screenshot_payments = [
            make_detail(),
            make_detail(ncf="E310000000050", subtotal="15000", itbis="2700", total="17700", payment_date="2026-11-24", amount_paid="12750"),
            make_detail(ncf="E310000000051", subtotal="11000", itbis="1980", total="12980", payment_date="2026-11-03", amount_paid="9350"),
            make_detail(ncf="E310000000052", subtotal="12500", itbis="2250", total="14750", payment_date="2026-11-05", amount_paid="10625"),
            make_detail(ncf="E310000000053", subtotal="12000", itbis="2160", total="14160", payment_date="2026-11-06", amount_paid="10200"),
            make_detail(ncf="E310000000054", subtotal="6195", itbis="1115.10", total="7310.10", payment_date="2026-11-02", amount_paid="7310.10"),
            make_detail(invoice_date="2026-11-01", ncf="E310000000060", subtotal="24353", itbis="4383.54", total="28736.54", payment_date="2026-11-12", amount_paid="20700.05"),
            make_detail(invoice_date="2026-11-01", ncf="E310000000063", subtotal="11000", itbis="1980", total="12980", payment_date="2026-11-06", amount_paid="9350"),
            make_detail(invoice_date="2026-11-01", ncf="E310000000064", subtotal="12500", itbis="2250", total="14750", payment_date="2026-11-13", amount_paid="10625"),
            make_detail(invoice_date="2026-11-01", ncf="E310000000066", subtotal="6195", itbis="1115.10", total="7310.10", payment_date="2026-11-30", amount_paid="7310.10"),
            make_detail(invoice_date="2026-11-04", ncf="E310000000067", subtotal="2415", itbis="434.70", total="2849.70", payment_date="2026-11-11", amount_paid="2415"),
            make_detail(ncf="E310000000049", payment_date="2026-10-12", amount_paid="32703.39"),
            make_detail(invoice_date="2026-11-01", ncf="E310000000068", payment_date="2026-12-02", amount_paid="32703.39"),
            make_detail(invoice_date="2026-11-01", ncf="E310000000062", payment_date=None, amount_paid="", status="PENDIENTE"),
        ]

        report = calculate_607_report({
            "period": "202611",
            "isr_rate": "15",
            "details": screenshot_payments,
        })

        self.assertEqual(report["summary"]["income_withheld_total"], "20524.14")
        self.assertEqual(report["summary"]["itbis_withheld_total"], "24628.96")
        self.assertEqual(len(report["payment_differences"]), 3)
        self.assertTrue(all(item["review_note"] for item in report["payment_differences"]))
        self.assertTrue(all(not item["withholding_included"] for item in report["payment_differences"]))
        excluded_mismatch = next(item for item in report["details"] if item["ncf"] == "E310000000067")
        self.assertFalse(excluded_mismatch["withholding_included"])
        self.assertEqual(excluded_mismatch["income_withheld"], "0.00")
        self.assertEqual(excluded_mismatch["itbis_withheld"], "0.00")
        self.assertEqual(excluded_mismatch["expected_payment"], "2052.75")
        self.assertIn("Dejado fuera por diferencia entre el monto pagado y el monto de pago esperado", excluded_mismatch["review_note"])
        no_retention = next(item for item in report["details"] if item["ncf"] == "E310000000054")
        self.assertFalse(no_retention["withholding_included"])
        self.assertEqual(no_retention["income_withheld"], "0.00")
        self.assertEqual(no_retention["itbis_withheld"], "0.00")
        excluded = {item["ncf"]: item for item in report["details"] if not item["payment_in_period"]}
        self.assertTrue(all(not excluded[ncf]["withholding_included"] for ncf in ("E310000000049", "E310000000068", "E310000000062")))

    def test_isr_rate_is_configurable(self):
        report = calculate_607_report({
            "period": "202611",
            "isr_rate": "10",
            "details": [make_detail(subtotal="100.00", itbis="18.00", amount_paid="90.00")],
        })

        self.assertEqual(report["details"][0]["income_withheld"], "10.00")
        self.assertEqual(report["details"][0]["expected_payment"], "90.00")

    def test_rejects_invalid_period(self):
        with self.assertRaises(ValueError):
            calculate_607_report({"period": "202613", "details": []})

    @unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl no está instalado en este entorno")
    def test_excel_contains_monthly_summary_and_detail_sheets(self):
        from openpyxl import load_workbook

        content = build_excel({"period": "202611", "details": [make_detail()]})
        workbook = load_workbook(BytesIO(content), data_only=True)

        self.assertEqual(workbook.sheetnames, ["Resumen 607", "Detalle 607"])
        self.assertEqual(workbook["Resumen 607"]["B5"].value, 0)
        self.assertEqual(workbook["Resumen 607"]["B8"].value, 0)
        self.assertEqual(workbook["Resumen 607"]["B9"].value, 1)
        self.assertEqual(workbook["Resumen 607"]["B10"].value, 32703.39)
        self.assertEqual(workbook["Resumen 607"]["B11"].value, 0)
        self.assertEqual(workbook["Resumen 607"]["B12"].value, 0)
        self.assertEqual(workbook["Resumen 607"]["B16"].value, 12696.61)

        detail = workbook["Detalle 607"]
        self.assertEqual(
            [detail.cell(1, column).value for column in range(1, 14)],
            [
                "FECHA COMPROBANTE", "RNC CLIENTE", "NCF EMITIDO", "SUBTOTAL", "ITBIS",
                "TOTAL", "NOMBRE EMPRESA", "ESTATUS", "FECHA DE PAGO", "MONTO PAGADO",
                "ISR RET.", "ITBIS RET.", "NOTA DE REVISIÓN",
            ],
        )
        self.assertEqual(detail["A2"].number_format, "d/m/yyyy")
        self.assertEqual(detail["I2"].number_format, "d/m/yyyy")
        self.assertEqual(detail["K2"].value, 5771.19)
        self.assertEqual(detail["L2"].value, 6925.42)

    def test_detail_table_exposes_only_reference_columns(self):
        doctype_path = Path(__file__).parents[1] / "dgii_606/doctype/f607_detail/f607_detail.json"
        doctype = json.loads(doctype_path.read_text())
        visible_fields = [field["label"] for field in doctype["fields"] if field.get("in_list_view")]

        self.assertEqual(
            visible_fields,
            [
                "FECHA COMPROBANTE", "RNC CLIENTE", "NCF EMITIDO", "SUBTOTAL", "ITBIS",
                "TOTAL", "NOMBRE EMPRESA", "ESTATUS", "FECHA DE PAGO", "MONTO PAGADO",
                "ISR RET.", "ITBIS RET.", "NOTA DE REVISIÓN",
            ],
        )


if __name__ == "__main__":
    unittest.main()