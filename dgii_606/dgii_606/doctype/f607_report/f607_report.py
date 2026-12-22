import frappe
from frappe import _
from frappe.model.document import Document

from dgii_606.format607 import build_excel, calculate_607_report, parse_excel_607


class F607Report(Document):
    def validate(self):
        try:
            report = calculate_607_report(self.as_dict())
        except ValueError as exc:
            frappe.throw(_(str(exc)), title=_("No se pudo calcular el reporte 607"))

        for fieldname, value in report["summary"].items():
            self.set(fieldname, value)
        for row, calculated in zip(self.details or [], report["details"]):
            for fieldname in (
                "total",
                "income_withheld",
                "itbis_withheld",
                "expected_payment",
                "payment_difference",
                "review_note",
            ):
                row.set(fieldname, calculated[fieldname])

    def get_excel(self):
        return build_excel(self.as_dict())


@frappe.whitelist()
def download_excel(name):
    report = frappe.get_doc("F607 Report", name)
    if not frappe.has_permission("F607 Report", "read", report):
        frappe.throw(_("No tiene permiso para leer este reporte."), frappe.PermissionError)

    try:
        content = report.get_excel()
    except ValueError as exc:
        frappe.throw(_(str(exc)), title=_("No se pudo exportar el reporte 607"))

    frappe.local.response.filename = f"DGII_F_607_{report.tax_id}_{report.period}.xlsx"
    frappe.local.response.filecontent = content
    frappe.local.response.type = "download"
    frappe.local.response.content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@frappe.whitelist()
def import_excel(file_url, name=None):
    if not file_url:
        frappe.throw(_("Seleccione un archivo Excel para importar."))

    if name:
        report = frappe.get_doc("F607 Report", name)
        if not frappe.has_permission("F607 Report", "write", report):
            frappe.throw(_("No tiene permiso para modificar este reporte."), frappe.PermissionError)
    elif not frappe.has_permission("F607 Report", "create"):
        frappe.throw(_("No tiene permiso para crear un reporte 607."), frappe.PermissionError)

    file_doc = frappe.get_doc("File", {"file_url": file_url})
    if not frappe.has_permission("File", "read", file_doc):
        frappe.throw(_("No tiene permiso para leer este archivo."), frappe.PermissionError)
    if not (file_doc.file_name or "").lower().endswith((".xlsx", ".xlsm")):
        frappe.throw(_("Solo se permiten libros Excel .xlsx o .xlsm."))

    try:
        return parse_excel_607(file_doc.get_content())
    except ValueError as exc:
        frappe.throw(str(exc), title=_("No se pudo importar el Excel 607"))