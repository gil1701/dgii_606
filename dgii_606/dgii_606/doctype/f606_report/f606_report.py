import frappe
from frappe import _
from frappe.model.document import Document

from dgii_606.format606 import (
    build_excel,
    build_txt,
    normalized_detail,
    parse_dgii_query_response,
    parse_excel,
    submission_total,
    validate_submission as validate_format606,
)


class F606Report(Document):
    def validate(self):
        details = self.get("details") or []
        self.record_count = len(details)
        self.total_amount = submission_total(self.as_dict())
        for row in details:
            normalized = normalized_detail(row.as_dict())
            row.identification_type = normalized["identification_type"]
            row.income_withholding_type = normalized["income_withholding_type"]
            row.invoice_amount = normalized["invoice_amount"]
            row.itbis_advance = normalized["itbis_advance"]

    def get_validation_errors(self):
        return validate_format606(self.as_dict())

    def get_txt(self):
        return build_txt(self.as_dict())

    def get_excel(self):
        return build_excel(self.as_dict())


def _get_valid_report(name):
    report = frappe.get_doc("F606 Report", name)
    errors = report.get_validation_errors()
    if errors:
        frappe.throw("<br>".join(errors), title=_("Errores en el formato 606"))
    return report


@frappe.whitelist()
def validate_submission(name):
    report = frappe.get_doc("F606 Report", name)
    errors = report.get_validation_errors()
    return {"valid": not errors, "errors": errors}


@frappe.whitelist()
def download_txt(name):
    report = _get_valid_report(name)
    frappe.local.response.filename = f"DGII_F_606_{report.tax_id}_{report.period}.TXT"
    frappe.local.response.filecontent = report.get_txt()
    frappe.local.response.type = "download"
    frappe.local.response.content_type = "text/plain; charset=utf-8"


@frappe.whitelist()
def download_excel(name):
    report = _get_valid_report(name)
    frappe.local.response.filename = f"DGII_F_606_{report.tax_id}_{report.period}.xlsx"
    frappe.local.response.filecontent = report.get_excel()
    frappe.local.response.type = "download"
    frappe.local.response.content_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


@frappe.whitelist()
def import_excel(file_url):
    if not file_url:
        frappe.throw(_("Seleccione un archivo Excel para importar."))

    file_doc = frappe.get_doc("File", {"file_url": file_url})
    if not frappe.has_permission("File", "read", file_doc):
        frappe.throw(_("No tiene permiso para leer este archivo."), frappe.PermissionError)
    if not (file_doc.file_name or "").lower().endswith((".xlsx", ".xlsm")):
        frappe.throw(_("Solo se permiten libros Excel .xlsx o .xlsm."))

    try:
        return parse_excel(file_doc.get_content())
    except ValueError as exc:
        frappe.throw(str(exc), title=_("No se pudo importar el Excel 606"))


@frappe.whitelist()
def import_dgii_query_response(response_text, name=None):
    if name:
        if not frappe.has_permission("F606 Report", "write", name):
            frappe.throw(_("No tiene permiso para modificar este reporte."), frappe.PermissionError)
    elif not frappe.has_permission("F606 Report", "create"):
        frappe.throw(_("No tiene permiso para crear un reporte 606."), frappe.PermissionError)

    try:
        return parse_dgii_query_response(response_text)
    except ValueError as exc:
        frappe.throw(str(exc), title=_("No se pudo importar la respuesta DGII"))