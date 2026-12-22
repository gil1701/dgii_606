"""Cálculos y exportación del reporte de ventas 607."""

from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from io import BytesIO
from typing import Any, Mapping
from zipfile import BadZipFile


MONEY_QUANTUM = Decimal("0.01")
PERIOD_PATTERN = re.compile(r"\d{6}")
MAX_EXCEL_SIZE = 10 * 1024 * 1024
MAX_RECORDS = 10_000

EXCEL_607_HEADERS = {
    "FECHACOMPROBANTE": "invoice_date",
    "FECHACOMP": "invoice_date",
    "FECHA": "invoice_date",
    "RNCCLIENTE": "customer_tax_id",
    "RNC": "customer_tax_id",
    "NCFEMITIDO": "ncf",
    "NCF": "ncf",
    "SUBTOTAL": "subtotal",
    "ITBIS": "itbis",
    "TOTAL": "total",
    "NOMBREEMPRESA": "customer_name",
    "NOMBRECLIENTE": "customer_name",
    "ESTATUS": "status",
    "ESTADO": "status",
    "FECHADEPAGO": "payment_date",
    "FECHAPAGO": "payment_date",
    "MONTOPAGADO": "amount_paid",
}
REQUIRED_EXCEL_607_FIELDS = {
    "invoice_date", "customer_tax_id", "ncf", "subtotal", "itbis", "total",
    "customer_name", "status", "payment_date", "amount_paid",
}


def _value(source: Any, key: str, default: Any = "") -> Any:
    if isinstance(source, Mapping):
        return source.get(key, default)
    return getattr(source, key, default)


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _decimal(value: Any, label: str) -> Decimal:
    if value in (None, ""):
        return Decimal("0")
    try:
        number = Decimal(str(value).replace(",", ""))
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f"El valor de {label} no es numérico.") from exc
    if not number.is_finite():
        raise ValueError(f"El valor de {label} no es válido.")
    if number < 0:
        raise ValueError(f"El valor de {label} no puede ser negativo.")
    return number


def _money(value: Decimal) -> Decimal:
    return value.quantize(MONEY_QUANTUM, rounding=ROUND_HALF_UP)


def _excel607_header(value: Any) -> str:
    normalized = unicodedata.normalize("NFKD", _text(value))
    without_accents = "".join(char for char in normalized if not unicodedata.combining(char))
    return re.sub(r"[^A-Z0-9]", "", without_accents.upper())


def _excel607_text(cell: Any) -> str:
    value = getattr(cell, "value", cell)
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not value.is_integer():
            text = format(value, ".15g")
        else:
            text = str(int(value))
        number_format = getattr(cell, "number_format", "") or ""
        if text.isdigit() and re.fullmatch(r"0+", number_format):
            return text.zfill(len(number_format))
        return text
    return _text(value)


def _excel607_identifier(cell: Any) -> str:
    value = getattr(cell, "value", cell)
    text = _excel607_text(cell)
    if isinstance(value, (int, float)) and not isinstance(value, bool) and text.isdigit():
        if len(text) <= 9:
            return text.zfill(9)
        if len(text) == 10:
            return text.zfill(11)
    return text


def _excel607_date(cell: Any, row_number: int, label: str, *, required: bool = False) -> str:
    value = getattr(cell, "value", cell)
    if value in (None, ""):
        if required:
            raise ValueError(f"Fila {row_number}: {label} es obligatoria.")
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            from openpyxl.utils.datetime import from_excel

            converted = from_excel(value)
            return converted.date().isoformat() if isinstance(converted, datetime) else converted.isoformat()
        except (ImportError, OverflowError, TypeError, ValueError):
            pass

    text = _text(value)
    for date_format in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, date_format).date().isoformat()
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(text).date().isoformat()
    except ValueError as exc:
        raise ValueError(f"Fila {row_number}: {label} no tiene una fecha válida (use d/m/aaaa).") from exc


def _excel607_amount(cell: Any, row_number: int, label: str, *, required: bool = False) -> str:
    value = getattr(cell, "value", cell)
    if value in (None, ""):
        if required:
            raise ValueError(f"Fila {row_number}: {label} es obligatorio.")
        return ""
    amount = _decimal(value, f"{label} en la fila {row_number}")
    return f"{_money(amount):.2f}"


def parse_excel_607(content: bytes) -> dict[str, Any]:
    """Importa filas del libro de facturas 607 con las cabeceras de referencia."""
    if not content or len(content) > MAX_EXCEL_SIZE:
        raise ValueError("El archivo Excel está vacío o supera el límite de 10 MB.")

    try:
        from openpyxl import load_workbook
        from openpyxl.utils.exceptions import InvalidFileException
    except ImportError as exc:
        raise RuntimeError("La importación de Excel requiere la dependencia openpyxl.") from exc

    try:
        workbook = load_workbook(BytesIO(content), data_only=True, read_only=True)
    except (BadZipFile, InvalidFileException, OSError, ValueError, KeyError) as exc:
        raise ValueError("No se pudo leer el archivo. Seleccione un libro Excel .xlsx o .xlsm válido.") from exc

    try:
        worksheet = workbook.active
        header_row = None
        columns: dict[str, int] = {}
        for row_number, row in enumerate(worksheet.iter_rows(min_row=1, max_row=min(30, worksheet.max_row)), 1):
            candidate = {
                EXCEL_607_HEADERS[_excel607_header(cell.value)]: cell.column - 1
                for cell in row
                if _excel607_header(cell.value) in EXCEL_607_HEADERS
            }
            if REQUIRED_EXCEL_607_FIELDS.issubset(candidate):
                header_row = row_number
                columns = candidate
                break

        if header_row is None:
            raise ValueError(
                "El archivo no contiene los encabezados del 607 requeridos: fecha comprobante, RNC cliente, "
                "NCF emitido, subtotal, ITBIS, total, nombre empresa, estatus, fecha de pago y monto pagado."
            )
        if worksheet.max_row - header_row > MAX_RECORDS:
            raise ValueError(f"El archivo supera el máximo de {MAX_RECORDS} registros.")

        details: list[dict[str, Any]] = []
        for row_number, row in enumerate(worksheet.iter_rows(min_row=header_row + 1), header_row + 1):
            if not any(getattr(row[index], "value", None) not in (None, "") for index in columns.values()):
                continue

            invoice_date = _excel607_date(row[columns["invoice_date"]], row_number, "fecha comprobante", required=True)
            customer_tax_id = _excel607_identifier(row[columns["customer_tax_id"]])
            ncf = _excel607_text(row[columns["ncf"]])
            if not customer_tax_id:
                raise ValueError(f"Fila {row_number}: falta el RNC del cliente.")
            if not ncf:
                raise ValueError(f"Fila {row_number}: falta el NCF emitido.")

            status = _excel607_text(row[columns["status"]]).upper() or "PENDIENTE"
            if status not in {"PENDIENTE", "PAGADO", "PARCIAL"}:
                raise ValueError(f"Fila {row_number}: estatus no válido: {status}.")

            subtotal = _excel607_amount(row[columns["subtotal"]], row_number, "subtotal", required=True)
            itbis = _excel607_amount(row[columns["itbis"]], row_number, "ITBIS", required=True)
            total = _excel607_amount(row[columns["total"]], row_number, "total")
            if not total:
                total = f"{_money(Decimal(subtotal) + Decimal(itbis)):.2f}"

            details.append({
                "invoice_date": invoice_date,
                "customer_tax_id": customer_tax_id,
                "ncf": ncf,
                "subtotal": subtotal,
                "itbis": itbis,
                "total": total,
                "customer_name": _excel607_text(row[columns["customer_name"]]),
                "status": status,
                "payment_date": _excel607_date(row[columns["payment_date"]], row_number, "fecha de pago"),
                "amount_paid": _excel607_amount(row[columns["amount_paid"]], row_number, "monto pagado"),
            })
            if len(details) > MAX_RECORDS:
                raise ValueError(f"El archivo supera el máximo de {MAX_RECORDS} registros.")

        if not details:
            raise ValueError("El archivo contiene los encabezados del 607, pero no tiene filas para importar.")

        periods = {item["invoice_date"][:7].replace("-", "") for item in details}
        result = {"details": details}
        if len(periods) == 1:
            result["period"] = periods.pop()
        return result
    finally:
        workbook.close()


def _date(value: Any, label: str) -> date | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = _text(value)
    for date_format in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, date_format).date()
        except ValueError:
            continue
    raise ValueError(f"La fecha de {label} no es válida: {text}.")


def _row_dict(row: Any) -> dict[str, Any]:
    if isinstance(row, Mapping):
        return dict(row)
    if hasattr(row, "as_dict"):
        return row.as_dict()
    return vars(row)


def calculate_607_report(submission: Any) -> dict[str, Any]:
    """Calcula ventas por fecha de factura y retenciones por fecha de pago."""
    period = _text(_value(submission, "period"))
    if not PERIOD_PATTERN.fullmatch(period):
        raise ValueError("El período debe tener el formato AAAAMM.")
    try:
        datetime.strptime(period, "%Y%m")
    except ValueError as exc:
        raise ValueError("El período indicado no es válido.") from exc

    isr_rate = _decimal(_value(submission, "isr_rate", "15"), "tasa ISR")
    if isr_rate > 100:
        raise ValueError("La tasa de ISR no puede ser mayor que 100%.")

    sales_subtotal = Decimal("0")
    sales_itbis = Decimal("0")
    sales_total = Decimal("0")
    income_withheld_total = Decimal("0")
    itbis_withheld_total = Decimal("0")
    invoice_count = 0
    paid_invoice_count = 0
    paid_amount_total = Decimal("0")
    credit_pending_invoice_count = 0
    credit_pending_total = Decimal("0")
    calculated_details: list[dict[str, Any]] = []
    payment_differences: list[dict[str, Any]] = []

    for row_number, original in enumerate(_value(submission, "details", []) or [], 1):
        row = _row_dict(original)
        invoice_date = _date(_value(original, "invoice_date"), f"factura en la fila {row_number}")
        if not invoice_date:
            raise ValueError(f"La fecha de factura es obligatoria en la fila {row_number}.")
        payment_date = _date(_value(original, "payment_date"), f"pago en la fila {row_number}")
        subtotal = _decimal(_value(original, "subtotal"), f"subtotal en la fila {row_number}")
        itbis = _decimal(_value(original, "itbis"), f"ITBIS en la fila {row_number}")
        total_value = _value(original, "total")
        total = _money(_decimal(total_value, f"total en la fila {row_number}")) if total_value not in (None, "") else _money(subtotal + itbis)
        paid_value = _value(original, "amount_paid")
        amount_paid = _decimal(paid_value, f"monto pagado en la fila {row_number}")

        invoiced_in_period = invoice_date.strftime("%Y%m") == period
        payment_in_period = bool(payment_date and payment_date.strftime("%Y%m") == period)
        if invoiced_in_period:
            invoice_count += 1
            sales_subtotal += subtotal
            sales_itbis += itbis
            sales_total += total
            if not payment_in_period:
                credit_pending_invoice_count += 1
                credit_pending_total += total

        if payment_in_period and paid_value not in (None, ""):
            paid_invoice_count += 1
            paid_amount_total += amount_paid

        estimated_income_withheld = _money(subtotal * isr_rate / Decimal("100")) if payment_in_period else Decimal("0.00")
        estimated_itbis_withheld = _money(itbis) if payment_in_period else Decimal("0.00")
        expected_payment = _money(total - estimated_income_withheld - estimated_itbis_withheld)
        payment_difference = None
        diagnosis = ""
        review_note = ""
        withholding_included = False
        income_withheld = Decimal("0.00")
        itbis_withheld = Decimal("0.00")
        if payment_in_period:
            if paid_value not in (None, ""):
                payment_difference = _money(amount_paid - expected_payment)
                paid_without_withholding = abs(amount_paid - total) < MONEY_QUANTUM
                if paid_without_withholding:
                    diagnosis = "No se reflejan retenciones"
                elif amount_paid > total:
                    diagnosis = "Monto pagado superior al total facturado"
                elif abs(payment_difference) < MONEY_QUANTUM:
                    withholding_included = True
                    income_withheld = estimated_income_withheld
                    itbis_withheld = estimated_itbis_withheld
                else:
                    diagnosis = "Pago distinto del valor esperado"

                if diagnosis:
                    review_note = (
                        "Dejado fuera por diferencia entre el monto pagado y el monto de pago esperado. "
                        f"Pagado {_money(amount_paid):.2f}; esperado {expected_payment:.2f}; "
                        f"diferencia {payment_difference:.2f}."
                    )
            else:
                diagnosis = "Monto pagado no informado"
                review_note = "Excluir de las retenciones del período e investigar: falta el monto pagado."
        elif not payment_date:
            review_note = "Sin fecha de pago; excluido de las retenciones del período."
        else:
            review_note = "Fecha de pago fuera del período; excluido de estas retenciones."

        income_withheld_total += income_withheld
        itbis_withheld_total += itbis_withheld

        row.update({
            "invoice_date": invoice_date.isoformat(),
            "payment_date": payment_date.isoformat() if payment_date else "",
            "subtotal": f"{_money(subtotal):.2f}",
            "itbis": f"{_money(itbis):.2f}",
            "total": f"{total:.2f}",
            "amount_paid": f"{_money(amount_paid):.2f}" if paid_value not in (None, "") else "",
            "income_withheld": f"{income_withheld:.2f}",
            "itbis_withheld": f"{itbis_withheld:.2f}",
            "expected_payment": f"{expected_payment:.2f}",
            "payment_difference": f"{payment_difference:.2f}" if payment_difference is not None else "",
            "invoiced_in_period": invoiced_in_period,
            "payment_in_period": payment_in_period,
            "withholding_included": withholding_included,
            "diagnosis": diagnosis,
            "review_note": review_note,
        })
        calculated_details.append(row)
        if payment_in_period and diagnosis:
            payment_differences.append(row)

    summary = {
        "invoice_count": invoice_count,
        "sales_subtotal": f"{_money(sales_subtotal):.2f}",
        "sales_itbis": f"{_money(sales_itbis):.2f}",
        "sales_total": f"{_money(sales_total):.2f}",
        "paid_invoice_count": paid_invoice_count,
        "paid_amount_total": f"{_money(paid_amount_total):.2f}",
        "credit_pending_invoice_count": credit_pending_invoice_count,
        "credit_pending_total": f"{_money(credit_pending_total):.2f}",
        "income_withheld_total": f"{_money(income_withheld_total):.2f}",
        "itbis_withheld_total": f"{_money(itbis_withheld_total):.2f}",
        "retentions_total": f"{_money(income_withheld_total + itbis_withheld_total):.2f}",
    }
    return {
        "period": period,
        "isr_rate": f"{isr_rate:.2f}",
        "summary": summary,
        "details": calculated_details,
        "payment_differences": payment_differences,
    }


def build_excel(submission: Any) -> bytes:
    """Genera un libro con resumen del 607 y el detalle de facturas/pagos."""
    report = calculate_607_report(submission)
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise RuntimeError("La generación de Excel requiere la dependencia openpyxl.") from exc

    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "Resumen 607"
    summary_sheet.sheet_view.showGridLines = False
    detail_sheet = workbook.create_sheet("Detalle 607")
    detail_sheet.sheet_view.showGridLines = False
    navy = "174A7E"
    orange = "F4B183"
    light_blue = "B4C7E7"
    green = "A9D18E"
    yellow = "FFFF00"
    white = "FFFFFF"
    border_side = Side(style="thin", color="333333")
    border = Border(left=border_side, right=border_side, top=border_side, bottom=border_side)

    summary_sheet.merge_cells("A1:B1")
    summary_sheet["A1"] = "Reporte de ventas y retenciones — DGII 607"
    summary_sheet["A1"].font = Font(name="Arial", size=14, bold=True, color=white)
    summary_sheet["A1"].fill = PatternFill("solid", fgColor=navy)
    summary_sheet["A1"].alignment = Alignment(horizontal="center")
    summary_values = [
        ("Período (AAAAMM)", report["period"]),
        ("RNC o Cédula del contribuyente", _text(_value(submission, "tax_id"))),
        ("Comprobantes emitidos en el período", report["summary"]["invoice_count"]),
        ("Subtotal de ventas del período", float(report["summary"]["sales_subtotal"])),
        ("ITBIS facturado del período", float(report["summary"]["sales_itbis"])),
        ("Total de ventas del período", float(report["summary"]["sales_total"])),
        ("Comprobantes con pago en el período", report["summary"]["paid_invoice_count"]),
        ("Monto total pagado en el período", float(report["summary"]["paid_amount_total"])),
        ("Facturas a crédito sin pago en el período", report["summary"]["credit_pending_invoice_count"]),
        ("Total de facturas a crédito sin pago en el período (incluye ITBIS)", float(report["summary"]["credit_pending_total"])),
        ("Tasa ISR estimada (%)", float(report["isr_rate"])),
        ("Retención ISR por fecha de pago", float(report["summary"]["income_withheld_total"])),
        ("Retención ITBIS por fecha de pago (100%)", float(report["summary"]["itbis_withheld_total"])),
        ("Total de retenciones por fecha de pago", float(report["summary"]["retentions_total"])),
    ]
    for row_number, (label, value) in enumerate(summary_values, 3):
        label_cell = summary_sheet.cell(row_number, 1, label)
        value_cell = summary_sheet.cell(row_number, 2, value)
        label_cell.font = Font(bold=True, color=white)
        label_cell.fill = PatternFill("solid", fgColor=navy)
        label_cell.border = value_cell.border = border
        if isinstance(value, float):
            value_cell.number_format = '#,##0.00'
    summary_sheet.column_dimensions["A"].width = 45
    summary_sheet.column_dimensions["B"].width = 24
    summary_sheet.freeze_panes = "A3"

    headers = [
        "FECHA COMPROBANTE", "RNC CLIENTE", "NCF EMITIDO", "SUBTOTAL", "ITBIS",
        "TOTAL", "NOMBRE EMPRESA", "ESTATUS", "FECHA DE PAGO", "MONTO PAGADO",
        "ISR RET.", "ITBIS RET.", "NOTA DE REVISIÓN",
    ]
    for column, label in enumerate(headers, 1):
        cell = detail_sheet.cell(1, column, label)
        cell.font = Font(bold=True, color="000000")
        cell.fill = PatternFill("solid", fgColor=orange)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    widths = [18, 16, 20, 16, 14, 16, 34, 14, 16, 18, 16, 16, 64]
    for column, width in enumerate(widths, 1):
        detail_sheet.column_dimensions[get_column_letter(column)].width = width
    detail_sheet.row_dimensions[1].height = 32
    detail_sheet.freeze_panes = "A2"
    detail_sheet.auto_filter.ref = f"A1:M{max(len(report['details']) + 1, 2)}"

    for row_number, item in enumerate(report["details"], 2):
        values = [
            date.fromisoformat(item["invoice_date"]) if item.get("invoice_date") else None,
            item.get("customer_tax_id", ""), item.get("ncf", ""),
            float(item["subtotal"]), float(item["itbis"]), float(item["total"]),
            item.get("customer_name", ""), item.get("status", ""),
            date.fromisoformat(item["payment_date"]) if item.get("payment_date") else None,
            float(item["amount_paid"]) if item["amount_paid"] else None,
            float(item["income_withheld"]), float(item["itbis_withheld"]), item.get("review_note", ""),
        ]
        for column, value in enumerate(values, 1):
            cell = detail_sheet.cell(row_number, column, value)
            cell.border = border
            cell.alignment = Alignment(vertical="center")
            if column in (1, 2, 3, 7, 8, 9):
                cell.fill = PatternFill("solid", fgColor=light_blue if column in (1, 2, 3, 7) else green)
            else:
                cell.fill = PatternFill("solid", fgColor=orange if column in (10, 13) else white)
            if column == 13 and item.get("review_note"):
                cell.fill = PatternFill("solid", fgColor=yellow)
            if column in (1, 9):
                cell.number_format = "d/m/yyyy"
            if column in (4, 5, 6, 10, 11, 12):
                cell.number_format = '#,##0.00'

    buffer = BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()