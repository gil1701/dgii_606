"""Validación y exportación del formato 606, independiente de Frappe."""

from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from html.parser import HTMLParser
from typing import Any, Mapping


MAX_RECORDS = 10_000
MAX_EXCEL_SIZE = 10 * 1024 * 1024
MIN_PERIOD = 201805
AMOUNT_FIELDS = (
    "services_amount",
    "goods_amount",
    "itbis_billed",
    "itbis_withheld",
    "itbis_proportionality",
    "itbis_cost",
    "itbis_perceived",
    "income_withheld",
    "isr_perceived",
    "selective_consumption_tax",
    "other_taxes",
    "legal_tip",
)
NCF_PATTERN = re.compile(
    r"(?:[AQP]\d{8}(?:0[1-4]|1[0-5])\d{8}|"
    r"B(?:0[1-4]|1[0-5]|17)\d{8}|E(?:31|3[34]|4[3-5]|47)\d{10})",
    re.IGNORECASE,
)
PERIOD_PATTERN = re.compile(r"(?:200[7-9]|20[1-9]\d)(?:0[1-9]|1[0-2])")
DATE_PATTERN = re.compile(r"(?:19[5-9]\d|20\d\d)\d{4}")
RNC_PATTERN = re.compile(r"[0-9]{9}")
CEDULA_PATTERN = re.compile(r"[0-9]{11}")
PASSPORT_PATTERN = re.compile(r"[A-Za-z0-9-]{1,20}")
MONEY_QUANTUM = Decimal("0.01")
GOODS_SERVICE_TYPE_OPTIONS = {
    "01": "01 - Gastos de personal",
    "02": "02 - Trabajos, suministros y servicios",
    "03": "03 - Arrendamientos",
    "04": "04 - Activos fijos",
    "05": "05 - Gastos de representación",
    "06": "06 - Otras deducciones admitidas",
    "07": "07 - Gastos financieros",
    "08": "08 - Gastos extraordinarios",
    "09": "09 - Compras para costo de venta",
    "10": "10 - Adquisiciones de activos",
    "11": "11 - Gastos de seguros",
}
PAYMENT_METHOD_OPTIONS = {
    "01": "01 - Efectivo",
    "02": "02 - Cheque / transferencia",
    "03": "03 - Tarjeta de crédito / débito",
    "04": "04 - Compra a crédito",
    "05": "05 - Permuta",
    "06": "06 - Nota de crédito",
    "07": "07 - Mixto",
    "08": "08 - Otras formas de pago",
}

DETAIL_FIELDS = (
    ("supplier_tax_id", "RNC/Cédula"),
    ("identification_type", "Tipo de identificación"),
    ("goods_service_type", "Tipo de bienes y servicios"),
    ("invoice_number", "NCF"),
    ("modified_invoice_number", "NCF modificado"),
    ("purchase_date", "Fecha del comprobante"),
    ("payment_date", "Fecha de pago"),
    ("services_amount", "Monto facturado en servicios"),
    ("goods_amount", "Monto facturado en bienes"),
    ("invoice_amount", "Monto facturado"),
    ("itbis_billed", "ITBIS facturado"),
    ("itbis_withheld", "ITBIS retenido"),
    ("itbis_proportionality", "ITBIS sujeto a proporcionalidad"),
    ("itbis_cost", "ITBIS llevado al costo"),
    ("itbis_advance", "ITBIS por adelantar"),
    ("itbis_perceived", "ITBIS percibido en compras"),
    ("income_withholding_type", "Tipo de retención en ISR"),
    ("income_withheld", "Monto de retención en renta"),
    ("isr_perceived", "ISR percibido en compras"),
    ("selective_consumption_tax", "Impuesto selectivo al consumo"),
    ("other_taxes", "Otros impuestos"),
    ("legal_tip", "Monto propina legal"),
    ("payment_method", "Forma de pago"),
)


def _value(source: Any, key: str, default: Any = "") -> Any:
    if isinstance(source, Mapping):
        return source.get(key, default)
    return getattr(source, key, default)


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def infer_identification_type(value: Any) -> str:
    """Deduce RNC, cédula o pasaporte según el patrón del identificador."""
    identifier = _text(value)
    if RNC_PATTERN.fullmatch(identifier):
        return "1"
    if CEDULA_PATTERN.fullmatch(identifier):
        return "2"
    return "3"


def _decimal(value: Any) -> Decimal | None:
    if value is None or _text(value) == "":
        return None
    try:
        result = Decimal(str(value).strip())
    except (InvalidOperation, ValueError):
        return None
    return result if result.is_finite() else None


def _money(value: Decimal | None) -> str:
    if value is None:
        return ""
    return format(value.quantize(MONEY_QUANTUM, rounding=ROUND_HALF_UP), ".2f")


def _as_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raw = _text(value)
    for pattern in ("%Y-%m-%d", "%Y%m%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(raw, pattern).date()
        except ValueError:
            continue
    return None


def _ncf_type(ncf: str) -> str:
    if len(ncf) == 11:
        return ncf[1:3]
    if len(ncf) == 19:
        return ncf[9:11]
    return ""


def _code(value: Any) -> str:
    raw = _text(value)
    match = re.match(r"^(\d{2})", raw)
    return match.group(1) if match else ""


def validate_submission(submission: Any) -> list[str]:
    """Devuelve errores de cabecera y detalle siguiendo las reglas de las macros."""
    errors: list[str] = []
    tax_id = _text(_value(submission, "tax_id"))
    period = _text(_value(submission, "period"))
    details = list(_value(submission, "details", []) or [])

    if not tax_id.isascii() or not tax_id.isdigit() or len(tax_id) not in (9, 11):
        errors.append("RNC/Cédula del contribuyente: debe contener 9 u 11 dígitos.")
    if not PERIOD_PATTERN.fullmatch(period) or int(period or 0) < MIN_PERIOD:
        errors.append("Período: use AAAAMM desde 201805.")
    if not 1 <= len(details) <= MAX_RECORDS:
        errors.append(f"Cantidad de registros: debe estar entre 1 y {MAX_RECORDS}.")

    seen: dict[tuple[str, str], int] = {}
    for index, row in enumerate(details, 1):
        prefix = f"Fila {index}"
        supplier_id = _text(_value(row, "supplier_tax_id"))
        identification_type = _text(_value(row, "identification_type")) or infer_identification_type(supplier_id)
        valid_numeric_id = bool(RNC_PATTERN.fullmatch(supplier_id) or CEDULA_PATTERN.fullmatch(supplier_id))
        valid_passport = identification_type == "3" and bool(PASSPORT_PATTERN.fullmatch(supplier_id))
        if not valid_numeric_id and not valid_passport:
            errors.append(f"{prefix} - RNC/Cédula o pasaporte: use 9 u 11 dígitos, o un pasaporte alfanumérico de hasta 20 caracteres.")

        ncf = _text(_value(row, "invoice_number"))
        if not NCF_PATTERN.fullmatch(ncf):
            errors.append(f"{prefix} - NCF: estructura no válida.")
        key = (supplier_id, ncf)
        if supplier_id and ncf and key in seen:
            errors.append(f"{prefix} - NCF repetido para el mismo proveedor (fila {seen[key]}).")
        elif supplier_id and ncf:
            seen[key] = index

        modified_ncf = _text(_value(row, "modified_invoice_number"))
        if modified_ncf and not NCF_PATTERN.fullmatch(modified_ncf):
            errors.append(f"{prefix} - NCF modificado: estructura no válida.")

        if not _code(_value(row, "goods_service_type")):
            errors.append(f"{prefix} - Tipo de bienes y servicios: se requiere un código numérico de dos dígitos.")
        if not _code(_value(row, "payment_method")):
            errors.append(f"{prefix} - Forma de pago: se requiere un código numérico de dos dígitos.")
        withholding_type = _text(_value(row, "income_withholding_type"))
        if withholding_type and not _code(withholding_type):
            errors.append(f"{prefix} - Tipo de retención: el código debe comenzar con dos dígitos.")

        purchase_date = _as_date(_value(row, "purchase_date"))
        if purchase_date is None or not DATE_PATTERN.fullmatch(purchase_date.strftime("%Y%m%d")):
            errors.append(f"{prefix} - Fecha del comprobante: use una fecha válida en formato AAAAMMDD.")
        payment_value = _text(_value(row, "payment_date"))
        if payment_value and _as_date(payment_value) is None:
            errors.append(f"{prefix} - Fecha de pago: use una fecha válida.")

        amounts: dict[str, Decimal | None] = {}
        for field in AMOUNT_FIELDS:
            value = _value(row, field)
            amount = _decimal(value)
            amounts[field] = amount
            if _text(value) and amount is None:
                errors.append(f"{prefix} - {dict(DETAIL_FIELDS).get(field, field)}: debe ser numérico.")
            elif amount is not None and amount < 0:
                errors.append(f"{prefix} - {dict(DETAIL_FIELDS).get(field, field)}: no puede ser negativo.")

        services = amounts["services_amount"] or Decimal("0")
        goods = amounts["goods_amount"] or Decimal("0")
        if services + goods <= 0:
            errors.append(f"{prefix} - Monto facturado: servicios más bienes debe ser mayor que cero.")

        if identification_type not in ("1", "2", "3"):
            errors.append(f"{prefix} - Tipo de identificación: use 1 (RNC), 2 (Cédula) o 3 (Pasaporte).")

        if _ncf_type(ncf) == "13" and supplier_id != tax_id:
            errors.append(f"{prefix} - Gastos menores (NCF 13) debe usar el RNC/Cédula del contribuyente.")

    return errors


def normalized_detail(row: Any) -> dict[str, Any]:
    """Normaliza campos calculados de una fila, manteniendo fechas para Excel."""
    result = {key: _value(row, key) for key, _label in DETAIL_FIELDS}
    supplier_id = _text(result["supplier_tax_id"])
    result["supplier_tax_id"] = supplier_id
    identification_type = _text(result["identification_type"])
    result["identification_type"] = identification_type if identification_type in ("1", "2", "3") else infer_identification_type(supplier_id)
    result["goods_service_type"] = _code(result["goods_service_type"])
    result["payment_method"] = _code(result["payment_method"])
    result["income_withholding_type"] = _code(result["income_withholding_type"])
    result["invoice_number"] = _text(result["invoice_number"])
    result["modified_invoice_number"] = _text(result["modified_invoice_number"])
    result["purchase_date"] = _as_date(result["purchase_date"])
    result["payment_date"] = _as_date(result["payment_date"])

    amounts = {field: _decimal(_value(row, field)) for field in AMOUNT_FIELDS}
    services = amounts["services_amount"] or Decimal("0")
    goods = amounts["goods_amount"] or Decimal("0")
    billed = amounts["itbis_billed"] or Decimal("0")
    cost = amounts["itbis_cost"] or Decimal("0")
    result["invoice_amount"] = services + goods
    result["itbis_advance"] = billed - cost
    result.update(amounts)
    return result


def _excel_cell_text(cell: Any) -> str:
    value = getattr(cell, "value", cell)
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        result = str(value)
    elif isinstance(value, float):
        result = str(int(value)) if value.is_integer() else format(value, ".15g")
    else:
        result = str(value).strip()
    number_format = getattr(cell, "number_format", "")
    if result.isdigit() and re.fullmatch(r"0+", number_format or ""):
        result = result.zfill(len(number_format))
    return result


def _excel_identifier(cell: Any, expected_length: int | None = None) -> str:
    result = _excel_cell_text(cell)
    if result.isdigit():
        if expected_length is None:
            expected_length = 9 if len(result) <= 9 else 11
        result = result.zfill(expected_length)
    return result


def _excel_code(cell: Any) -> str:
    result = _excel_cell_text(cell)
    code = _code(result)
    if code:
        return code
    return result.zfill(2) if result.isdigit() and len(result) == 1 else result


def _excel_select_option(cell: Any, options: Mapping[str, str]) -> str:
    code = _excel_code(cell)
    return options.get(code, code)


def _excel_date(month_cell: Any, day_cell: Any, row_number: int, label: str) -> str | None:
    month_value = getattr(month_cell, "value", month_cell)
    day_text = _excel_cell_text(day_cell)
    if isinstance(month_value, (datetime, date)):
        month_date = month_value.date() if isinstance(month_value, datetime) else month_value
        if not day_text:
            return month_date.isoformat()
        month = month_date.month
        year = month_date.year
    else:
        raw_month = _excel_cell_text(month_cell)
        digits = re.sub(r"\D", "", raw_month)
        if not digits and not day_text:
            return None
        if len(digits) == 8 and not day_text:
            try:
                return datetime.strptime(digits, "%Y%m%d").date().isoformat()
            except ValueError as exc:
                raise ValueError(f"Fila {row_number}: {label} no es una fecha válida.") from exc
        if len(digits) != 6:
            raise ValueError(f"Fila {row_number}: {label} debe tener año/mes y día en columnas separadas.")
        year, month = int(digits[:4]), int(digits[4:])

    if not day_text or not day_text.isdigit():
        raise ValueError(f"Fila {row_number}: falta el día de {label} o no es válido.")
    try:
        return date(year, month, int(day_text)).isoformat()
    except ValueError as exc:
        raise ValueError(f"Fila {row_number}: {label} no es una fecha válida.") from exc


class _DGIIResponseHTMLParser(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables: list[list[list[str]]] = []
        self.inputs: dict[str, str] = {}
        self._table_stack: list[dict[str, Any]] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attributes = dict(attrs)
        if tag == "table":
            self._table_stack.append({"rows": [], "row": None, "cell": None})
        elif tag == "tr" and self._table_stack:
            self._table_stack[-1]["row"] = []
        elif tag in ("td", "th") and self._table_stack:
            table = self._table_stack[-1]
            if table["row"] is not None:
                table["cell"] = []
        elif tag == "input":
            input_id = re.sub(r"[^a-z0-9]", "", (attributes.get("id") or "").lower())
            value = attributes.get("value") or ""
            for name in ("txtRncEmisor", "txtFechaDesde", "txtFechaHasta", "hdnMessage"):
                if input_id.endswith(name.lower()):
                    self.inputs[name] = value.strip()

    def handle_data(self, data: str) -> None:
        for table in self._table_stack:
            if table["cell"] is not None:
                table["cell"].append(data)

    def handle_endtag(self, tag: str) -> None:
        if not self._table_stack:
            return
        table = self._table_stack[-1]
        if tag in ("td", "th") and table["cell"] is not None:
            table["row"].append("".join(table["cell"]).strip())
            table["cell"] = None
        elif tag == "tr" and table["row"] is not None:
            table["rows"].append(table["row"])
            table["row"] = None
        elif tag == "table":
            completed = self._table_stack.pop()
            if completed["rows"]:
                self.tables.append(completed["rows"])


def _dgii_header_key(value: str) -> str:
    normalized = unicodedata.normalize("NFD", value)
    without_accents = "".join(char for char in normalized if unicodedata.category(char) != "Mn")
    return re.sub(r"[^A-Z0-9]", "", without_accents.upper())


def _dgii_response_amount(value: str) -> str | None:
    raw = value.replace("\xa0", "").strip()
    cleaned = re.sub(r"[^0-9,.-]", "", raw)
    if not cleaned:
        return None
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        decimal_places = len(cleaned.rsplit(",", 1)[1])
        cleaned = cleaned.replace(",", ".") if cleaned.count(",") == 1 and decimal_places in (1, 2) else cleaned.replace(",", "")
    amount = _decimal(cleaned)
    return _money(amount) if amount is not None else None


def _dgii_query_period(inputs: Mapping[str, str]) -> str:
    try:
        start = datetime.strptime(inputs.get("txtFechaDesde", ""), "%d/%m/%Y").date()
        end = datetime.strptime(inputs.get("txtFechaHasta", ""), "%d/%m/%Y").date()
    except ValueError:
        return ""
    if (start.year, start.month) == (end.year, end.month):
        return f"{start.year:04d}{start.month:02d}"
    return ""


def parse_dgii_query_response(response_text: str) -> dict[str, Any]:
    """Extrae campos explícitos de la respuesta HTML de Consulta e-NCF Recibidos."""
    if not isinstance(response_text, str) or not response_text.strip():
        raise ValueError("Pegue el cuerpo de la respuesta de la consulta DGII.")
    if len(response_text.encode("utf-8")) > 2 * 1024 * 1024:
        raise ValueError("La respuesta supera el límite de 2 MB.")

    parser = _DGIIResponseHTMLParser()
    parser.feed(response_text)
    message = _dgii_header_key(parser.inputs.get("hdnMessage", ""))
    if message.startswith("NOHAYDATOS"):
        raise ValueError("La respuesta de la consulta DGII indica que no hay datos; no se importó la cuadrícula que pudiera conservar resultados anteriores.")

    result_rows = None
    column_indexes: dict[str, int] = {}
    for rows in parser.tables:
        for header_index, header_row in enumerate(rows):
            headers = [_dgii_header_key(value) for value in header_row]
            if "ENCF" not in headers or "TOTALITBIS" not in headers:
                continue
            column_indexes = {header: index for index, header in enumerate(headers)}
            result_rows = rows[header_index + 1:]
            break
        if result_rows is not None:
            break
    if result_rows is None:
        raise ValueError("No se encontró la tabla de resultados e-NCF en la respuesta. Pegue el cuerpo de la pestaña Response, no los encabezados de la solicitud.")

    query_supplier_id = re.sub(r"\D", "", parser.inputs.get("txtRncEmisor", ""))
    if len(query_supplier_id) not in (9, 11):
        query_supplier_id = ""
    details: list[dict[str, Any]] = []
    for row in result_rows:
        ncf = row[column_indexes["ENCF"]].strip() if column_indexes["ENCF"] < len(row) else ""
        if not ncf:
            continue
        supplier_id = ""
        rnc_index = column_indexes.get("RNCEMISOR")
        if rnc_index is not None and rnc_index < len(row):
            supplier_id = re.sub(r"\D", "", row[rnc_index])
        if len(supplier_id) not in (9, 11):
            supplier_id = query_supplier_id

        def cell_value(header: str) -> str:
            index = column_indexes.get(header)
            return row[index].strip() if index is not None and index < len(row) else ""

        total = _dgii_response_amount(cell_value("MONTOTOTAL"))
        itbis_billed = _dgii_response_amount(cell_value("TOTALITBIS"))
        goods_amount = None
        if total is not None and itbis_billed is not None:
            goods_amount = _money(_decimal(total) - _decimal(itbis_billed))
        received_date = cell_value("FECHARECEPCION")
        purchase_date = _as_date(received_date.split(maxsplit=1)[0]) if received_date else None

        details.append({
            "supplier_tax_id": supplier_id,
            "identification_type": infer_identification_type(supplier_id) if supplier_id else "",
            "invoice_number": ncf,
            "purchase_date": purchase_date.isoformat() if purchase_date else "",
            "goods_amount": goods_amount,
            "itbis_billed": itbis_billed,
            "itbis_withheld": _dgii_response_amount(cell_value("TOTALITBISRETENIDO")),
            "income_withheld": _dgii_response_amount(cell_value("TOTALMONTORETENCIONRENTA")),
            "dgii_query_total": total,
            "dgii_received_date": received_date,
        })
        if len(details) > MAX_RECORDS:
            raise ValueError(f"La respuesta supera el máximo de {MAX_RECORDS} comprobantes.")

    if not details:
        raise ValueError("La respuesta contiene la tabla, pero no incluye comprobantes para importar.")
    return {"period": _dgii_query_period(parser.inputs), "details": details}


def parse_excel(content: bytes) -> dict[str, Any]:
    """Lee una plantilla Excel 606 y devuelve cabecera y filas para un reporte."""
    if not content or len(content) > MAX_EXCEL_SIZE:
        raise ValueError("El archivo Excel está vacío o supera el límite de 10 MB.")

    try:
        from io import BytesIO
        from zipfile import BadZipFile

        from openpyxl import load_workbook
        from openpyxl.utils.exceptions import InvalidFileException
    except ImportError as exc:
        raise RuntimeError("La importación de Excel requiere la dependencia openpyxl.") from exc

    try:
        workbook = load_workbook(BytesIO(content), data_only=True, read_only=True)
    except (BadZipFile, InvalidFileException, OSError, ValueError, KeyError) as exc:
        raise ValueError("No se pudo leer el archivo. Seleccione un libro Excel .xlsx válido.") from exc

    try:
        worksheet = workbook.active
        compact_headers = [
            _excel_cell_text(worksheet.cell(1, column)).upper()
            for column in (1, 2, 3, 4, 6, 14)
        ]
        compact_layout = (
            worksheet.max_column >= 14
            and "RNC" in compact_headers[0]
            and "IDENTIFIC" in compact_headers[1]
            and "TIPO BIENES" in compact_headers[2]
            and "NCF" in compact_headers[3]
            and "AAAAMM" in compact_headers[4]
            and "FORMA DE PAGO" in compact_headers[5]
        )
        if compact_layout:
            first_detail_row = 2
            first_column = 1
            last_column = 15
            tax_id = ""
            period = ""
            columns = {
                "supplier_tax_id": 0,
                "identification_type": 1,
                "goods_service_type": 2,
                "invoice_number": 3,
                "modified_invoice_number": 4,
                "purchase_month": 5,
                "purchase_day": 6,
                "payment_month": 7,
                "payment_day": 8,
                "services_amount": 9,
                "goods_amount": 10,
                "itbis_billed": 12,
                "itbis_withheld": None,
                "itbis_proportionality": None,
                "itbis_cost": None,
                "itbis_perceived": None,
                "income_withholding_type": None,
                "income_withheld": None,
                "isr_perceived": None,
                "selective_consumption_tax": None,
                "other_taxes": None,
                "legal_tip": None,
                "payment_method": 13,
            }
        else:
            header = _excel_cell_text(worksheet.cell(11, 2)).upper()
            if worksheet.max_column < 26 or worksheet.max_row < 11 or "RNC" not in header:
                raise ValueError("El archivo no parece una plantilla del formato 606: faltan los encabezados de detalle.")
            first_detail_row = 12
            first_column = 2
            last_column = 26
            tax_id = _excel_identifier(worksheet.cell(4, 2))
            period = _excel_cell_text(worksheet.cell(5, 2))
            columns = {
                "supplier_tax_id": 0,
                "identification_type": 1,
                "goods_service_type": 2,
                "invoice_number": 3,
                "modified_invoice_number": 4,
                "purchase_month": 5,
                "purchase_day": 6,
                "payment_month": 7,
                "payment_day": 8,
                "services_amount": 9,
                "goods_amount": 10,
                "itbis_billed": 12,
                "itbis_withheld": 13,
                "itbis_proportionality": 14,
                "itbis_cost": 15,
                "itbis_perceived": 17,
                "income_withholding_type": 18,
                "income_withheld": 19,
                "isr_perceived": 20,
                "selective_consumption_tax": 21,
                "other_taxes": 22,
                "legal_tip": 23,
                "payment_method": 24,
            }

        if worksheet.max_row > MAX_RECORDS + first_detail_row - 1:
            raise ValueError(f"El archivo supera el máximo de {MAX_RECORDS} registros.")

        details: list[dict[str, Any]] = []
        periods: set[str] = set()
        rows = worksheet.iter_rows(
            min_row=first_detail_row,
            max_row=worksheet.max_row,
            min_col=first_column,
            max_col=last_column,
        )
        for row_number, cells in enumerate(rows, start=first_detail_row):
            if not any(_excel_cell_text(cell) for cell in cells):
                continue

            def cell_at(index: int | None) -> Any:
                return cells[index] if index is not None else None

            supplier_id_text = _excel_cell_text(cell_at(columns["supplier_tax_id"]))
            identification_type = _excel_cell_text(cell_at(columns["identification_type"]))
            if not identification_type:
                identification_type = infer_identification_type(supplier_id_text)
            expected_id_length = 9 if identification_type == "1" else 11 if identification_type == "2" else None
            supplier_id = supplier_id_text if identification_type == "3" else _excel_identifier(
                cell_at(columns["supplier_tax_id"]), expected_id_length
            )
            purchase_date = _excel_date(
                cell_at(columns["purchase_month"]),
                cell_at(columns["purchase_day"]),
                row_number,
                "la fecha del comprobante",
            )
            payment_date = _excel_date(
                cell_at(columns["payment_month"]),
                cell_at(columns["payment_day"]),
                row_number,
                "la fecha de pago",
            )
            if purchase_date:
                periods.add(purchase_date[:7].replace("-", ""))
            details.append({
                "supplier_tax_id": supplier_id,
                "identification_type": identification_type,
                "goods_service_type": _excel_select_option(
                    cell_at(columns["goods_service_type"]), GOODS_SERVICE_TYPE_OPTIONS
                ),
                "invoice_number": _excel_cell_text(cell_at(columns["invoice_number"])),
                "modified_invoice_number": _excel_cell_text(cell_at(columns["modified_invoice_number"])),
                "purchase_date": purchase_date,
                "payment_date": payment_date,
                "services_amount": _excel_cell_text(cell_at(columns["services_amount"])) or None,
                "goods_amount": _excel_cell_text(cell_at(columns["goods_amount"])) or None,
                "itbis_billed": _excel_cell_text(cell_at(columns["itbis_billed"])) or None,
                "itbis_withheld": _excel_cell_text(cell_at(columns["itbis_withheld"])) or None,
                "itbis_proportionality": _excel_cell_text(cell_at(columns["itbis_proportionality"])) or None,
                "itbis_cost": _excel_cell_text(cell_at(columns["itbis_cost"])) or None,
                "itbis_perceived": _excel_cell_text(cell_at(columns["itbis_perceived"])) or None,
                "income_withholding_type": _excel_code(cell_at(columns["income_withholding_type"])),
                "income_withheld": _excel_cell_text(cell_at(columns["income_withheld"])) or None,
                "isr_perceived": _excel_cell_text(cell_at(columns["isr_perceived"])) or None,
                "selective_consumption_tax": _excel_cell_text(
                    cell_at(columns["selective_consumption_tax"])
                ) or None,
                "other_taxes": _excel_cell_text(cell_at(columns["other_taxes"])) or None,
                "legal_tip": _excel_cell_text(cell_at(columns["legal_tip"])) or None,
                "payment_method": _excel_select_option(
                    cell_at(columns["payment_method"]), PAYMENT_METHOD_OPTIONS
                ),
            })
            if len(details) > MAX_RECORDS:
                raise ValueError(f"El archivo supera el máximo de {MAX_RECORDS} registros.")

        if compact_layout and len(periods) == 1:
            period = next(iter(periods))
        if not tax_id or not period:
            if not compact_layout:
                raise ValueError("Complete el RNC/Cédula del contribuyente y el período en el encabezado del Excel.")
        if not details:
            raise ValueError("El Excel no contiene filas de detalle para importar.")
        return {"tax_id": tax_id, "period": period, "details": details}
    finally:
        workbook.close()


def build_txt(submission: Any) -> str:
    """Crea el contenido TXT separado por | y compatible con el layout DGII."""
    errors = validate_submission(submission)
    if errors:
        raise ValueError("No se puede generar el archivo 606:\n" + "\n".join(errors))

    tax_id = _text(_value(submission, "tax_id"))
    period = _text(_value(submission, "period"))
    details = list(_value(submission, "details", []) or [])
    lines = [f"606|{tax_id}|{period}|{len(details)}"]

    for row in details:
        item = normalized_detail(row)
        purchase_date = item["purchase_date"].strftime("%Y%m%d")
        payment_date = item["payment_date"].strftime("%Y%m%d") if item["payment_date"] else ""
        values = [
            item["supplier_tax_id"],
            item["identification_type"],
            item["goods_service_type"],
            item["invoice_number"],
            item["modified_invoice_number"],
            purchase_date,
            payment_date,
            _money(item["services_amount"]),
            _money(item["goods_amount"]),
            _money(item["invoice_amount"]),
            _money(item["itbis_billed"]),
            _money(item["itbis_withheld"]),
            _money(item["itbis_proportionality"]),
            _money(item["itbis_cost"]),
            _money(item["itbis_advance"]),
            _money(item["itbis_perceived"]),
            item["income_withholding_type"],
            _money(item["income_withheld"]),
            _money(item["isr_perceived"]),
            _money(item["selective_consumption_tax"]),
            _money(item["other_taxes"]),
            _money(item["legal_tip"]),
            item["payment_method"],
        ]
        lines.append("|".join(values))

    return "\r\n".join(lines) + "\r\n"


def build_excel(submission: Any) -> bytes:
    """Crea un XLSX con el encabezado y la presentación del formato 606."""
    errors = validate_submission(submission)
    if errors:
        raise ValueError("No se puede exportar el archivo 606:\n" + "\n".join(errors))

    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise RuntimeError("La generación de Excel requiere la dependencia openpyxl.") from exc

    details = list(_value(submission, "details", []) or [])
    wb = Workbook()
    ws = wb.active
    ws.title = "Herramienta Formato 606"
    ws.sheet_view.showGridLines = False
    navy = "174A7E"
    blue = "1F4E78"
    light_blue = "C6D9F1"
    gray = "A6A6A6"
    white = "FFFFFF"
    thin_black = Side(style="thin", color="202020")

    ws.merge_cells("A1:AA1")
    ws["A1"] = "Formato de Envío de Compras de Bienes y Servicios — DGII 606"
    ws["A1"].font = Font(name="Arial", size=13, bold=True, color=navy)
    ws["A1"].alignment = Alignment(horizontal="center")
    ws.merge_cells("A2:AA2")
    ws["A2"] = "Herramienta de Distribución Gratuita"
    ws["A2"].font = Font(name="Arial", size=10, bold=True)
    ws["A2"].alignment = Alignment(horizontal="center")

    header_values = (
        ("RNC o Cédula", _text(_value(submission, "tax_id"))),
        ("Período", _text(_value(submission, "period"))),
        ("Cantidad de registros", len(details)),
        ("Total monto facturado", _money(_submission_total(submission))),
    )
    for row_number, (label, value) in enumerate(header_values, 4):
        ws.cell(row_number, 1, label)
        ws.cell(row_number, 1).font = Font(bold=True, color=white, size=9)
        ws.cell(row_number, 1).fill = PatternFill("solid", fgColor=navy)
        ws.cell(row_number, 2, value)
        ws.cell(row_number, 2).number_format = "@"
        ws.cell(row_number, 2).fill = PatternFill("solid", fgColor="E7E6E6")

    ws.merge_cells("B9:Z9")
    ws["B9"] = "Detalle"
    ws["B9"].font = Font(bold=True, color=white)
    ws["B9"].fill = PatternFill("solid", fgColor=navy)
    ws["B9"].alignment = Alignment(horizontal="center")

    # La hoja muestra las fechas en dos columnas, pero el TXT las concatena.
    logical_numbers = list(range(1, 24))
    column_number = 2
    number_row_values: dict[int, int] = {}
    for logical_number in logical_numbers:
        number_row_values[column_number] = logical_number
        if logical_number in (6, 7):
            ws.merge_cells(start_row=10, start_column=column_number, end_row=10, end_column=column_number + 1)
            column_number += 2
        else:
            column_number += 1
    number_row_values[27] = ""
    labels = [
        "RNC / Cédula", "Tipo de identificación", "Tipo bienes y servicios", "NCF",
        "NCF modificado", "Fecha comprobante\n(AAAAMM)", "Día", "Fecha de pago\n(AAAAMM)", "Día",
        "Monto facturado\nServicios", "Monto facturado\nBienes", "Monto facturado",
        "ITBIS facturado", "ITBIS retenido", "ITBIS sujeto a\nproporcionalidad",
        "ITBIS llevado al costo", "ITBIS por adelantar", "ITBIS percibido en compras",
        "Tipo de retención\nISR", "Monto retención renta", "ISR percibido en compras",
        "Impuesto selectivo\nal consumo", "Otros impuestos", "Monto propina legal", "Forma de pago", "Estatus",
    ]
    for index, label in enumerate(labels, 2):
        cell = ws.cell(11, index, label)
        cell.font = Font(bold=True, color=white, size=8)
        cell.fill = PatternFill("solid", fgColor=blue)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=thin_black, right=thin_black, top=thin_black, bottom=thin_black)
    for column, number in number_row_values.items():
        if number:
            cell = ws.cell(10, column, number)
            cell.font = Font(bold=True, color=white, size=8)
            cell.fill = PatternFill("solid", fgColor=blue)
            cell.alignment = Alignment(horizontal="center")
            cell.border = Border(left=thin_black, right=thin_black, top=thin_black, bottom=thin_black)

    for column in range(2, 27):
        width = 15
        if column in (2, 5, 6, 27):
            width = 18
        if column in (7, 8, 9, 10):
            width = 10
        ws.column_dimensions[get_column_letter(column)].width = width
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["AA"].width = 42
    ws.row_dimensions[10].height = 18
    ws.row_dimensions[11].height = 52
    ws.freeze_panes = "B12"
    ws.auto_filter.ref = f"B11:AA{11 + max(len(details), 1)}"

    row_count = max(100, len(details))
    for row_number in range(12, 12 + row_count):
        ws.cell(row_number, 1, row_number - 11)
        for column in range(1, 28):
            cell = ws.cell(row_number, column)
            cell.fill = PatternFill("solid", fgColor=light_blue if column in (1, 27) else gray)
            cell.border = Border(left=thin_black, right=thin_black, top=thin_black, bottom=thin_black)
            cell.alignment = Alignment(vertical="center")

    for offset, row in enumerate(details, 12):
        item = normalized_detail(row)
        purchase_date = item["purchase_date"]
        payment_date = item["payment_date"]
        spreadsheet_values = [
            item["supplier_tax_id"], item["identification_type"], item["goods_service_type"],
            item["invoice_number"], item["modified_invoice_number"],
            purchase_date.strftime("%Y%m") if purchase_date else "", purchase_date.strftime("%d") if purchase_date else "",
            payment_date.strftime("%Y%m") if payment_date else "", payment_date.strftime("%d") if payment_date else "",
            _money(item["services_amount"]), _money(item["goods_amount"]), _money(item["invoice_amount"]),
            _money(item["itbis_billed"]), _money(item["itbis_withheld"]), _money(item["itbis_proportionality"]),
            _money(item["itbis_cost"]), _money(item["itbis_advance"]), _money(item["itbis_perceived"]),
            item["income_withholding_type"], _money(item["income_withheld"]), _money(item["isr_perceived"]),
            _money(item["selective_consumption_tax"]), _money(item["other_taxes"]), _money(item["legal_tip"]),
            item["payment_method"], "",
        ]
        for column, value in enumerate(spreadsheet_values, 2):
            cell = ws.cell(offset, column, value)
            if column in (2, 5, 6):
                cell.number_format = "@"

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "landscape"
    ws.print_title_rows = "1:11"
    from io import BytesIO

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def _submission_total(submission: Any) -> Decimal:
    total = Decimal("0")
    for row in list(_value(submission, "details", []) or []):
        item = normalized_detail(row)
        sign = Decimal("-1") if _ncf_type(item["invoice_number"]) == "04" else Decimal("1")
        total += sign * item["invoice_amount"]
    return total


def submission_total(submission: Any) -> Decimal:
    """Total del monto facturado con notas de crédito tipo 04 restadas."""
    return _submission_total(submission)