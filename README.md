# DGII 606 para ERPNext

Aplicación Frappe para registrar compras del formato 606, validar sus datos y descargar el archivo de texto para la DGII o un libro Excel de captura con el diseño basado en `skills/formularios/formato606.png`.

## Instalación

Instala la aplicación en el bench (con ERPNext/Frappe ya instalado) y luego en el sitio deseado:

```bash
bench --site <sitio> install-app dgii_606
```

La dependencia `openpyxl` para importar y exportar Excel se instala desde `setup.py` al agregar la aplicación al bench.

## Uso

1. Abre el módulo **DGII 606**. Para captura manual, crea un **F606 Report**; para carga masiva, usa la opción nativa del paso 3.
2. Introduce manualmente el RNC/Cédula del contribuyente, el período `AAAAMM` y las compras en **Registros 606**, o importa un libro Excel como se indica a continuación.
3. Para usar la importación nativa, abre el listado **F606 Report** y elige **Import**. Descarga la plantilla del importador para respetar la estructura de cabecera y tabla hija; carga un archivo `.xlsx` o `.csv`. El paso **Map columns** permite asociar cada columna de origen con `tax_id`, `period` o los campos de **Registros 606**, y omitir columnas que no se necesiten.
4. También puedes usar **Importar Excel 606** en **Acciones** para importar `.xlsx` o `.xlsm` con el formato de captura 606 o la tabla compacta DGII. Las líneas importadas se agregan después de las existentes; se actualizan los datos de cabecera que incluya el archivo. Revisa y guarda el reporte.
5. Guarda el reporte y usa **Validar 606**, **Descargar TXT DGII** o **Exportar Excel 606** en **Acciones**.

La importación acepta dos diseños: la plantilla de la app (cabecera en `B4:B5`, encabezados en la fila 11 y detalle desde la fila 12) y la tabla compacta DGII (encabezados en la fila 1 y detalle desde la fila 2). En la tabla compacta, el período se deduce de las fechas de compra si todas corresponden al mismo mes; como no contiene el RNC/Cédula del contribuyente, ese dato se conserva del formulario o debe completarse manualmente. Acepta libros de hasta 10 MB y 10 000 registros; las filas vacías y columnas calculadas se omiten, y la app recalcula los importes derivados al guardar.

Al introducir el RNC/Cédula del proveedor, el tipo se deduce automáticamente: 9 dígitos asignan RNC (1), 11 dígitos asignan cédula (2) y cualquier otro patrón asigna pasaporte (3). El campo de tipo sigue editable. Para pasaportes se permiten identificadores alfanuméricos de hasta 20 caracteres; RNC y cédula se validan por longitud y carácter numérico, sin cálculo de dígito verificador.

La validación también comprueba período desde `201805`, hasta 10 000 registros, estructura NCF, importes no negativos, fechas y duplicados de NCF por proveedor. El monto facturado se calcula con servicios más bienes y el total neto descuenta NCF tipo `04`. Las columnas internas de estatus no se incluyen en el TXT.

## Pruebas del núcleo

Desde la raíz del proyecto:

```bash
python3 -m unittest discover -s dgii_606/tests -v
```

Las pruebas del núcleo no requieren un sitio Frappe activo. La instalación completa de DocTypes y las descargas deben probarse en un bench con ERPNext.