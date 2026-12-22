# DGII 606 y 607 para ERPNext

Aplicación Frappe para registrar compras del formato 606, validar sus datos y descargar el archivo de texto para la DGII o un libro Excel de captura con el diseño basado en `skills/formularios/formato606.png`.

## Reporte 607

El DocType **F607 Report** registra fecha comprobante, RNC cliente, NCF emitido, subtotal, ITBIS, total, nombre de empresa, estatus, fecha de pago y monto pagado. Desde un reporte nuevo o existente, usa **Acciones → Importar Excel 607** para cargar un libro `.xlsx` o `.xlsm`; las filas se agregan al detalle actual y no reemplazan las existentes.

El importador reconoce las cabeceras del formato de referencia aunque estén en las primeras 30 filas. Las fechas `d/m/aaaa` se interpretan como día/mes/año y se guardan como fechas nativas; las filas sin estatus se marcan como `PENDIENTE`, y se permiten fecha de pago y monto pagado vacíos. El detalle muestra las diez columnas de captura, las retenciones calculadas por fila y la nota de revisión; el Excel exportado usa el mismo formato más los cálculos. Las fechas de la exportación usan `d/m/yyyy`; en el formulario, Frappe presenta las fechas según el formato regional del sitio.

El período se captura como `AAAAMM`. Los comprobantes emitidos se cuentan y suman por **fecha de factura**; las retenciones estimadas se suman por **fecha de pago**, incluso si la factura fue emitida en otro mes. La sección de clasificación también suma el **monto pagado en el período** para cada fila con fecha e importe pagado en ese mes, incluso si la fila requiere revisión de retenciones. Las **facturas a crédito sin pago en el período** son todas las facturas emitidas en ese mes cuya fecha de pago está vacía o corresponde a otro mes; se suman con ITBIS y se incluyen aunque el estatus figure como `PAGADO`, pues una fecha de pago posterior no las convierte en pagadas para el período del reporte. El cálculo inicial usa 15% de ISR sobre el subtotal (editable en el reporte) y 100% del ITBIS facturado; confirme que la tasa de ISR aplique a cada operación. Se conserva el total de la hoja; si está vacío, se calcula como subtotal más ITBIS.

La diferencia se calcula entre el monto pagado y el pago esperado después de restar ISR e ITBIS estimados. Solo se incluyen en los totales de retención las filas cuyo pago coincide con el esperado; cualquier diferencia —incluidos pagos iguales al total, inferiores al esperado o superiores al total— queda fuera de las retenciones y muestra la nota «Dejado fuera por diferencia entre el monto pagado y el monto de pago esperado», junto con los importes para revisión. Las ventas siguen contabilizándose por fecha de factura y las retenciones válidas por fecha de pago. La casilla **Mostrar pagos con diferencias o sin retenciones aparentes** muestra estas filas discrepantes. **Exportar Excel 607** genera hojas separadas de resumen mensual y detalle, con las retenciones calculadas por fila y la nota de revisión.

## Instalación

Instala el código de la aplicación en el bench que ya tenga Frappe y ERPNext. Luego instala sus dependencias, registra la app en el sitio, compila los assets de los formularios y sincroniza los DocTypes:

```bash
bench setup requirements dgii_606 --python
bench --site <sitio> install-app dgii_606
bench build --app dgii_606
bench --site <sitio> migrate
```

La aplicación declara ERPNext como requisito y `openpyxl` para importar y exportar Excel. En una instalación normal desde el repositorio, Bench instala las dependencias del paquete; el primer comando permite volver a resolverlas explícitamente cuando el código se copió o montó dentro de `apps/`. La instalación y migración sincronizan los DocTypes 606/607, sus permisos y campos; la compilación publica los scripts de formulario de ambos reportes y requiere Node.js/Yarn compatibles con la versión de Frappe del bench.

## Uso

1. Abre el módulo **DGII 606**. Para captura manual, crea un **F606 Report** o un **F607 Report**.
2. Introduce manualmente el RNC/Cédula del contribuyente, el período `AAAAMM` y las compras en **Registros 606**, o importa un libro Excel como se indica a continuación.
3. Para importar un 607, crea el **F607 Report**, completa el período si la hoja contiene facturas de más de un mes y elige **Acciones → Importar Excel 607**. Selecciona el libro con las cabeceras del formato de referencia; revisa las filas agregadas y guarda el reporte.
4. Para usar la importación nativa, abre el listado **F606 Report** y elige **Import**. Descarga la plantilla del importador para respetar la estructura de cabecera y tabla hija; carga un archivo `.xlsx` o `.csv`. El paso **Map columns** permite asociar cada columna de origen con `tax_id`, `period` o los campos de **Registros 606**, y omitir columnas que no se necesiten.
5. También puedes usar **Importar Excel 606** en **Acciones** para importar `.xlsx` o `.xlsm` con el formato de captura 606 o la tabla compacta DGII. Las líneas importadas se agregan después de las existentes; se actualizan los datos de cabecera que incluya el archivo. Revisa y guarda el reporte.
5. Para usar los resultados de **Consulta e-NCF Recibidos** de la DGII, elige **Importar respuesta de consulta DGII** y pega el cuerpo de `Response` del postback que contiene la cuadrícula. Se agregan las filas encontradas y, si las fechas del filtro están en el mismo mes, se sugiere ese período; el RNC/Cédula del contribuyente sigue siendo un dato de cabecera que debes completar.
6. Guarda el reporte y usa **Validar 606**, **Descargar TXT DGII** o **Exportar Excel 606** en **Acciones**.

En **Registros 606**, la fila debajo de los encabezados permite buscar en cada columna visible; al escribir, la cuadrícula muestra las filas que coinciden y puedes borrar el texto para quitar ese filtro. Los filtros aparecen desde que hay al menos una fila.

La importación acepta dos diseños: la plantilla de la app (cabecera en `B4:B5`, encabezados en la fila 11 y detalle desde la fila 12) y la tabla compacta DGII (encabezados en la fila 1 y detalle desde la fila 2). En la tabla compacta, el período se deduce de las fechas de compra si todas corresponden al mismo mes; como no contiene el RNC/Cédula del contribuyente, ese dato se conserva del formulario o debe completarse manualmente. Acepta libros de hasta 10 MB y 10 000 registros; las filas vacías y columnas calculadas se omiten, y la app recalcula los importes derivados al guardar.

La respuesta de la consulta DGII llena NCF, RNC del emisor (desde la columna o el filtro), ITBIS facturado, ITBIS retenido y retención de renta. Como valor inicial, asigna a **Fecha del comprobante** la fecha de recepción mostrada por DGII y conserva la fecha/hora completa como referencia; revisa la fecha si no corresponde al comprobante. También asigna a **Monto facturado en bienes** el monto total menos el ITBIS, incluso si el comprobante corresponde a servicios; revisa y ajusta la clasificación e importes según corresponda. La respuesta no separa los montos de bienes y servicios; completa los demás datos faltantes. La integración solo analiza el texto pegado y no inicia sesión ni consulta el portal por su cuenta.

Al introducir el RNC/Cédula del proveedor, el tipo se deduce automáticamente: 9 dígitos asignan RNC (1), 11 dígitos asignan cédula (2) y cualquier otro patrón asigna pasaporte (3). El campo de tipo sigue editable. Para pasaportes se permiten identificadores alfanuméricos de hasta 20 caracteres; RNC y cédula se validan por longitud y carácter numérico, sin cálculo de dígito verificador.

La validación también comprueba período desde `201805`, hasta 10 000 registros, estructura NCF, importes no negativos, fechas y duplicados de NCF por proveedor. El monto facturado se calcula con servicios más bienes y el total neto descuenta NCF tipo `04`. Las columnas internas de estatus no se incluyen en el TXT.

## Pruebas del núcleo

Desde la raíz del proyecto:

```bash
python3 -m unittest discover -s dgii_606/tests -v
```

Las pruebas del núcleo no requieren un sitio Frappe activo. La instalación completa de DocTypes y las descargas deben probarse en un bench con ERPNext.