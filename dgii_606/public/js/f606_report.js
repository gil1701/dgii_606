frappe.ui.form.on("F606 Report", {
	refresh(frm) {
		frm.add_custom_button(__("Importar Excel 606"), () => {
			open_import_dialog(frm);
		}, __("Acciones"));
		frm.add_custom_button(__("Importar respuesta de consulta DGII"), () => {
			open_dgii_response_dialog(frm);
		}, __("Acciones"));

		if (frm.is_new()) return;

		frm.add_custom_button(__("Validar 606"), () => {
			frappe.call({
				method: "dgii_606.dgii_606.doctype.f606_report.f606_report.validate_submission",
				args: { name: frm.doc.name },
				callback(response) {
					const result = response.message || {};
					if (result.valid) {
						frappe.show_alert({ message: __("El formato 606 es válido."), indicator: "green" });
					} else {
						frappe.msgprint({
							title: __("Errores en el formato 606"),
							message: (result.errors || []).join("<br>"),
							indicator: "red",
						});
					}
				},
			});
		}, __("Acciones"));

		frm.add_custom_button(__("Descargar TXT DGII"), () => {
			window.open(
				`/api/method/dgii_606.dgii_606.doctype.f606_report.f606_report.download_txt?name=${encodeURIComponent(frm.doc.name)}`,
				"_blank"
			);
		}, __("Acciones"));

		frm.add_custom_button(__("Exportar Excel 606"), () => {
			window.open(
				`/api/method/dgii_606.dgii_606.doctype.f606_report.f606_report.download_excel?name=${encodeURIComponent(frm.doc.name)}`,
				"_blank"
			);
		}, __("Acciones"));
	},
});

function open_import_dialog(frm) {
	const show_dialog = () => {
		const dialog = new frappe.ui.Dialog({
			title: __("Importar Excel 606"),
			fields: [
				{
					fieldname: "file",
					fieldtype: "Attach",
					label: __("Archivo Excel (.xlsx o .xlsm)"),
					options: ".xlsx,.xlsm",
					reqd: 1,
				},
			],
			primary_action_label: __("Importar"),
			primary_action(values) {
				if (!values.file) return;
				dialog.hide();
				frappe.call({
					method: "dgii_606.dgii_606.doctype.f606_report.f606_report.import_excel",
					args: { file_url: values.file },
					freeze: true,
					freeze_message: __("Leyendo el archivo Excel..."),
				}).then((response) => {
					const result = response.message || {};
					(result.details || []).forEach((row) => frm.add_child("details", row));
					const headerUpdates = [];
					if (result.tax_id) headerUpdates.push(frm.set_value("tax_id", result.tax_id));
					if (result.period) headerUpdates.push(frm.set_value("period", result.period));
					return Promise.all(headerUpdates);
				}).then(() => {
					frm.refresh_field("details");
					const missingHeader = !frm.doc.tax_id || !frm.doc.period;
					frappe.show_alert({
						message: missingHeader
							? __("Filas importadas y agregadas. Complete el RNC/Cédula del contribuyente y el período que falten antes de guardar.")
							: __("Filas del Excel 606 agregadas. Revise y guarde el reporte."),
						indicator: missingHeader ? "orange" : "green",
					});
				});
			},
		});
		dialog.show();
	};

	show_dialog();
}

function open_dgii_response_dialog(frm) {
	const dialog = new frappe.ui.Dialog({
		title: __("Importar respuesta de consulta DGII"),
		fields: [
			{
				fieldname: "response_text",
				fieldtype: "Small Text",
				label: __("Cuerpo de la respuesta"),
				description: __(
					"En las herramientas del navegador, copia el contenido de Response de la búsqueda e-NCF recibidos. No pegues cookies ni encabezados de autenticación."
				),
				reqd: 1,
			},
		],
		primary_action_label: __("Importar filas"),
		primary_action(values) {
			if (!values.response_text) return;
			dialog.hide();
			frappe.call({
				method: "dgii_606.dgii_606.doctype.f606_report.f606_report.import_dgii_query_response",
				args: {
					response_text: values.response_text,
					name: frm.is_new() ? "" : frm.doc.name,
				},
				freeze: true,
				freeze_message: __("Leyendo los resultados de la consulta DGII..."),
			}).then((response) => {
				const result = response.message || {};
				(result.details || []).forEach((row) => frm.add_child("details", row));
				if (result.period && !frm.doc.period) {
					return frm.set_value("period", result.period).then(() => result);
				}
				return result;
			}).then((result) => {
				frm.refresh_field("details");
				frappe.msgprint({
					title: __("Resultados DGII importados"),
					message: __(
						"Se agregaron {0} filas, sin reemplazar las existentes. Se completaron los campos disponibles y se precargó la fecha del comprobante con la fecha de recepción DGII. También se precargó el monto en bienes como monto total menos ITBIS, incluso si el comprobante corresponde a servicios. Revise las fechas, la clasificación y los importes, complete la forma de pago; el RNC del contribuyente también debe completarse en la cabecera.",
						[result.details.length]
					),
					indicator: "blue",
				});
			});
		},
	});
	dialog.show();
}

frappe.ui.form.on("F606 Detail", {
	supplier_tax_id(frm, cdt, cdn) {
		const row = locals[cdt][cdn];
		const identifier = (row.supplier_tax_id || "").trim();
		const identificationType = /^[0-9]{9}$/.test(identifier) ? "1" : /^[0-9]{11}$/.test(identifier) ? "2" : "3";
		frappe.model.set_value(cdt, cdn, "identification_type", identificationType);
	},
	services_amount(frm, cdt, cdn) {
		calculate_invoice_amount(cdt, cdn);
	},
	goods_amount(frm, cdt, cdn) {
		calculate_invoice_amount(cdt, cdn);
	},
	itbis_billed(frm, cdt, cdn) {
		calculate_itbis_advance(cdt, cdn);
	},
	itbis_cost(frm, cdt, cdn) {
		calculate_itbis_advance(cdt, cdn);
	},
});

function calculate_invoice_amount(cdt, cdn) {
	const row = locals[cdt][cdn];
	frappe.model.set_value(cdt, cdn, "invoice_amount", (row.services_amount || 0) + (row.goods_amount || 0));
}

function calculate_itbis_advance(cdt, cdn) {
	const row = locals[cdt][cdn];
	frappe.model.set_value(cdt, cdn, "itbis_advance", (row.itbis_billed || 0) - (row.itbis_cost || 0));
}