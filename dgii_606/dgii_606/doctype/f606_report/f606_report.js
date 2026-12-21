frappe.ui.form.on("F606 Report", {
	refresh(frm) {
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

frappe.ui.form.on("F606 Detail", {
	supplier_tax_id(frm, cdt, cdn) {
		const row = locals[cdt][cdn];
		frappe.model.set_value(cdt, cdn, "identification_type", (row.supplier_tax_id || "").length === 11 ? "2" : "1");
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