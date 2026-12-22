function roundMoney(value) {
	return Math.round((Number(value || 0) + Number.EPSILON) * 100) / 100;
}

function safeText(value) {
	return frappe.utils.escape_html(String(value == null ? "" : value));
}

function updateDetailTotal(cdt, cdn) {
	const row = locals[cdt] && locals[cdt][cdn];
	if (row) {
		frappe.model.set_value(cdt, cdn, "total", roundMoney(Number(row.subtotal || 0) + Number(row.itbis || 0)));
	}
}

function renderPaymentDifferences(frm) {
	const field = frm.fields_dict.payment_differences_html;
	if (!field) return;
	if (!frm.doc.show_payment_differences) {
		field.$wrapper.empty();
		return;
	}

	const period = String(frm.doc.period || "");
	const isrRate = Number(frm.doc.isr_rate || 0);
	const differences = [];
	(frm.doc.details || []).forEach((row) => {
		const paymentDate = String(row.payment_date || "");
		if (paymentDate.replace(/-/g, "").slice(0, 6) !== period || row.amount_paid == null || row.amount_paid === "") return;

		const subtotal = Number(row.subtotal || 0);
		const itbis = Number(row.itbis || 0);
		const total = roundMoney(Number(row.total || subtotal + itbis));
		const incomeWithheld = roundMoney(subtotal * isrRate / 100);
		const expected = roundMoney(total - incomeWithheld - itbis);
		const paid = roundMoney(row.amount_paid);
		const difference = roundMoney(paid - expected);
		const paidWithoutWithholding = Math.abs(paid - total) < 0.01;
		if (!paidWithoutWithholding && paid <= total && Math.abs(difference) < 0.01) return;

		differences.push({
			invoice: row.ncf || "",
			customer: row.customer_name || row.customer_tax_id || "",
			paymentDate,
			paid,
			expected,
			difference,
			incomeWithheld: 0,
			itbisWithheld: 0,
			note: `${__("Dejado fuera por diferencia entre el monto pagado y el monto de pago esperado")}. ${__("Pagado")}: ${paid.toFixed(2)}; ${__("esperado")}: ${expected.toFixed(2)}; ${__("diferencia")}: ${difference.toFixed(2)}.`,
		});
	});

	if (!differences.length) {
		field.$wrapper.html(`<div class="text-muted">${__("No hay pagos discrepantes en las fechas del período seleccionado.")}</div>`);
		return;
	}

	const rows = differences.map((item) => `
		<tr>
			<td>${safeText(item.invoice)}</td><td>${safeText(item.customer)}</td><td>${safeText(item.paymentDate)}</td>
			<td class="text-right">${item.paid.toFixed(2)}</td><td class="text-right">${item.expected.toFixed(2)}</td>
			<td class="text-right">${item.difference.toFixed(2)}</td><td class="text-right">${item.incomeWithheld.toFixed(2)}</td>
			<td class="text-right">${item.itbisWithheld.toFixed(2)}</td><td>${safeText(item.note)}</td>
		</tr>`).join("");
	field.$wrapper.html(`
		<div class="table-responsive">
			<table class="table table-bordered table-condensed">
				<thead><tr><th>NCF</th><th>${__("Cliente")}</th><th>${__("Fecha de pago")}</th><th>${__("Pagado")}</th><th>${__("Esperado")}</th><th>${__("Diferencia")}</th><th>${__("ISR estimado")}</th><th>ITBIS</th><th>${__("Nota de revisión")}</th></tr></thead>
				<tbody>${rows}</tbody>
			</table>
		</div>`);
}

frappe.ui.form.on("F607 Report", {
	refresh(frm) {
		frm.toggle_display("payment_differences_html", !!frm.doc.show_payment_differences);
		renderPaymentDifferences(frm);
		frm.add_custom_button(__("Importar Excel 607"), () => open607ImportDialog(frm), __("Acciones"));
		if (!frm.is_new()) {
			frm.add_custom_button(__("Exportar Excel 607"), () => {
				window.open(
					`/api/method/dgii_606.dgii_606.doctype.f607_report.f607_report.download_excel?name=${encodeURIComponent(frm.doc.name)}`,
					"_blank"
				);
			});
		}
	},
	period(frm) {
		renderPaymentDifferences(frm);
	},
	isr_rate(frm) {
		renderPaymentDifferences(frm);
	},
	show_payment_differences(frm) {
		frm.toggle_display("payment_differences_html", !!frm.doc.show_payment_differences);
		renderPaymentDifferences(frm);
	},
});

function open607ImportDialog(frm) {
	const dialog = new frappe.ui.Dialog({
		title: __("Importar Excel 607"),
		fields: [
			{
				fieldname: "file",
				fieldtype: "Attach",
				label: __("Archivo Excel (.xlsx o .xlsm)"),
				options: ".xlsx,.xlsm",
				reqd: 1,
			},
		],
		primary_action_label: __("Importar filas"),
		primary_action(values) {
			if (!values.file) return;
			dialog.hide();
			frappe.call({
				method: "dgii_606.dgii_606.doctype.f607_report.f607_report.import_excel",
				args: { file_url: values.file, name: frm.is_new() ? "" : frm.doc.name },
				freeze: true,
				freeze_message: __("Leyendo las filas del Excel 607..."),
			}).then((response) => {
				const result = response.message || {};
				(result.details || []).forEach((row) => frm.add_child("details", row));
				if (result.period && !frm.doc.period) {
					return frm.set_value("period", result.period).then(() => result);
				}
				return result;
			}).then((result) => {
				frm.refresh_field("details");
				const missingPeriod = !frm.doc.period;
				frappe.show_alert({
					message: missingPeriod
						? __("Se agregaron {0} filas. Indique el período AAAAMM del reporte antes de guardar.", [result.details.length])
						: __("Se agregaron {0} filas al detalle 607. Revise y guarde el reporte.", [result.details.length]),
					indicator: missingPeriod ? "orange" : "green",
				});
			});
		},
	});
	dialog.show();
}

frappe.ui.form.on("F607 Detail", {
	invoice_date(frm) { renderPaymentDifferences(frm); },
	payment_date(frm) { renderPaymentDifferences(frm); },
	subtotal(frm, cdt, cdn) {
		updateDetailTotal(cdt, cdn);
		renderPaymentDifferences(frm);
	},
	itbis(frm, cdt, cdn) {
		updateDetailTotal(cdt, cdn);
		renderPaymentDifferences(frm);
	},
	amount_paid(frm) { renderPaymentDifferences(frm); },
});