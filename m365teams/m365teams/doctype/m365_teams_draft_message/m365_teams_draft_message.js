// Copyright (c) 2026, TierneyMorris and contributors
// For license information, please see license.txt

frappe.ui.form.on("M365 Teams Draft Message", {
	refresh(frm) {
		// Status indicators
		if (frm.doc.status === "Draft") {
			frm.page.set_indicator("Draft", "blue");
		} else if (frm.doc.status === "Sent") {
			frm.page.set_indicator("Sent", "green");
		} else if (frm.doc.status === "Failed") {
			frm.page.set_indicator("Failed", "red");
		}

		// Approve & Send button — only for Draft status
		if (frm.doc.status === "Draft" && !frm.is_new()) {
			frm.add_custom_button(__("Approve & Send"), function () {
				frappe.confirm(
					__("Send this message to Teams?"),
					function () {
						const do_send = function () {
							frm.call({
								method: "m365teams.m365teams.api.send_draft_message",
								args: { draft_name: frm.doc.name },
								freeze: true,
								freeze_message: __("Sending message to Teams..."),
								callback: function (r) {
									if (r.message) {
										if (r.message.status === "Sent") {
											frappe.show_alert({
												message: __("Message sent successfully!"),
												indicator: "green",
											});
										} else {
											frappe.show_alert({
												message: __("Failed to send: {0}", [r.message.message]),
												indicator: "red",
											});
										}
										frm.reload_doc();
									}
								},
							});
						};
						// Persist any unsaved edits BEFORE sending — the server
						// reads the draft by name, so without this the saved
						// version (not your in-form edits) goes out.
						if (frm.is_dirty()) {
							frm.save().then(do_send);
						} else {
							do_send();
						}
					}
				);
			}).addClass("btn-primary");
		}

		// Disable editing when sent
		if (frm.doc.status === "Sent") {
			frm.disable_save();
		}
	},
});
