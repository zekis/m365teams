// Copyright (c) 2026, TierneyMorris and contributors
// For license information, please see license.txt

frappe.ui.form.on("M365 Teams Account", {
	refresh(frm) {
		if (!frm.is_new()) {
			// Authorize with Microsoft button
			if (frm.doc.auth_status !== "Authorized") {
				frm.add_custom_button(
					__("Authorize with Microsoft"),
					function () {
						frm.trigger("authorize_with_microsoft");
					},
					__("Actions")
				);
			} else {
				frm.add_custom_button(
					__("Re-authorize"),
					function () {
						frm.trigger("authorize_with_microsoft");
					},
					__("Actions")
				);
			}

			// Populate Chats button (only if authorized)
			if (frm.doc.auth_status === "Authorized") {
				frm.add_custom_button(
					__("Populate Chats"),
					function () {
						frm.trigger("populate_channels");
					},
					__("Actions")
				);
			}

			// Manual Sync button (only if authorized and has channels)
			if (
				frm.doc.auth_status === "Authorized" &&
				frm.doc.channel_filter &&
				frm.doc.channel_filter.length > 0
			) {
				frm.add_custom_button(
					__("Sync Now"),
					function () {
						frm.trigger("manual_sync");
					},
					__("Actions")
				);
			}

			// Auth status indicator
			if (frm.doc.auth_status === "Authorized") {
				frm.dashboard.set_headline(
					__("Authorized with Microsoft Teams"),
					"green"
				);
			} else if (frm.doc.auth_status === "Expired") {
				frm.dashboard.set_headline(
					__("Authorization expired - please re-authorize"),
					"orange"
				);
			} else {
				frm.dashboard.set_headline(
					__(
						"Not authorized - click Actions > Authorize with Microsoft to connect"
					),
					"blue"
				);
			}
		}
	},

	authorize_with_microsoft(frm) {
		frappe.call({
			method: "m365teams.m365teams.api.start_device_auth",
			args: { account_name: frm.doc.name },
			freeze: true,
			freeze_message: __("Initiating device authorization..."),
			callback: function (r) {
				if (r.message && r.message.user_code) {
					show_device_code_dialog(frm, r.message);
				}
			},
		});
	},

	populate_channels(frm) {
		frappe.call({
			method: "m365teams.m365teams.api.populate_channels",
			args: { account_name: frm.doc.name },
			freeze: true,
			freeze_message: __("Fetching recent chats from Microsoft..."),
			callback: function (r) {
				if (r.message) {
					frappe.show_alert({
						message: __(
							"Added {0} channels/chats ({1} total)",
							[r.message.added, r.message.total]
						),
						indicator: r.message.added > 0 ? "green" : "blue",
					});
					frm.reload_doc();
				}
			},
		});
	},

	manual_sync(frm) {
		frappe.call({
			method: "m365teams.m365teams.api.trigger_manual_sync",
			args: { account_name: frm.doc.name },
			freeze: true,
			freeze_message: __("Syncing Teams channels..."),
			callback: function (r) {
				if (r.message) {
					if (r.message.success) {
						frappe.show_alert({
							message: __(
								"Sync complete. Fetched: {0}, Appended: {1}, Channels: {2}",
								[
									r.message.fetched || 0,
									r.message.appended || 0,
									r.message.channels_synced || 0,
								]
							),
							indicator: "green",
						});
					} else {
						frappe.show_alert({
							message: __(
								"Sync failed: {0}",
								[r.message.message]
							),
							indicator: "red",
						});
					}
					frm.reload_doc();
				}
			},
		});
	},
});


function show_device_code_dialog(frm, flow_info) {
	let poll_interval = null;

	let dialog = new frappe.ui.Dialog({
		title: __("Authorize with Microsoft"),
		fields: [
			{
				fieldtype: "HTML",
				options:
					'<div style="text-align:center; padding: 15px 0;">' +
					"<p>" +
					__("To sign in, open the following link in your browser:") +
					"</p>" +
					'<p><a href="' +
					flow_info.verification_uri +
					'" target="_blank" style="font-size: 16px; font-weight: bold;">' +
					flow_info.verification_uri +
					"</a></p>" +
					"<p>" +
					__("and enter this code:") +
					"</p>" +
					'<p style="font-size: 28px; font-weight: bold; letter-spacing: 4px; ' +
					'font-family: monospace; background: var(--bg-light-gray); ' +
					'padding: 10px 20px; border-radius: 8px; display: inline-block;">' +
					flow_info.user_code +
					"</p>" +
					'<p style="margin-top: 15px; color: var(--text-muted);">' +
					__("Waiting for you to complete sign-in...") +
					"</p>" +
					"</div>",
			},
		],
		size: "small",
		primary_action_label: __("Cancel"),
		primary_action: function () {
			if (poll_interval) clearInterval(poll_interval);
			dialog.hide();
		},
	});

	dialog.show();

	// Open the verification URI in a new tab automatically
	window.open(flow_info.verification_uri, "_blank");

	// Poll every 5 seconds to check if user completed auth
	poll_interval = setInterval(function () {
		frappe.call({
			method: "m365teams.m365teams.api.check_device_auth",
			args: { account_name: frm.doc.name },
			async: true,
			callback: function (r) {
				if (!r.message) return;

				let status = r.message.status;

				if (status === "authorized") {
					clearInterval(poll_interval);
					dialog.hide();
					frappe.show_alert({
						message: __("Successfully authorized with Microsoft Teams!"),
						indicator: "green",
					});
					frm.reload_doc();
				} else if (status === "expired" || status === "error") {
					clearInterval(poll_interval);
					dialog.hide();
					frappe.msgprint({
						title: __("Authorization Failed"),
						message: r.message.message,
						indicator: "red",
					});
				}
				// status === "pending" → keep polling
			},
		});
	}, 5000);

	// Stop polling if dialog is closed by X button
	dialog.$wrapper.on("hidden.bs.modal", function () {
		if (poll_interval) clearInterval(poll_interval);
	});
}
