# Copyright (c) 2026, TierneyMorris and contributors
# For license information, please see license.txt

import frappe
from frappe import _
from frappe.model.document import Document


class M365TeamsAccount(Document):
	"""Configure Teams channel message sync for a user"""

	def validate(self):
		if not self.user:
			frappe.throw(_("Frappe User is required"))

		if not self.user_email:
			frappe.throw(_("M365 User Email is required"))

		# Check for duplicate user_email per service principal
		if self.service_principal and self.user_email:
			duplicate = frappe.db.exists(
				"M365 Teams Account",
				{
					"name": ["!=", self.name],
					"service_principal": self.service_principal,
					"user_email": self.user_email,
				},
			)
			if duplicate:
				frappe.throw(
					_("Teams account for {0} already exists for this service principal").format(
						self.user_email
					)
				)

		# Validate channel_filter entries have required fields
		for row in self.channel_filter or []:
			if not row.channel_id:
				frappe.throw(
					_("Row {0}: Channel ID is required").format(row.idx)
				)


def has_permission(doc, ptype, user):
	"""Custom permission check"""
	if "System Manager" in frappe.get_roles(user):
		return True
	if doc.user == user:
		return True
	return False
