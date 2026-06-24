# Copyright (c) 2026, TierneyMorris and contributors
# For license information, please see license.txt

import frappe
from frappe import _
from frappe.model.document import Document
from datetime import datetime


class M365TeamsDraftMessage(Document):
	"""Draft Teams message for review and approval before sending"""

	def validate(self):
		if self.recipient_type == "Email" and not self.recipient_email:
			frappe.throw(_("Recipient Email is required when Recipient Type is Email"))

		if self.recipient_type == "Existing Chat" and not self.recipient_chat_id:
			frappe.throw(_("Chat ID is required when Recipient Type is Existing Chat"))

		if not self.content or not self.content.strip():
			frappe.throw(_("Message content cannot be empty"))

	def before_insert(self):
		self.status = "Draft"
		if not self.created_at:
			self.created_at = datetime.now()


def has_permission(doc, ptype, user):
	"""Custom permission check — System Manager or account owner"""
	if "System Manager" in frappe.get_roles(user):
		return True
	# Check if user owns the linked Teams Account
	if doc.teams_account:
		account_user = frappe.db.get_value("M365 Teams Account", doc.teams_account, "user")
		if account_user == user:
			return True
	return False
