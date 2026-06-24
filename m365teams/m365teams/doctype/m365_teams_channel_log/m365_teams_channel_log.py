# Copyright (c) 2026, TierneyMorris and contributors
# For license information, please see license.txt

import frappe
from frappe import _
from frappe.model.document import Document


class M365TeamsChannelLog(Document):
	"""Daily rolling log of Teams channel messages"""

	def validate(self):
		# Enforce uniqueness of (channel_id, log_date)
		if self.channel_id and self.log_date:
			existing = frappe.db.exists(
				"M365 Teams Channel Log",
				{
					"name": ["!=", self.name],
					"channel_id": self.channel_id,
					"log_date": self.log_date,
				},
			)
			if existing:
				frappe.throw(
					_("A log for channel {0} on date {1} already exists: {2}").format(
						self.channel_name or self.channel_id,
						self.log_date,
						existing,
					)
				)
