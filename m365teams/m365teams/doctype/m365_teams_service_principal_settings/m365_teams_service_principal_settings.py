# Copyright (c) 2026, TierneyMorris and contributors
# For license information, please see license.txt

import frappe
from frappe.model.document import Document


class M365TeamsServicePrincipalSettings(Document):
	"""Store M365 app registration credentials for Teams integration (per tenant)"""

	def validate(self):
		if not self.authority_url and self.tenant_id:
			self.authority_url = f"https://login.microsoftonline.com/{self.tenant_id}"
		if not self.graph_api_endpoint:
			self.graph_api_endpoint = "https://graph.microsoft.com/v1.0"
		if not self.scopes:
			self.scopes = "https://graph.microsoft.com/.default"

	def on_update(self):
		if self.has_value_changed("client_id") or self.has_value_changed("client_secret") or self.has_value_changed("tenant_id"):
			self.token_cache = None
			self.last_token_refresh = None
			self.token_expires_at = None
