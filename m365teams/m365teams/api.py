# Copyright (c) 2026, TierneyMorris and contributors
# For license information, please see license.txt

"""
API endpoints for M365 Teams Integration
Whitelisted functions for frontend/client access
"""

import frappe
from frappe import _
from m365teams.m365teams.auth import (
	test_connection,
	get_delegated_access_token,
	initiate_device_code_flow,
	poll_device_code_auth,
)
from m365teams.m365teams.graph_api import (
	get_user_chats,
	send_chat_message,
	create_one_on_one_chat,
)
from m365teams.m365teams.sync import sync_teams_account


@frappe.whitelist()
def test_service_principal_connection(service_principal_name):
	"""Test service principal credentials. System Manager only."""
	if "System Manager" not in frappe.get_roles(frappe.session.user):
		frappe.throw(_("Only System Manager can test service principal connections"))
	return test_connection(service_principal_name)


@frappe.whitelist()
def get_available_service_principals():
	"""Get list of enabled service principals."""
	return frappe.get_all(
		"M365 Teams Service Principal Settings",
		filters={"enabled": 1},
		fields=["name", "service_principal_name", "tenant_name", "tenant_id"],
	)


@frappe.whitelist()
def start_device_auth(account_name):
	"""
	Start device code flow for delegated auth.
	Returns a user_code for the user to enter at microsoft.com/devicelogin.

	Args:
		account_name: Name of M365 Teams Account

	Returns:
		dict with user_code, verification_uri, expires_in, message
	"""
	if not frappe.has_permission("M365 Teams Account", "write", account_name):
		frappe.throw(_("You don't have permission to authorize this account"))

	return initiate_device_code_flow(account_name)


@frappe.whitelist()
def check_device_auth(account_name):
	"""
	Poll to check if device code auth has completed.

	Args:
		account_name: Name of M365 Teams Account

	Returns:
		dict with status (pending/authorized/expired/error) and message
	"""
	if not frappe.has_permission("M365 Teams Account", "write", account_name):
		frappe.throw(_("You don't have permission to authorize this account"))

	return poll_device_code_auth(account_name)


@frappe.whitelist()
def populate_channels(account_name, max_chats=20):
	"""
	Fetch the most recent chats and add them to the account's channel_filter table.
	Skips duplicates. New entries default to sync_enabled=0.

	Args:
		account_name: Name of M365 Teams Account
		max_chats: Max number of chats to add (default 20)

	Returns:
		dict with added count and total
	"""
	account = frappe.get_doc("M365 Teams Account", account_name)

	if not frappe.has_permission("M365 Teams Account", "write", account_name):
		frappe.throw(_("You don't have permission to modify this account"))

	if account.auth_status != "Authorized":
		frappe.throw(_("Account must be authorized first. Click Actions > Authorize with Microsoft."))

	access_token = get_delegated_access_token(account_name)

	existing_channel_ids = {row.channel_id for row in (account.channel_filter or [])}
	added_count = 0

	# Fetch recent chats (top 50, take most recent max_chats)
	chats = get_user_chats(access_token)[:int(max_chats)]

	for chat in chats:
		chat_id = chat.get("id")
		if not chat_id or chat_id in existing_channel_ids:
			continue

		topic = chat.get("topic", "")
		members = chat.get("members", [])

		if topic:
			display_name = topic
		elif members:
			member_names = [
				m.get("displayName", "")
				for m in members
				if m.get("displayName")
			]
			display_name = ", ".join(member_names[:4])
			if len(member_names) > 4:
				display_name += f" +{len(member_names) - 4}"
		else:
			display_name = f"Chat ({chat.get('chatType', '')})"

		account.append("channel_filter", {
			"channel_type": "Chat",
			"team_id": "",
			"team_name": "",
			"channel_id": chat_id,
			"channel_name": display_name,
			"sync_enabled": 1,
		})
		existing_channel_ids.add(chat_id)
		added_count += 1

	if added_count > 0:
		account.save()
		frappe.db.commit()

	return {
		"added": added_count,
		"total": len(account.channel_filter or []),
	}


@frappe.whitelist()
def trigger_manual_sync(account_name):
	"""Manually trigger sync for a Teams account."""
	if not frappe.has_permission("M365 Teams Account", "read", account_name):
		frappe.throw(_("You don't have permission to sync this account"))

	return sync_teams_account(account_name, sync_type="Manual Sync")


@frappe.whitelist()
def get_sync_status(account_name=None):
	"""Get sync status and recent logs."""
	if account_name:
		account = frappe.get_doc("M365 Teams Account", account_name)
		logs = frappe.get_all(
			"M365 Teams Sync Log",
			filters={"teams_account": account_name},
			fields=[
				"name",
				"sync_type",
				"status",
				"start_time",
				"end_time",
				"messages_fetched",
				"messages_created",
				"channels_synced",
			],
			order_by="start_time desc",
			limit=10,
		)
		return {"account": account.as_dict(), "logs": logs}
	else:
		accounts = frappe.get_all(
			"M365 Teams Account",
			filters={"enabled": 1},
			fields=[
				"name",
				"account_name",
				"user_email",
				"enabled",
				"last_sync_time",
				"last_sync_status",
			],
		)
		return {"accounts": accounts}


@frappe.whitelist()
def create_draft_message(account_name, content, recipient_email=None, chat_id=None, subject=None, source=None):
	"""
	Create a draft Teams message for review and approval.
	Intended for use by external agents and automation.

	Args:
		account_name: Name of M365 Teams Account to send from
		content: HTML message body
		recipient_email: M365 email of recipient (for new/existing 1:1 DM)
		chat_id: Existing chat ID (for group chats or known conversations)
		subject: Optional subject/context for the reviewer
		source: Who/what created this draft (e.g. "AI Agent")

	Returns:
		dict with name and status of created draft
	"""
	if not frappe.db.exists("M365 Teams Account", account_name):
		frappe.throw(_("Teams Account {0} does not exist").format(account_name))

	if not recipient_email and not chat_id:
		frappe.throw(_("Either recipient_email or chat_id is required"))

	if not content or not content.strip():
		frappe.throw(_("Message content cannot be empty"))

	# Determine recipient type and display name
	if recipient_email:
		recipient_type = "Email"
		display_name = recipient_email
	else:
		recipient_type = "Existing Chat"
		display_name = ""
		# Try to resolve display name from channel_filter
		channel_name = frappe.db.get_value(
			"M365 Teams Channel Filter",
			{"channel_id": chat_id, "parent": account_name},
			"channel_name",
		)
		if channel_name:
			display_name = channel_name

	draft = frappe.get_doc({
		"doctype": "M365 Teams Draft Message",
		"teams_account": account_name,
		"recipient_type": recipient_type,
		"recipient_email": recipient_email or "",
		"recipient_chat_id": chat_id or "",
		"recipient_display_name": display_name,
		"subject": subject or "",
		"content": content,
		"source": source or "",
	})
	draft.insert(ignore_permissions=True)
	frappe.db.commit()

	return {"name": draft.name, "status": "Draft"}


@frappe.whitelist()
def send_draft_message(draft_name):
	"""
	Approve and send a draft Teams message.
	Called by the "Approve & Send" button on the draft form.

	Args:
		draft_name: Name of M365 Teams Draft Message

	Returns:
		dict with status and message
	"""
	from datetime import datetime

	draft = frappe.get_doc("M365 Teams Draft Message", draft_name)

	if draft.status != "Draft":
		frappe.throw(_("Only drafts can be sent. Current status: {0}").format(draft.status))

	# Permission check: user must have write access to the linked account
	if not frappe.has_permission("M365 Teams Account", "write", draft.teams_account):
		frappe.throw(_("You don't have permission to send messages from this account"))

	account = frappe.get_doc("M365 Teams Account", draft.teams_account)

	if account.auth_status != "Authorized":
		frappe.throw(_("Account must be authorized first"))

	try:
		access_token = get_delegated_access_token(draft.teams_account)

		# Resolve chat ID
		if draft.recipient_type == "Email":
			chat = create_one_on_one_chat(
				sender_email=account.user_email,
				recipient_email=draft.recipient_email,
				access_token=access_token,
			)
			resolved_chat_id = chat.get("id")
			if not resolved_chat_id:
				frappe.throw(_("Failed to create or find chat with {0}").format(draft.recipient_email))
			draft.db_set("resolved_chat_id", resolved_chat_id, update_modified=False)
		else:
			resolved_chat_id = draft.recipient_chat_id

		# Send the message
		result = send_chat_message(
			chat_id=resolved_chat_id,
			content=draft.content,
			access_token=access_token,
		)

		sent_message_id = result.get("id", "")
		draft.db_set("status", "Sent", update_modified=True)
		draft.db_set("sent_at", datetime.now(), update_modified=False)
		draft.db_set("sent_message_id", sent_message_id, update_modified=False)
		draft.db_set("error_message", "", update_modified=False)
		frappe.db.commit()

		return {"status": "Sent", "message": "Message sent successfully"}

	except Exception as e:
		error_msg = str(e)
		draft.db_set("status", "Failed", update_modified=True)
		draft.db_set("error_message", error_msg[:500], update_modified=False)
		frappe.db.commit()

		frappe.log_error(
			title=f"M365 Teams Draft Send Failed: {draft_name}",
			message=error_msg,
		)

		return {"status": "Failed", "message": error_msg}
