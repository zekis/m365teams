# Copyright (c) 2026, TierneyMorris and contributors
# For license information, please see license.txt

"""
Teams channel message synchronization module
Core logic for syncing Teams messages into daily rolling channel log documents
"""

import frappe
from frappe import _
from datetime import datetime
from dateutil import parser as dateutil_parser
from m365teams.m365teams.auth import get_access_token, get_delegated_access_token
from m365teams.m365teams.graph_api import (
	get_channel_messages,
	get_chat_messages,
	get_user_chats,
)


def sync_teams_account(account_name, sync_type="Scheduled Sync"):
	"""
	Sync all enabled channels for a Teams account.
	Entry point for per-account sync.

	Args:
		account_name: Name of M365 Teams Account
		sync_type: Type of sync for logging

	Returns:
		dict: Sync results
	"""
	account = frappe.get_doc("M365 Teams Account", account_name)

	if not account.enabled:
		return {"success": False, "message": "Account is not enabled"}

	# Create sync log
	sync_log = _create_sync_log(account, sync_type=sync_type)

	try:
		# Use delegated token if authorized, otherwise fall back to service principal
		if account.auth_status == "Authorized":
			access_token = get_delegated_access_token(account.name)
		else:
			access_token = get_access_token(account.service_principal)

		# Auto-discover: add any recently-active chats we don't yet have
		# rows for so new conversation partners pick up without anyone
		# clicking "Populate Chats". Bounded by Graph's $top=50 cap AND
		# AUTO_DISCOVER_WINDOW_DAYS (default 30 days) so this can never
		# balloon to thousands. Failure must NEVER break the per-channel
		# sync below.
		try:
			new_count, _seen = _discover_recent_chats(account, access_token)
			if new_count:
				print(
					f"M365 Teams: auto-discovered {new_count} new chat(s) for {account_name}"
				)
		except Exception:
			frappe.log_error(
				title=f"M365 Teams: auto-discover failed for {account_name}",
				message=frappe.get_traceback(),
			)

		total_fetched = 0
		total_appended = 0
		channels_synced = 0
		channels_failed = 0

		enabled_channels = [ch for ch in (account.channel_filter or []) if ch.sync_enabled]

		if not enabled_channels:
			_update_sync_log(
				sync_log,
				status="Success",
				messages_fetched=0,
				messages_created=0,
				channels_synced=0,
				channels_failed=0,
			)
			return {
				"success": True,
				"message": "No enabled channels to sync",
				"fetched": 0,
				"appended": 0,
			}

		for channel_row in enabled_channels:
			try:
				result = sync_channel(account, channel_row, access_token)
				total_fetched += result.get("fetched", 0)
				total_appended += result.get("appended", 0)
				channels_synced += 1
			except Exception as e:
				channels_failed += 1
				frappe.log_error(
					title=f"M365 Teams Channel Sync Failed: {channel_row.channel_name}",
					message=(
						f"Account: {account_name}\n"
						f"Team: {channel_row.team_name}\n"
						f"Channel: {channel_row.channel_name}\n"
						f"Error: {str(e)}"
					),
				)

		# Update account status
		status = "Success" if channels_failed == 0 else "Failed"
		account.db_set("last_sync_time", datetime.now(), update_modified=False)
		account.db_set("last_sync_status", status, update_modified=False)
		account.db_set("sync_error_message", None, update_modified=False)

		_update_sync_log(
			sync_log,
			status=status,
			messages_fetched=total_fetched,
			messages_created=total_appended,
			channels_synced=channels_synced,
			channels_failed=channels_failed,
		)

		frappe.db.commit()

		return {
			"success": True,
			"fetched": total_fetched,
			"appended": total_appended,
			"channels_synced": channels_synced,
			"channels_failed": channels_failed,
		}

	except Exception as e:
		error_msg = str(e)
		frappe.log_error(
			title=f"M365 Teams Sync Failed: {account_name}",
			message=error_msg,
		)
		account.db_set("last_sync_status", "Failed", update_modified=False)
		account.db_set("sync_error_message", error_msg[:500], update_modified=False)
		_update_sync_log(sync_log, status="Failed", error_message=error_msg)
		frappe.db.commit()
		return {"success": False, "message": error_msg}


def sync_channel(account, channel_row, access_token):
	"""
	Sync a single channel. Fetches new messages since last_synced_message_time,
	formats them as HTML, and appends to the daily channel log.

	Args:
		account: M365 Teams Account doc
		channel_row: M365 Teams Channel Filter child row
		access_token: Bearer token

	Returns:
		dict with fetched, appended counts
	"""
	team_id = channel_row.team_id
	channel_id = channel_row.channel_id
	channel_type = getattr(channel_row, "channel_type", "Channel") or "Channel"

	# Determine the "since" datetime for incremental sync
	# Only use last_synced_message_time (set after first successful sync).
	# On first sync, since_datetime is None — fetches the latest page of messages.
	since_datetime = None
	if channel_row.last_synced_message_time:
		since_datetime = (
			frappe.utils.get_datetime(channel_row.last_synced_message_time)
			.strftime("%Y-%m-%dT%H:%M:%S.000Z")
		)

	# Fetch messages from Graph API — different endpoint for chats vs channels
	if channel_type == "Chat":
		messages = get_chat_messages(
			chat_id=channel_id,
			access_token=access_token,
			since_datetime=since_datetime,
		)
	else:
		messages = get_channel_messages(
			team_id=team_id,
			channel_id=channel_id,
			access_token=access_token,
			since_datetime=since_datetime,
		)

	if not messages:
		channel_row.db_set("last_sync_time", datetime.now(), update_modified=False)
		return {"fetched": 0, "appended": 0}

	# Filter: only top-level messages (messageType == "message"), skip system events
	user_messages = [m for m in messages if m.get("messageType") == "message"]

	fetched = len(user_messages)
	appended = 0
	latest_message_time = None

	# Group messages by date (UTC date from createdDateTime)
	messages_by_date = {}
	for msg in user_messages:
		created_dt = _parse_teams_datetime(msg.get("createdDateTime"))
		if not created_dt:
			continue
		msg_date = created_dt.date()
		if msg_date not in messages_by_date:
			messages_by_date[msg_date] = []
		messages_by_date[msg_date].append(msg)

		# Track latest message time
		if latest_message_time is None or created_dt > latest_message_time:
			latest_message_time = created_dt

	# Process each date group
	for log_date, day_messages in sorted(messages_by_date.items()):
		log_doc, _created = get_or_create_daily_log(
			account=account,
			team_id=team_id,
			team_name=channel_row.team_name,
			channel_id=channel_id,
			channel_name=channel_row.channel_name,
			log_date=log_date,
		)

		count = append_messages_to_log(log_doc, day_messages)
		appended += count

		# New daily logs already fire trigger_lite via after_insert (content
		# is populated synchronously above, before the async dispatch runs).
		# Same-day follow-up batches are appended via db_set, which emits no
		# doc event -> fire trigger_lite explicitly so they reach Paperclip
		# in real time instead of being silently dropped until tomorrow.
		if count > 0 and not _created:
			_fire_trigger_lite(log_doc)

	# Update channel filter row with latest sync info
	channel_row.db_set("last_sync_time", datetime.now(), update_modified=False)
	if latest_message_time:
		channel_row.db_set(
			"last_synced_message_time", latest_message_time, update_modified=False
		)

	return {"fetched": fetched, "appended": appended}


def _fire_trigger_lite(doc):
	"""
	Explicitly run trigger_lite's dispatch for `doc`. Used when content was
	added via db_set (which emits no doc event, so trigger_lite's wildcard
	doc_events hook never sees it). Soft dependency: a no-op if trigger_lite
	isn't installed, and it must never break the Teams sync.
	"""
	try:
		from trigger_lite.trigger_lite.events import handle_doc_event
	except Exception:
		return
	try:
		handle_doc_event(doc, "after_insert")
	except Exception:
		frappe.log_error(
			title="m365teams: trigger_lite dispatch failed",
			message=frappe.get_traceback(),
		)


# Default recency window for auto-discovery. Override with
# site_config.json -> {"m365teams_discover_days": <N>}.
# Graph's /me/chats already caps at the 50 most-recently-active chats, so
# this is a SECOND bound that drops anything you simply haven't talked to
# in a while -- keeps the filter from quietly growing forever.
AUTO_DISCOVER_WINDOW_DAYS = 30


def _discover_recent_chats(account, access_token):
	"""
	Add any chat in /me/chats whose lastUpdatedDateTime is within the
	recency window to account.channel_filter with sync_enabled=1.
	Existing entries (matched by channel_id) are skipped.

	Returns (added, considered).
	"""
	window_days = int(
		frappe.conf.get("m365teams_discover_days") or AUTO_DISCOVER_WINDOW_DAYS
	)
	cutoff = frappe.utils.get_datetime(
		frappe.utils.add_to_date(None, days=-window_days)
	)

	chats = get_user_chats(access_token) or []
	existing_ids = {
		row.channel_id for row in (account.channel_filter or []) if row.channel_id
	}

	added = 0
	for chat in chats:
		chat_id = chat.get("id")
		if not chat_id or chat_id in existing_ids:
			continue
		# Graph quirk: for 1:1 chats, lastUpdatedDateTime only changes on
		# metadata edits (members/topic) and goes stale even with active
		# messaging. lastMessagePreview.createdDateTime reflects the real
		# last-message time -- use it when present, fall back otherwise.
		preview = (chat.get("lastMessagePreview") or {}).get("createdDateTime")
		recency = _parse_teams_datetime(preview) or _parse_teams_datetime(
			chat.get("lastUpdatedDateTime")
		)
		if recency:
			# Strip tz for naive comparison against the site-tz-naive cutoff;
			# a 30-day window makes any tz drift irrelevant.
			if recency.replace(tzinfo=None) < cutoff:
				continue

		topic = chat.get("topic", "")
		members = chat.get("members") or []
		if topic:
			display_name = topic
		elif members:
			names = [m.get("displayName", "") for m in members if m.get("displayName")]
			display_name = ", ".join(names[:4])
			if len(names) > 4:
				display_name += f" +{len(names) - 4}"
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
		existing_ids.add(chat_id)
		added += 1

	if added > 0:
		account.save(ignore_permissions=True)
	return added, len(chats)


def get_or_create_daily_log(account, team_id, team_name, channel_id, channel_name, log_date):
	"""
	Get existing daily log or create a new one.
	Uses channel_id + log_date as the uniqueness key.

	Args:
		account: M365 Teams Account doc
		team_id, team_name: Team identifiers
		channel_id, channel_name: Channel identifiers
		log_date: date object

	Returns:
		tuple: (M365 Teams Channel Log doc, created: bool)
	"""
	existing = frappe.db.exists(
		"M365 Teams Channel Log",
		{
			"channel_id": channel_id,
			"log_date": log_date,
		},
	)

	if existing:
		return frappe.get_doc("M365 Teams Channel Log", existing), False

	# Create new daily log
	log_doc = frappe.get_doc(
		{
			"doctype": "M365 Teams Channel Log",
			"teams_account": account.name,
			"team_name": team_name,
			"team_id": team_id,
			"channel_name": channel_name,
			"channel_id": channel_id,
			"log_date": log_date,
			"content": "",
			"message_count": 0,
		}
	)
	log_doc.insert(ignore_permissions=True)
	return log_doc, True


def append_messages_to_log(log_doc, messages):
	"""
	Append formatted messages to the daily log's content field.
	Messages are formatted as HTML blocks and concatenated.

	Deduplication: checks data-message-id attributes already in content
	to avoid appending the same message twice.

	Args:
		log_doc: M365 Teams Channel Log doc
		messages: list of Graph API chatMessage objects

	Returns:
		int: number of messages actually appended
	"""
	existing_content = log_doc.content or ""
	appended_count = 0
	new_html_parts = []

	for msg in messages:
		message_id = msg.get("id", "")

		# Deduplication: skip if message ID already in content
		if message_id and f'data-message-id="{message_id}"' in existing_content:
			continue

		html_block = format_message_html(msg)
		if html_block:
			new_html_parts.append(html_block)
			appended_count += 1

	if new_html_parts:
		new_content = "\n".join(new_html_parts)
		if existing_content:
			updated_content = existing_content + "\n" + new_content
		else:
			updated_content = new_content

		log_doc.db_set("content", updated_content, update_modified=True)
		log_doc.db_set(
			"message_count",
			(log_doc.message_count or 0) + appended_count,
			update_modified=False,
		)

		# Update first/last message times
		first_msg_time = _parse_teams_datetime(messages[0].get("createdDateTime"))
		last_msg_time = _parse_teams_datetime(messages[-1].get("createdDateTime"))

		if first_msg_time and (
			not log_doc.first_message_time
			or first_msg_time < frappe.utils.get_datetime(log_doc.first_message_time)
		):
			log_doc.db_set("first_message_time", first_msg_time, update_modified=False)

		if last_msg_time:
			log_doc.db_set("last_message_time", last_msg_time, update_modified=False)

	return appended_count


def format_message_html(message):
	"""
	Format a single Teams chatMessage as an HTML block for the transcript.

	Args:
		message: Graph API chatMessage object

	Returns:
		str: HTML block string
	"""
	message_id = message.get("id") or ""
	created_dt_str = message.get("createdDateTime") or ""

	# Parse sender info
	from_data = message.get("from") or {}
	user_data = from_data.get("user") or {}
	display_name = user_data.get("displayName") or "Unknown User"

	# Format timestamp for display
	created_dt = _parse_teams_datetime(created_dt_str)
	formatted_time = created_dt.strftime("%H:%M:%S") if created_dt else ""

	# Get message body
	body = message.get("body") or {}
	body_content = body.get("content") or ""
	content_type = body.get("contentType") or "html"

	# If content is text (not HTML), wrap in <pre>
	if content_type.lower() == "text":
		body_content = f"<pre>{body_content}</pre>"

	# Handle attachments (mention them, link if possible)
	attachments = message.get("attachments") or []
	attachment_html = ""
	if attachments:
		attachment_items = []
		for att in attachments:
			att_name = att.get("name") or "Attachment"
			att_url = att.get("contentUrl") or ""
			if att_url:
				attachment_items.append(
					f'<a href="{att_url}" target="_blank">{att_name}</a>'
				)
			else:
				attachment_items.append(att_name)
		attachment_html = (
			'<div class="message-attachments"><em>Attachments: '
			+ ", ".join(attachment_items)
			+ "</em></div>"
		)

	html = (
		f'<div class="teams-message" data-message-id="{message_id}" '
		f'data-timestamp="{created_dt_str}">\n'
		f'  <div class="message-header">\n'
		f"    <strong>{display_name}</strong>\n"
		f'    <span class="timestamp">{formatted_time}</span>\n'
		f"  </div>\n"
		f'  <div class="message-body">\n'
		f"    {body_content}\n"
		f"  </div>\n"
		f"  {attachment_html}\n"
		f"</div>\n"
		f"<hr/>"
	)

	return html


def _parse_teams_datetime(datetime_string):
	"""
	Parse Teams datetime string (ISO 8601 with Z timezone) to naive datetime.

	Args:
		datetime_string: ISO 8601 datetime string

	Returns:
		datetime or None
	"""
	if not datetime_string:
		return None
	try:
		dt = dateutil_parser.parse(datetime_string)
		return dt.replace(tzinfo=None)
	except Exception:
		return None


def _create_sync_log(account, sync_type="Scheduled Sync"):
	"""Create a new sync log entry."""
	log = frappe.get_doc(
		{
			"doctype": "M365 Teams Sync Log",
			"teams_account": account.name,
			"sync_type": sync_type,
			"status": "In Progress",
			"start_time": datetime.now(),
		}
	)
	log.insert(ignore_permissions=True)
	frappe.db.commit()
	return log


def _update_sync_log(log, status, **kwargs):
	"""Update sync log with results."""
	if isinstance(log, str):
		log = frappe.get_doc("M365 Teams Sync Log", log)

	log.status = status
	log.end_time = datetime.now()

	if log.start_time and log.end_time:
		start = frappe.utils.get_datetime(log.start_time)
		end = frappe.utils.get_datetime(log.end_time)
		log.duration = (end - start).total_seconds()

	for key, value in kwargs.items():
		if hasattr(log, key):
			setattr(log, key, value)

	log.save(ignore_permissions=True)
	frappe.db.commit()
