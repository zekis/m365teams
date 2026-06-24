# Copyright (c) 2026, TierneyMorris and contributors
# For license information, please see license.txt

"""
Microsoft Graph API integration for Teams
Handles all Graph API requests for M365 Teams Integration
"""

import requests
import frappe
from frappe import _
import time


def make_graph_request(endpoint, access_token, method="GET", data=None, params=None):
	"""
	Generic Graph API request handler.
	Handles rate limiting, error handling, and pagination support.

	Args:
		endpoint: Graph API endpoint (full URL or path)
		access_token: Access token for authentication
		method: HTTP method (GET, POST, PATCH, etc.)
		data: Request body data (for POST/PATCH)
		params: Query parameters

	Returns:
		dict: Response data
	"""
	if not endpoint.startswith("http"):
		endpoint = f"https://graph.microsoft.com/v1.0{endpoint}"

	headers = {
		"Authorization": f"Bearer {access_token}",
		"Content-Type": "application/json",
	}

	try:
		response = requests.request(
			method=method,
			url=endpoint,
			headers=headers,
			json=data,
			params=params,
			timeout=30,
		)

		# Handle rate limiting (429)
		if response.status_code == 429:
			retry_after = int(response.headers.get("Retry-After", 60))
			frappe.log_error(
				title="M365 Teams Graph API Rate Limited",
				message=f"Rate limited. Retry after {retry_after} seconds. Endpoint: {endpoint}",
			)
			time.sleep(retry_after)
			return make_graph_request(endpoint, access_token, method, data, params)

		# Handle errors
		if response.status_code >= 400:
			error_data = response.json() if response.content else {}
			error_msg = error_data.get("error", {}).get("message", response.text)
			frappe.log_error(
				title=f"M365 Teams Graph API Error: {response.status_code}",
				message=f"Endpoint: {endpoint}\nError: {error_msg}\nResponse: {response.text}",
			)
			frappe.throw(_("Graph API request failed: {0}").format(error_msg))

		return response.json() if response.content else {}

	except requests.exceptions.RequestException as e:
		frappe.log_error(
			title="M365 Teams Graph API Request Failed",
			message=f"Endpoint: {endpoint}\nError: {str(e)}",
		)
		frappe.throw(_("Graph API request failed: {0}").format(str(e)))


def get_all_pages(initial_response, access_token):
	"""
	Get all pages from a paginated response.

	Args:
		initial_response: Initial response dict
		access_token: Access token

	Returns:
		list: All items from all pages
	"""
	all_items = initial_response.get("value", [])
	next_link = initial_response.get("@odata.nextLink")

	while next_link:
		response = make_graph_request(next_link, access_token)
		all_items.extend(response.get("value", []))
		next_link = response.get("@odata.nextLink")

	return all_items


# === Teams-Specific Endpoints ===


def get_joined_teams(user_email, access_token, max_teams=30):
	"""
	List teams the user is a member of.
	Uses /me/joinedTeams for delegated auth (sorted by relevance),
	falls back to /users/{email}/joinedTeams for app-only auth.

	Args:
		user_email: User's email address (M365 identity)
		access_token: Access token
		max_teams: Maximum number of teams to return (first page only)

	Returns:
		list: Team objects with id, displayName, description
	"""
	# Try /me/joinedTeams first (delegated) — returns by relevance/recency
	# Note: /me/joinedTeams does not support $top or $filter query options
	try:
		endpoint = "/me/joinedTeams"
		response = make_graph_request(endpoint, access_token)
		return response.get("value", [])[:max_teams]
	except Exception:
		# Fall back to app-only endpoint
		endpoint = f"/users/{user_email}/joinedTeams"
		response = make_graph_request(endpoint, access_token)
		return response.get("value", [])[:max_teams]


def get_team_channels(team_id, access_token):
	"""
	List channels in a team (first page only).
	GET /teams/{team-id}/channels
	Requires: Channel.ReadBasic.All (application permission)

	Args:
		team_id: Team GUID
		access_token: Access token

	Returns:
		list: Channel objects with id, displayName, description, membershipType
	"""
	endpoint = f"/teams/{team_id}/channels"
	response = make_graph_request(endpoint, access_token)
	return response.get("value", [])


def get_user_chats(access_token):
	"""
	List recent chats for the authenticated user (1:1 and group chats).
	GET /me/chats
	Requires: Chat.Read (delegated permission)

	Returns first page of 50 chats sorted by most recent activity.

	Args:
		access_token: Delegated access token

	Returns:
		list: Chat objects with id, topic, chatType, members
	"""
	endpoint = "/me/chats"
	params = {
		"$expand": "members,lastMessagePreview",
		"$top": 50,
	}
	response = make_graph_request(endpoint, access_token, params=params)
	return response.get("value", [])


def get_chat_messages(chat_id, access_token, since_datetime=None, top=50):
	"""
	List messages in a chat.
	GET /me/chats/{chat-id}/messages
	Requires: Chat.Read (delegated permission)

	Note: This endpoint does NOT support $filter. Messages are returned newest-first.
	We paginate until we find messages older than since_datetime, then stop.

	Args:
		chat_id: Chat ID
		access_token: Delegated access token
		since_datetime: ISO 8601 datetime string - only get messages after this time
		top: Max messages per page (API max is 50)

	Returns:
		list: chatMessage objects (filtered to only those after since_datetime)
	"""
	from dateutil import parser as dateutil_parser

	endpoint = f"/me/chats/{chat_id}/messages"
	params = {"$top": min(top, 50)}

	since_dt = None
	if since_datetime:
		try:
			since_dt = dateutil_parser.parse(since_datetime).replace(tzinfo=None)
		except Exception:
			pass

	response = make_graph_request(endpoint, access_token, params=params)
	all_messages = response.get("value", [])
	next_link = response.get("@odata.nextLink")

	# If no since filter, just return first page
	if not since_dt:
		return all_messages

	# Paginate until we hit messages older than since_datetime
	while next_link:
		if all_messages:
			last_msg_time_str = all_messages[-1].get("createdDateTime", "")
			if last_msg_time_str:
				try:
					last_msg_dt = dateutil_parser.parse(last_msg_time_str).replace(tzinfo=None)
					if last_msg_dt < since_dt:
						break
				except Exception:
					pass

		response = make_graph_request(next_link, access_token)
		all_messages.extend(response.get("value", []))
		next_link = response.get("@odata.nextLink")

	# Filter client-side: only messages after since_datetime
	filtered = []
	for msg in all_messages:
		created_str = msg.get("createdDateTime", "")
		if created_str:
			try:
				created_dt = dateutil_parser.parse(created_str).replace(tzinfo=None)
				if created_dt > since_dt:
					filtered.append(msg)
			except Exception:
				filtered.append(msg)
		else:
			filtered.append(msg)

	return filtered


def send_chat_message(chat_id, content, access_token):
	"""
	Send a message to a chat.
	POST /me/chats/{chat-id}/messages
	Requires: ChatMessage.Send (delegated permission)

	Args:
		chat_id: Chat ID to send message to
		content: HTML content of the message
		access_token: Delegated access token

	Returns:
		dict: chatMessage object with id, createdDateTime, etc.
	"""
	endpoint = f"/me/chats/{chat_id}/messages"
	data = {
		"body": {
			"contentType": "html",
			"content": content,
		}
	}
	return make_graph_request(endpoint, access_token, method="POST", data=data)


def create_one_on_one_chat(sender_email, recipient_email, access_token):
	"""
	Create (or find existing) 1:1 chat between two users.
	POST /chats
	Requires: Chat.ReadWrite (delegated permission)

	If a 1:1 chat already exists between these users, the Graph API
	returns the existing chat rather than creating a duplicate.

	Args:
		sender_email: M365 email of the sender (the authenticated user)
		recipient_email: M365 email of the recipient
		access_token: Delegated access token

	Returns:
		dict: chat object with id, chatType, etc.
	"""
	endpoint = "/chats"
	data = {
		"chatType": "oneOnOne",
		"members": [
			{
				"@odata.type": "#microsoft.graph.aadUserConversationMember",
				"roles": ["owner"],
				"user@odata.bind": f"https://graph.microsoft.com/v1.0/users('{sender_email}')",
			},
			{
				"@odata.type": "#microsoft.graph.aadUserConversationMember",
				"roles": ["owner"],
				"user@odata.bind": f"https://graph.microsoft.com/v1.0/users('{recipient_email}')",
			},
		],
	}
	return make_graph_request(endpoint, access_token, method="POST", data=data)


def get_channel_messages(team_id, channel_id, access_token, since_datetime=None, top=50):
	"""
	List top-level messages in a channel.
	GET /teams/{team-id}/channels/{channel-id}/messages
	Requires: ChannelMessage.Read.All (application permission)

	Note: This endpoint does NOT support $filter. Messages are returned newest-first.
	We paginate until we find messages older than since_datetime, then stop.

	Args:
		team_id: Team GUID
		channel_id: Channel ID (e.g., 19:xxx@thread.tacv2)
		access_token: Bearer token
		since_datetime: ISO 8601 datetime string - only get messages after this time
		top: Max messages per page (API max is 50)

	Returns:
		list: chatMessage objects (filtered to only those after since_datetime)
	"""
	from dateutil import parser as dateutil_parser

	endpoint = f"/teams/{team_id}/channels/{channel_id}/messages"
	params = {"$top": min(top, 50)}

	since_dt = None
	if since_datetime:
		try:
			since_dt = dateutil_parser.parse(since_datetime).replace(tzinfo=None)
		except Exception:
			pass

	response = make_graph_request(endpoint, access_token, params=params)
	all_messages = response.get("value", [])
	next_link = response.get("@odata.nextLink")

	# If no since filter, just return first page
	if not since_dt:
		return all_messages

	# Paginate until we hit messages older than since_datetime
	while next_link:
		# Check if the last message on current page is already older than cutoff
		if all_messages:
			last_msg_time_str = all_messages[-1].get("createdDateTime", "")
			if last_msg_time_str:
				try:
					last_msg_dt = dateutil_parser.parse(last_msg_time_str).replace(tzinfo=None)
					if last_msg_dt < since_dt:
						break
				except Exception:
					pass

		response = make_graph_request(next_link, access_token)
		all_messages.extend(response.get("value", []))
		next_link = response.get("@odata.nextLink")

	# Filter client-side: only messages after since_datetime
	filtered = []
	for msg in all_messages:
		created_str = msg.get("createdDateTime", "")
		if created_str:
			try:
				created_dt = dateutil_parser.parse(created_str).replace(tzinfo=None)
				if created_dt > since_dt:
					filtered.append(msg)
			except Exception:
				filtered.append(msg)
		else:
			filtered.append(msg)

	return filtered
