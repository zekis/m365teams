# Copyright (c) 2026, TierneyMorris and contributors
# For license information, please see license.txt

"""
Authentication module for M365 Teams Integration
Handles both service principal (app-only) and delegated (user) OAuth flows
"""

import json
import frappe
from frappe import _
from frappe.utils.password import encrypt, decrypt
from datetime import datetime, timedelta
import msal


# Delegated scopes for Teams access
DELEGATED_SCOPES = [
	"User.Read",
	"Team.ReadBasic.All",
	"Channel.ReadBasic.All",
	"ChannelMessage.Read.All",
	"Chat.Read",
	"Chat.ReadWrite",
	"ChatMessage.Send",
]


# ============================================================
# Service Principal (App-Only) Auth
# ============================================================


def get_msal_app(service_principal_name):
	"""
	Initialize MSAL ConfidentialClientApplication for specified tenant.
	Used for service principal (app-only) auth.

	Args:
		service_principal_name: Name of the M365 Teams Service Principal Settings

	Returns:
		msal.ConfidentialClientApplication instance
	"""
	sp_settings = frappe.get_doc("M365 Teams Service Principal Settings", service_principal_name)

	if not sp_settings.enabled:
		frappe.throw(_("Service Principal {0} is not enabled").format(service_principal_name))

	app = msal.ConfidentialClientApplication(
		client_id=sp_settings.client_id,
		client_credential=sp_settings.get_password("client_secret"),
		authority=sp_settings.authority_url,
		token_cache=_get_token_cache(sp_settings),
	)

	return app


def get_access_token(service_principal_name, force_refresh=False):
	"""
	Get app-only access token for specified service principal.
	Uses cached token if available and not expired, otherwise acquires new token.

	Args:
		service_principal_name: Name of the M365 Teams Service Principal Settings
		force_refresh: Force token refresh even if cached token is valid

	Returns:
		str: Access token
	"""
	sp_settings = frappe.get_doc("M365 Teams Service Principal Settings", service_principal_name)

	# Check if we have a valid cached token
	if not force_refresh and sp_settings.token_expires_at:
		expires_at = frappe.utils.get_datetime(sp_settings.token_expires_at)
		if datetime.now() < (expires_at - timedelta(minutes=5)):
			cache = _get_token_cache(sp_settings)
			accounts = cache.find(msal.TokenCache.CredentialType.ACCESS_TOKEN)
			if accounts:
				return accounts[0]["secret"]

	app = get_msal_app(service_principal_name)
	scopes = sp_settings.scopes.split("\n") if "\n" in sp_settings.scopes else [sp_settings.scopes]

	result = app.acquire_token_for_client(scopes=scopes)

	if "access_token" in result:
		_save_token_cache(sp_settings, app.token_cache)

		expires_in = result.get("expires_in", 3600)
		expires_at = datetime.now() + timedelta(seconds=expires_in)

		sp_settings.db_set("last_token_refresh", datetime.now(), update_modified=False)
		sp_settings.db_set("token_expires_at", expires_at, update_modified=False)
		frappe.db.commit()

		return result["access_token"]
	else:
		error_msg = result.get("error_description", result.get("error", "Unknown error"))
		frappe.log_error(
			title=f"M365 Teams Token Acquisition Failed: {service_principal_name}",
			message=f"Error: {error_msg}\nFull response: {json.dumps(result, indent=2)}",
		)
		frappe.throw(_("Failed to acquire access token: {0}").format(error_msg))


def refresh_token(service_principal_name):
	"""Refresh app-only access token for specified service principal."""
	try:
		get_access_token(service_principal_name, force_refresh=True)
		return True
	except Exception as e:
		frappe.log_error(
			title=f"M365 Teams Token Refresh Failed: {service_principal_name}",
			message=str(e),
		)
		return False


def test_connection(service_principal_name):
	"""Test service principal connection by attempting to acquire token."""
	try:
		get_access_token(service_principal_name, force_refresh=True)
		sp_settings = frappe.get_doc("M365 Teams Service Principal Settings", service_principal_name)

		return {
			"success": True,
			"message": _("Connection successful! Token acquired."),
			"token_expires_at": sp_settings.token_expires_at,
		}
	except Exception as e:
		return {
			"success": False,
			"message": str(e),
			"token_expires_at": None,
		}


# ============================================================
# Delegated (User) OAuth Flow
# ============================================================


def get_delegated_msal_app(service_principal_name, token_cache=None):
	"""
	Initialize MSAL PublicClientApplication for delegated auth.
	Device code flow requires a public client (no client secret).

	Args:
		service_principal_name: Name of the M365 Teams Service Principal Settings
		token_cache: Optional pre-loaded token cache

	Returns:
		msal.PublicClientApplication instance
	"""
	sp_settings = frappe.get_doc("M365 Teams Service Principal Settings", service_principal_name)

	if not sp_settings.enabled:
		frappe.throw(_("Service Principal {0} is not enabled").format(service_principal_name))

	cache = token_cache or msal.SerializableTokenCache()

	app = msal.PublicClientApplication(
		client_id=sp_settings.client_id,
		authority=sp_settings.authority_url,
		token_cache=cache,
	)

	return app


def initiate_device_code_flow(account_name):
	"""
	Start the device code flow for delegated auth.
	Returns a user_code and verification_uri for the user to complete sign-in
	at microsoft.com/devicelogin.

	Args:
		account_name: Name of M365 Teams Account

	Returns:
		dict with user_code, verification_uri, expires_in, message
	"""
	account = frappe.get_doc("M365 Teams Account", account_name)

	app = get_delegated_msal_app(account.service_principal)

	flow = app.initiate_device_flow(scopes=DELEGATED_SCOPES)

	if "user_code" not in flow:
		error_msg = flow.get("error_description", flow.get("error", "Failed to initiate device flow"))
		frappe.throw(_("Device code flow failed: {0}").format(error_msg))

	# Store flow dict in cache for polling (expires when device code expires)
	expires_in = flow.get("expires_in", 900)
	frappe.cache.set_value(
		f"m365teams_device_flow:{account_name}",
		json.dumps(flow),
		expires_in_sec=expires_in,
	)

	return {
		"user_code": flow["user_code"],
		"verification_uri": flow.get("verification_uri", "https://microsoft.com/devicelogin"),
		"expires_in": expires_in,
		"message": flow.get("message", ""),
	}


def poll_device_code_auth(account_name):
	"""
	Poll to check if the user has completed the device code sign-in.
	Makes a single token request attempt and returns the status.

	Args:
		account_name: Name of M365 Teams Account

	Returns:
		dict with status (pending/authorized/expired/error) and message
	"""
	account = frappe.get_doc("M365 Teams Account", account_name)

	flow_json = frappe.cache.get_value(f"m365teams_device_flow:{account_name}")
	if not flow_json:
		return {"status": "expired", "message": "Device code flow expired. Please start again."}

	flow = json.loads(flow_json)

	# Set interval to 0 so acquire_token_by_device_flow doesn't sleep
	flow["interval"] = 0

	# Create MSAL app with fresh token cache for this user
	cache = msal.SerializableTokenCache()
	app = get_delegated_msal_app(account.service_principal, token_cache=cache)

	# Single poll attempt: exit_condition always returns True to break after one try
	result = app.acquire_token_by_device_flow(flow, exit_condition=lambda flow: True)

	if "access_token" in result:
		# Success — store tokens and update account
		_save_user_token_cache(account, cache)

		expires_in = result.get("expires_in", 3600)
		expires_at = datetime.now() + timedelta(seconds=expires_in)

		account.db_set("auth_status", "Authorized", update_modified=False)
		account.db_set("user_token_expires_at", expires_at, update_modified=False)
		frappe.db.commit()

		# Clean up flow from cache
		frappe.cache.delete_value(f"m365teams_device_flow:{account_name}")

		return {"status": "authorized", "message": "Successfully authorized."}

	# Check error type
	error = result.get("error", "")

	if error == "authorization_pending":
		return {"status": "pending", "message": "Waiting for user to complete sign-in..."}

	if error == "slow_down":
		return {"status": "pending", "message": "Waiting for user to complete sign-in..."}

	if error == "expired_token":
		frappe.cache.delete_value(f"m365teams_device_flow:{account_name}")
		return {"status": "expired", "message": "Device code expired. Please start again."}

	# Any other error
	error_desc = result.get("error_description", error or "Unknown error")
	frappe.cache.delete_value(f"m365teams_device_flow:{account_name}")
	return {"status": "error", "message": error_desc}


def get_delegated_access_token(account_name):
	"""
	Get delegated access token for a Teams account.
	Uses the cached user token (with refresh token) for silent acquisition.

	This is the primary token method used by sync.py for ongoing operations.

	Args:
		account_name: Name of M365 Teams Account

	Returns:
		str: Access token
	"""
	account = frappe.get_doc("M365 Teams Account", account_name)

	if account.auth_status == "Not Authorized":
		frappe.throw(
			_("Account {0} has not been authorized. Please complete delegated auth first.").format(
				account_name
			)
		)

	# Load user token cache
	cache = _get_user_token_cache(account)

	app = get_delegated_msal_app(account.service_principal, token_cache=cache)

	# Get accounts from cache
	accounts = app.get_accounts()
	if not accounts:
		account.db_set("auth_status", "Expired", update_modified=False)
		frappe.db.commit()
		frappe.throw(
			_("No cached accounts found for {0}. Please re-authorize.").format(account_name)
		)

	# Try silent token acquisition (uses refresh token automatically)
	result = app.acquire_token_silent(
		scopes=DELEGATED_SCOPES,
		account=accounts[0],
	)

	if result and "access_token" in result:
		# Save updated cache (refresh token may have been rotated)
		_save_user_token_cache(account, cache)

		expires_in = result.get("expires_in", 3600)
		expires_at = datetime.now() + timedelta(seconds=expires_in)

		account.db_set("auth_status", "Authorized", update_modified=False)
		account.db_set("user_token_expires_at", expires_at, update_modified=False)
		frappe.db.commit()

		return result["access_token"]
	else:
		# Silent acquisition failed - user needs to re-authorize
		account.db_set("auth_status", "Expired", update_modified=False)
		frappe.db.commit()

		error_msg = ""
		if result:
			error_msg = result.get("error_description", result.get("error", ""))

		frappe.throw(
			_("Token expired for {0}. Please re-authorize. {1}").format(
				account_name, error_msg
			)
		)


# ============================================================
# Token Cache Helpers
# ============================================================


def _get_token_cache(sp_settings):
	"""Get MSAL token cache from service principal settings (app-only)."""
	cache = msal.SerializableTokenCache()

	if sp_settings.token_cache:
		try:
			decrypted_cache = decrypt(sp_settings.token_cache)
			cache.deserialize(decrypted_cache)
		except Exception as e:
			frappe.log_error(
				title=f"M365 Teams Token Cache Deserialization Failed: {sp_settings.name}",
				message=str(e),
			)

	return cache


def _save_token_cache(sp_settings, token_cache):
	"""Save MSAL token cache to service principal settings (app-only)."""
	if token_cache.has_state_changed:
		try:
			serialized_cache = token_cache.serialize()
			encrypted_cache = encrypt(serialized_cache)
			sp_settings.db_set("token_cache", encrypted_cache, update_modified=False)
		except Exception as e:
			frappe.log_error(
				title=f"M365 Teams Token Cache Serialization Failed: {sp_settings.name}",
				message=str(e),
			)


def _get_user_token_cache(account):
	"""Get MSAL token cache from Teams Account (delegated/user tokens)."""
	cache = msal.SerializableTokenCache()

	if account.user_token_cache:
		try:
			decrypted_cache = decrypt(account.user_token_cache)
			cache.deserialize(decrypted_cache)
		except Exception as e:
			frappe.log_error(
				title=f"M365 Teams User Token Cache Deserialization Failed: {account.name}",
				message=str(e),
			)

	return cache


def _save_user_token_cache(account, token_cache):
	"""Save MSAL token cache to Teams Account (delegated/user tokens)."""
	if token_cache.has_state_changed:
		try:
			serialized_cache = token_cache.serialize()
			encrypted_cache = encrypt(serialized_cache)
			account.db_set("user_token_cache", encrypted_cache, update_modified=False)
		except Exception as e:
			frappe.log_error(
				title=f"M365 Teams User Token Cache Serialization Failed: {account.name}",
				message=str(e),
			)
