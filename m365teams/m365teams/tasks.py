# Copyright (c) 2026, TierneyMorris and contributors
# For license information, please see license.txt

"""
Scheduled tasks for M365 Teams Integration
"""

import frappe
from m365teams.m365teams.sync import sync_teams_account
from m365teams.m365teams.auth import refresh_token, test_connection


def sync_all_teams_accounts():
	"""
	Sync all enabled M365 Teams accounts.
	Scheduled to run every 5 minutes.
	"""
	print("M365 Teams: Starting scheduled sync for all enabled accounts")

	accounts = frappe.get_all(
		"M365 Teams Account",
		filters={"enabled": 1},
		fields=["name", "account_name", "user_email"],
	)

	if not accounts:
		print("M365 Teams: No enabled accounts found")
		return

	print(f"M365 Teams: Found {len(accounts)} enabled account(s)")

	success_count = 0
	failed_count = 0

	for account in accounts:
		try:
			print(f"M365 Teams: Syncing {account.account_name} ({account.user_email})")
			result = sync_teams_account(account.name)

			if result.get("success"):
				success_count += 1
				print(
					f"M365 Teams: Successfully synced {account.account_name} - "
					f"Fetched: {result.get('fetched', 0)}, "
					f"Appended: {result.get('appended', 0)}, "
					f"Channels: {result.get('channels_synced', 0)}"
				)
			else:
				failed_count += 1
				print(
					f"M365 Teams: Failed to sync {account.account_name} - "
					f"Error: {result.get('message')}"
				)
		except Exception as e:
			failed_count += 1
			print(f"M365 Teams: Exception syncing {account.account_name}: {str(e)}")
			frappe.log_error(
				title="M365 Teams Sync Failed",
				message=(
					f"Account: {account.account_name}\n"
					f"Email: {account.user_email}\n\n"
					f"Error: {str(e)}"
				),
			)

	print(
		f"M365 Teams: Scheduled sync completed - "
		f"Success: {success_count}, Failed: {failed_count}"
	)


def refresh_all_tokens():
	"""
	Refresh tokens for all enabled service principals.
	Scheduled to run hourly.
	"""
	print("M365 Teams: Starting token refresh for all service principals")

	service_principals = frappe.get_all(
		"M365 Teams Service Principal Settings",
		filters={"enabled": 1},
		fields=["name", "service_principal_name"],
	)

	if not service_principals:
		print("M365 Teams: No enabled service principals found")
		return

	print(f"M365 Teams: Found {len(service_principals)} enabled service principal(s)")

	success_count = 0
	failed_count = 0

	for sp in service_principals:
		try:
			print(f"M365 Teams: Refreshing token for {sp.service_principal_name}")
			success = refresh_token(sp.name)

			if success:
				success_count += 1
				print(f"M365 Teams: Successfully refreshed token for {sp.service_principal_name}")
			else:
				failed_count += 1
				print(f"M365 Teams: Failed to refresh token for {sp.service_principal_name}")
		except Exception as e:
			failed_count += 1
			print(f"M365 Teams: Exception refreshing token for {sp.service_principal_name}: {str(e)}")
			frappe.log_error(
				title="M365 Teams Token Refresh Failed",
				message=f"Service Principal: {sp.service_principal_name}\n\nError: {str(e)}",
			)

	print(
		f"M365 Teams: Token refresh completed - "
		f"Success: {success_count}, Failed: {failed_count}"
	)


def cleanup_old_sync_logs():
	"""
	Cleanup old sync logs (older than 30 days).
	Scheduled to run daily.
	"""
	print("M365 Teams: Starting cleanup of old sync logs")

	from frappe.utils import add_days, now_datetime

	cutoff_date = add_days(now_datetime(), -30)

	old_logs = frappe.get_all(
		"M365 Teams Sync Log",
		filters={"creation": ["<", cutoff_date]},
		pluck="name",
	)

	if not old_logs:
		print("M365 Teams: No old logs to cleanup")
		return

	print(f"M365 Teams: Deleting {len(old_logs)} old log(s)")

	for log_name in old_logs:
		try:
			frappe.delete_doc("M365 Teams Sync Log", log_name, ignore_permissions=True)
		except Exception as e:
			print(f"M365 Teams: Failed to delete log {log_name}: {str(e)}")

	frappe.db.commit()

	print("M365 Teams: Cleanup completed")


def validate_service_principals():
	"""
	Validate all enabled service principal credentials.
	Scheduled to run daily.
	"""
	print("M365 Teams: Starting service principal validation")

	service_principals = frappe.get_all(
		"M365 Teams Service Principal Settings",
		filters={"enabled": 1},
		fields=["name", "service_principal_name"],
	)

	if not service_principals:
		print("M365 Teams: No enabled service principals to validate")
		return

	print(f"M365 Teams: Validating {len(service_principals)} service principal(s)")

	valid_count = 0
	invalid_count = 0

	for sp in service_principals:
		try:
			print(f"M365 Teams: Validating {sp.service_principal_name}")
			result = test_connection(sp.name)

			if result.get("success"):
				valid_count += 1
				print(f"M365 Teams: {sp.service_principal_name} is valid")
			else:
				invalid_count += 1
				print(
					f"M365 Teams: {sp.service_principal_name} validation failed - "
					f"Error: {result.get('message')}"
				)
				frappe.log_error(
					title="M365 Teams Service Principal Invalid",
					message=f"Service Principal: {sp.service_principal_name}\n\nError: {result.get('message')}",
				)
		except Exception as e:
			invalid_count += 1
			print(f"M365 Teams: Exception validating {sp.service_principal_name}: {str(e)}")
			frappe.log_error(
				title="M365 Teams SP Validation Failed",
				message=f"Service Principal: {sp.service_principal_name}\n\nError: {str(e)}",
			)

	print(
		f"M365 Teams: Validation completed - "
		f"Valid: {valid_count}, Invalid: {invalid_count}"
	)
