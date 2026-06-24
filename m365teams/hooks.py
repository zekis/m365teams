app_name = "m365teams"
app_title = "M365Teams"
app_publisher = "TierneyMorris"
app_description = "M365 Teams Channel Message Integration"
app_email = "support@tierneymorris.com.au"
app_license = "mit"

# DocType JS
doctype_js = {
	"M365 Teams Account": "m365teams/doctype/m365_teams_account/m365_teams_account.js",
	"M365 Teams Draft Message": "m365teams/doctype/m365_teams_draft_message/m365_teams_draft_message.js"
}

# Permissions
has_permission = {
	"M365 Teams Account": "m365teams.m365teams.doctype.m365_teams_account.m365_teams_account.has_permission",
	"M365 Teams Draft Message": "m365teams.m365teams.doctype.m365_teams_draft_message.m365_teams_draft_message.has_permission",
}

# Ignore links on delete
ignore_links_on_delete = ["M365 Teams Sync Log", "M365 Teams Channel Log", "M365 Teams Draft Message"]

# Scheduled Tasks
scheduler_events = {
	"cron": {
		"*/5 * * * *": [
			"m365teams.m365teams.tasks.sync_all_teams_accounts"
		]
	},
	"hourly": [
		"m365teams.m365teams.tasks.refresh_all_tokens"
	],
	"daily": [
		"m365teams.m365teams.tasks.cleanup_old_sync_logs",
		"m365teams.m365teams.tasks.validate_service_principals"
	]
}
