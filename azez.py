import subprocess
import json
import os
import datetime
from rich import print
from rich.panel import Panel

LOG_DIR = "logs"
os.makedirs(LOG_DIR, exist_ok=True)


# ----------------------------
# LOGGING
# ----------------------------
def log(data, name):
	ts = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
	path = os.path.join(LOG_DIR, f"{name}_{ts}.json")

	with open(path, "w", encoding="utf-8") as f:
		json.dump(data, f, indent=2)

	print(f"[yellow][LOG][/yellow] {path}")


# ----------------------------
# GRAPH CALL
# ----------------------------
def graph(endpoint):
	cmd = f'az rest --method GET --uri "https://graph.microsoft.com/v1.0/{endpoint}"'

	r = subprocess.run(cmd, capture_output=True, text=True, shell=True)

	if r.returncode != 0:
		print(f"[red][!] Error:[/red]\n{r.stderr}")
		return None

	try:
		return json.loads(r.stdout)
	except:
		print("[red][!] JSON parse error[/red]")
		return None


def extract(data):
	if not data:
		return []
	return data.get("value", [])


# ----------------------------
# SUMMARY
# ----------------------------
def summary(label, items):
	print(f"[green][+] {len(items)} objects returned → {label}[/green]")


# ----------------------------
# USER RESOLUTION
# ----------------------------
def resolve_user(upn):
	data = graph(f"users?$filter=userPrincipalName eq '{upn}'")
	items = extract(data)

	if not items:
		print("[red][!] User not found[/red]")
		return None

	return items[0]["id"]


# ----------------------------
# GROUP NAME RESOLUTION
# ----------------------------
def resolve_group(name):
	data = graph(f"groups?$filter=displayName eq '{name}'")
	items = extract(data)

	if not items:
		print("[red][!] Group not found[/red]")
		return None

	return items[0]["id"]


# ----------------------------
# USERS
# ----------------------------
def users_all():
	print(Panel.fit("All users in tenant"))
	data = graph("users")
	items = extract(data)

	summary("users", items)
	log(items, "users")


def me():
	print(Panel.fit("Current authenticated user"))
	data = graph("me")

	if data:
		summary("me", [data])
		log([data], "me")


# ----------------------------
# GROUPS
# ----------------------------
def groups():
	print(Panel.fit("All groups"))
	data = graph("groups")
	items = extract(data)

	summary("groups", items)
	log(items, "groups")


def group_members():
	name = input("Group name: ")

	gid = resolve_group(name)
	if not gid:
		return

	data = graph(f"groups/{gid}/members")
	items = extract(data)

	summary(f"group:{name}", items)
	log(items, f"group_members_{name}")


# ----------------------------
# USER GROUPS
# ----------------------------
def user_groups():
	print(Panel.fit("Groups of a user (by email)"))

	upn = input("User email: ")

	uid = resolve_user(upn)
	if not uid:
		return

	data = graph(f"users/{uid}/memberOf")
	items = extract(data)

	groups = [
		x for x in items
		if x.get("@odata.type") == "#microsoft.graph.group"
	]

	summary(f"user_groups:{upn}", groups)
	log(groups, f"user_groups_{upn}")


# ----------------------------
# USER ROLES
# ----------------------------
def user_roles():
	print(Panel.fit("Roles of a user (by email)"))

	upn = input("User email: ")

	uid = resolve_user(upn)
	if not uid:
		return

	data = graph(f"users/{uid}/transitiveMemberOf")
	items = extract(data)

	roles = [
		x for x in items
		if x.get("@odata.type") == "#microsoft.graph.directoryRole"
	]

	summary(f"user_roles:{upn}", roles)
	log(roles, f"user_roles_{upn}")


# ----------------------------
# ROLES
# ----------------------------
def roles():
	print(Panel.fit("Directory roles"))
	data = graph("directoryRoles")
	items = extract(data)

	summary("roles", items)
	log(items, "roles")


def role_members():
	name = input("Role name: ")

	data = graph(f"directoryRoles?$filter=displayName eq '{name}'")
	items = extract(data)

	if not items:
		print("[red][!] Role not found[/red]")
		return

	rid = items[0]["id"]

	data = graph(f"directoryRoles/{rid}/members")
	members = extract(data)

	summary(f"role:{name}", members)
	log(members, f"role_members_{name}")


# ----------------------------
# APPS
# ----------------------------
def applications():
	print(Panel.fit("Applications (OAuth attack surface)"))
	data = graph("applications")
	items = extract(data)

	summary("applications", items)
	log(items, "applications")


def service_principals():
	print(Panel.fit("Enterprise apps"))
	data = graph("servicePrincipals")
	items = extract(data)

	summary("servicePrincipals", items)
	log(items, "service_principals")


def app_roles():
	sp = input("Service Principal name: ")

	data = graph(f"servicePrincipals?$filter=displayName eq '{sp}'")
	items = extract(data)

	if not items:
		print("[red][!] Service principal not found[/red]")
		return

	spid = items[0]["id"]

	data = graph(f"servicePrincipals/{spid}/appRoleAssignments")
	items = extract(data)

	summary(f"appRoles:{sp}", items)
	log(items, f"app_roles_{sp}")


# ----------------------------
# TENANT INFO
# ----------------------------
def organization():
	print(Panel.fit("Tenant organization"))
	data = graph("organization")
	items = extract(data)

	summary("organization", items)
	log(items, "organization")


def domains():
	print(Panel.fit("Domains"))
	data = graph("domains")
	items = extract(data)

	summary("domains", items)
	log(items, "domains")


# ----------------------------
# MAIL / FILES
# ----------------------------
def mail():
	print(Panel.fit("Mailbox folders"))
	data = graph("me/mailFolders")
	items = extract(data)

	summary("mail", items)
	log(items, "mail")


def drive():
	print(Panel.fit("OneDrive files"))
	data = graph("me/drive/root/children")
	items = extract(data)

	summary("drive", items)
	log(items, "drive")


def sites():
	print(Panel.fit("SharePoint sites"))
	data = graph("sites")
	items = extract(data)

	summary("sites", items)
	log(items, "sites")


# ----------------------------
# DEVICES
# ----------------------------
def devices():
	print(Panel.fit("Devices"))
	data = graph("devices")
	items = extract(data)

	summary("devices", items)
	log(items, "devices")


# ----------------------------
# SIGNINS
# ----------------------------
def signins():
	print(Panel.fit("Sign-in logs"))
	data = graph("auditLogs/signIns")
	items = extract(data)

	summary("signins", items)
	log(items, "signins")


# ----------------------------
# MENU
# ----------------------------
def menu():
	while True:
		print(Panel.fit("""
M365 GRAPH RECON TOOL

1  Users
2  Me
3  Groups
4  Group members

5  User groups (by email)
6  User roles (by email)

7  Directory roles
8  Role members

9  Applications
10 Service principals
11 App role assignments

12 Organization
13 Domains

14 Mail folders
15 OneDrive
16 SharePoint sites

17 Devices
18 Sign-in logs

q  Quit
"""))

		c = input("Select > ").strip()

		if c == "1":
			users_all()
		elif c == "2":
			me()
		elif c == "3":
			groups()
		elif c == "4":
			group_members()
		elif c == "5":
			user_groups()
		elif c == "6":
			user_roles()
		elif c == "7":
			roles()
		elif c == "8":
			role_members()
		elif c == "9":
			applications()
		elif c == "10":
			service_principals()
		elif c == "11":
			app_roles()
		elif c == "12":
			organization()
		elif c == "13":
			domains()
		elif c == "14":
			mail()
		elif c == "15":
			drive()
		elif c == "16":
			sites()
		elif c == "17":
			devices()
		elif c == "18":
			signins()
		elif c.lower() == "q":
			break


if __name__ == "__main__":
	menu()
