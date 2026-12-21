import asyncio
import configparser
import csv
import json
import os

import requests
from msgraph.generated.models.o_data_errors.o_data_error import ODataError

from graph import Graph

ARROW_BASE_URL = "https://xsp.arrow.com/index.php/api"
SKU_CSV = os.path.join(os.path.dirname(os.path.abspath(__file__)), "msft_guid.csv")
HTTP_TIMEOUT = 30


# ---------------------------------------------------------------- config

def load_config():
    config = configparser.ConfigParser()
    found = config.read(["config.cfg", "config.dev.cfg"])
    if not found:
        raise SystemExit("No config found. Copy config.example.cfg to config.cfg and fill it in.")
    azure = config["azure"]
    arrow = config["arrow"]
    arrow_headers = json.loads(arrow["ArHeaders"])
    options = {
        # Only groups whose name contains this text are checked. Empty = all licensed groups.
        "group_filter": config.get("options", "groupFilter", fallback="").strip(),
        # When true, seat increases are only printed, never sent to Arrow.
        "dry_run": config.getboolean("options", "dryRun", fallback=True),
    }
    return azure, arrow_headers, options


# ---------------------------------------------------------------- Microsoft 365

async def display_access_token(graph: Graph):
    token = await graph.get_app_only_token()
    print(f"App-only token acquired ({len(token)} chars). First 20 chars: {token[:20]}...\n")


async def list_users(graph: Graph):
    users = await graph.get_users()
    for user in users:
        print(f"User: {user.display_name}\n  ID: {user.id}\n  Email: {user.mail}")
    print(f"\nTotal users: {len(users)}\n")


async def get_groups(graph: Graph, group_filter: str):
    """Return {group_name: {'ID', 'MembersCount', 'License_SKUs': [...]}} for licensed groups."""
    groups = {}
    for group in await graph.get_groups():
        name = group.display_name or ""
        if not group.assigned_licenses:
            continue
        if group_filter and group_filter.lower() not in name.lower():
            continue
        groups[name] = {
            "ID": group.id,
            "MembersCount": await graph.get_group_members_count(group.id),
            "License_SKUs": [str(lic.sku_id) for lic in group.assigned_licenses],
        }
    for name, info in groups.items():
        print(f"{name}: {info['MembersCount']} members, SKUs: {', '.join(info['License_SKUs'])}")
    print()
    return groups


async def get_licenses(graph: Graph):
    """Return {sku_part_number: {'SKU', 'Assigned', 'Purchased'}}."""
    licenses = {}
    for lic in await graph.get_licenses():
        licenses[lic.sku_part_number] = {
            "SKU": str(lic.sku_id),
            "Assigned": int(lic.consumed_units or 0),
            "Purchased": int(lic.prepaid_units.enabled or 0) if lic.prepaid_units else 0,
        }
    for part, info in licenses.items():
        print(f"{part}: {info['Assigned']}/{info['Purchased']} assigned")
    print()
    return licenses


def load_sku_names():
    """Map SKU GUID -> product display name from msft_guid.csv."""
    names = {}
    with open(SKU_CSV, newline="", encoding="ISO-8859-1") as f:
        for row in csv.DictReader(f):
            names[row["GUID"].strip().lower()] = row["Product_Display_Name"].strip()
    return names


async def need_new_license(graph: Graph, group_filter: str):
    """Return a list of {'license_name', 'sku', 'quantity'} for licenses that are short."""
    licenses = await get_licenses(graph)
    groups = await get_groups(graph, group_filter)
    sku_names = load_sku_names()

    needed = {}
    for group_name, group in groups.items():
        for lic in licenses.values():
            if lic["SKU"] not in group["License_SKUs"]:
                continue
            shortfall = group["MembersCount"] - lic["Purchased"]
            if lic["Assigned"] >= lic["Purchased"] and shortfall > 0:
                # Keep the largest shortfall if several groups use the same SKU
                if shortfall > needed.get(lic["SKU"], 0):
                    needed[lic["SKU"]] = shortfall

    result = []
    for sku, quantity in needed.items():
        name = sku_names.get(sku.lower())
        if not name:
            print(f"Warning: SKU {sku} not found in {os.path.basename(SKU_CSV)}; skipping.")
            continue
        print(f"Need to purchase: {name} ({sku}) x {quantity}")
        result.append({"license_name": name, "sku": sku, "quantity": quantity})
    if not result:
        print("No additional licenses needed.")
    print()
    return result


async def get_tenant_id(graph: Graph):
    tenant_id = await graph.get_tenant_id()
    print(f"Tenant ID: {tenant_id}\n")
    return tenant_id


# ---------------------------------------------------------------- Arrow

def get_arrow_client_ref(arrow_headers, tenant_id: str):
    """Find the Arrow customer reference matching this tenant ID."""
    resp = requests.get(f"{ARROW_BASE_URL}/customers", headers=arrow_headers, timeout=HTTP_TIMEOUT)
    resp.raise_for_status()
    for customer in resp.json().get("data", {}).get("customers", []):
        details = customer.get("Details") or {}
        if details.get("TenantID", "").lower() == tenant_id.lower():
            print(f"Found Arrow customer: {customer['Reference']}\n")
            return customer["Reference"]
    raise LookupError(f"No Arrow customer found for tenant {tenant_id}")


def get_arrow_licenses(arrow_headers, tenant_id: str):
    client_ref = get_arrow_client_ref(arrow_headers, tenant_id)
    resp = requests.get(
        f"{ARROW_BASE_URL}/v2/customers/{client_ref}/licenses", headers=arrow_headers, timeout=HTTP_TIMEOUT
    )
    resp.raise_for_status()
    licenses = resp.json().get("data", {}).get("licenses", [])
    for lic in licenses:
        print(f"{lic.get('name')}: {lic.get('seats')} seats (license_id {lic.get('license_id')})")
    print()
    return licenses


async def increase_seats(arrow_headers, tenant_id: str, graph: Graph, options):
    needed = await need_new_license(graph, options["group_filter"])
    if not needed:
        return
    arrow_licenses = get_arrow_licenses(arrow_headers, tenant_id)

    for item in needed:
        match = next((a for a in arrow_licenses if a.get("name") == item["license_name"]), None)
        if not match:
            print(f"No Arrow license named '{item['license_name']}'; skipping.")
            continue
        new_seats = int(match["seats"]) + item["quantity"]
        license_id = str(match["license_id"])
        print(f"{item['license_name']}: {match['seats']} -> {new_seats} seats (Arrow license {license_id})")

        if options["dry_run"]:
            print("  dryRun = true, nothing sent.\n")
            continue
        if input("  Type YES to confirm: ").strip() != "YES":
            print("  Skipped.\n")
            continue
        # TODO: confirm the HTTP method and request body against Arrow's xSP API documentation
        resp = requests.post(
            f"{ARROW_BASE_URL}/licenses/{license_id}/increaseSeats",
            headers=arrow_headers,
            json={"seats": item["quantity"]},
            timeout=HTTP_TIMEOUT,
        )
        resp.raise_for_status()
        print(f"  Done: {resp.status_code}\n")


# ---------------------------------------------------------------- menu

MENU = """Please choose one of the following options:
0. Exit
1. Display access token
2. List users
3. List groups
4. List licenses
5. Get licenses to purchase
6. Find this tenant in Arrow
7. Get tenant ID
8. Get Arrow licenses
9. Increase seats"""


async def main():
    print("SeatSync\n")
    azure_settings, arrow_headers, options = load_config()
    graph = Graph(azure_settings)
    tenant_id = azure_settings["tenantId"]

    while True:
        print(MENU)
        try:
            choice = int(input("> "))
        except ValueError:
            print("Invalid choice!\n")
            continue
        try:
            if choice == 0:
                print("Goodbye...")
                break
            elif choice == 1:
                await display_access_token(graph)
            elif choice == 2:
                await list_users(graph)
            elif choice == 3:
                await get_groups(graph, options["group_filter"])
            elif choice == 4:
                await get_licenses(graph)
            elif choice == 5:
                await need_new_license(graph, options["group_filter"])
            elif choice == 6:
                get_arrow_client_ref(arrow_headers, tenant_id)
            elif choice == 7:
                await get_tenant_id(graph)
            elif choice == 8:
                get_arrow_licenses(arrow_headers, tenant_id)
            elif choice == 9:
                await increase_seats(arrow_headers, tenant_id, graph, options)
            else:
                print("Invalid choice!\n")
        except ODataError as e:
            print("Graph error:", e.error.code if e.error else "", e.error.message if e.error else e, "\n")
        except (requests.RequestException, LookupError) as e:
            print("Error:", e, "\n")


if __name__ == "__main__":
    asyncio.run(main())
