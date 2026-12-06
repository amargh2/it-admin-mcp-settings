#!/usr/bin/env python3
"""
Creates or updates a Microsoft Entra ID app registration for the Microsoft MCP Server for IT Admins
(https://mcp.svc.cloud.microsoft/admin) with delegated Microsoft Graph permissions and admin consent.

Cross-platform Python counterpart to scripts/Migrate-McpItAdminsApp.ps1 using the shared
config/permissions.json catalog.
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path
from typing import Any

import requests

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
# Microsoft Graph Command Line Tools first-party public client ID (supports device code flow)
GRAPH_CLI_PUBLIC_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"


class GraphClient:
    def __init__(self, access_token: str) -> None:
        self.session = requests.Session()
        self.session.headers.update(
            {
                "Authorization": f"Bearer {access_token}",
                "Content-Type": "application/json",
            }
        )

    def request(self, method: str, path: str, body: dict[str, Any] | None = None) -> Any:
        url = path if path.startswith("http") else f"{GRAPH_BASE}{path}"
        resp = self.session.request(method, url, json=body, timeout=30)
        if not resp.ok:
            raise RuntimeError(f"Graph {method} {url} failed ({resp.status_code}): {resp.text}")
        if resp.status_code == 204 or not resp.text:
            return None
        return resp.json()


def acquire_token_device_code(tenant_id: str, scopes: list[str]) -> tuple[str, str]:
    try:
        import msal
    except ImportError as exc:
        raise RuntimeError(
            "msal is not installed. Run: pip install -r requirements.txt "
            "(or pass an existing Graph token via --access-token / GRAPH_ACCESS_TOKEN)."
        ) from exc

    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = msal.PublicClientApplication(GRAPH_CLI_PUBLIC_CLIENT_ID, authority=authority)
    flow = app.initiate_device_flow(scopes=scopes)
    if "user_code" not in flow:
        raise RuntimeError(f"Failed to initiate device code flow: {json.dumps(flow, indent=2)}")

    print(flow["message"], flush=True)
    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        raise RuntimeError(f"Authentication failed: {result.get('error_description', result)}")

    resolved_tenant = result.get("id_token_claims", {}).get("tid", tenant_id)
    return result["access_token"], resolved_tenant


def discover_legacy_scopes(
    graph: GraphClient, legacy_app_id: str, legacy_resource_app_id: str
) -> list[str]:
    discovered: set[str] = set()

    sp_resp = graph.request(
        "GET", f"/servicePrincipals?$filter=appId eq '{legacy_app_id}'&$select=id,appId,displayName"
    )
    if not sp_resp.get("value"):
        print(f"WARNING: No service principal found for legacy appId {legacy_app_id}", file=sys.stderr)
        return []

    legacy_sp = sp_resp["value"][0]
    print(f"Inspecting legacy Enterprise App: {legacy_sp['displayName']} (SP ID: {legacy_sp['id']})")

    res_resp = graph.request(
        "GET",
        f"/servicePrincipals?$filter=appId eq '{legacy_resource_app_id}'&$select=id,appId,displayName,oauth2PermissionScopes",
    )
    legacy_res_sp_id: str | None = None
    legacy_scope_by_id: dict[str, str] = {}
    if res_resp.get("value"):
        res_sp = res_resp["value"][0]
        legacy_res_sp_id = res_sp["id"]
        for sc in res_sp.get("oauth2PermissionScopes", []):
            legacy_scope_by_id[sc["id"]] = sc["value"]

    grants_resp = graph.request("GET", f"/servicePrincipals/{legacy_sp['id']}/oauth2PermissionGrants")
    for grant in grants_resp.get("value", []):
        if legacy_res_sp_id and grant.get("resourceId") != legacy_res_sp_id:
            continue
        for token in (grant.get("scope") or "").split():
            if token.startswith("MCP."):
                discovered.add(token[4:])

    app_resp = graph.request(
        "GET",
        f"/applications?$filter=appId eq '{legacy_app_id}'&$select=id,appId,displayName,requiredResourceAccess",
    )
    if app_resp.get("value"):
        for rra in app_resp["value"][0].get("requiredResourceAccess", []):
            if rra.get("resourceAppId") == legacy_resource_app_id:
                for ra in rra.get("resourceAccess", []):
                    if ra.get("type") == "Scope" and ra.get("id") in legacy_scope_by_id:
                        val = legacy_scope_by_id[ra["id"]]
                        if val.startswith("MCP."):
                            discovered.add(val[4:])

    print(f"Discovered {len(discovered)} legacy MCP.* scopes and converted to Graph format.")
    return sorted(discovered)


def parse_args() -> argparse.Namespace:
    default_config = Path(__file__).resolve().parent.parent / "config" / "permissions.json"
    parser = argparse.ArgumentParser(
        description="Configure or migrate an Entra ID app registration for Microsoft MCP Server for IT Admins."
    )
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--target-app-id", help="Existing Application (client) ID to update.")
    mode.add_argument("--display-name", help="Display name for a new single-tenant public client app registration.")

    parser.add_argument("--source-app-id", help="Optional legacy Enterprise MCP appId to dynamically migrate MCP.* scopes from.")
    parser.add_argument(
        "--client-presets",
        nargs="+",
        default=None,
        choices=["universal", "antigravity", "vscode", "claude", "chatgpt", "all"],
        help="Redirect URI presets to apply (default: universal when creating a new app).",
    )
    parser.add_argument("--redirect-uris", nargs="+", default=[], help="Additional publicClient redirect URIs.")
    parser.add_argument("--no-intune", action="store_true", help="Exclude Intune DeviceManagement*.Read.All scopes.")
    parser.add_argument("--include-cloudpc", action="store_true", help="Include CloudPC.Read.All.")
    parser.add_argument(
        "--skip-baseline-migrated",
        action="store_true",
        help="Skip config.permissions.entra_migrated (useful when relying solely on --source-app-id).",
    )
    parser.add_argument("--extra-scopes", nargs="+", default=[], help="Additional Microsoft Graph delegated scopes.")
    parser.add_argument("--no-admin-consent", action="store_true", help="Skip granting tenant-wide admin consent.")
    parser.add_argument("--tenant-id", default="organizations", help="Entra tenant ID or domain (default: organizations).")
    parser.add_argument(
        "--access-token",
        default=os.environ.get("GRAPH_ACCESS_TOKEN"),
        help="Pre-acquired Microsoft Graph bearer token (or set GRAPH_ACCESS_TOKEN).",
    )
    parser.add_argument("--config", type=Path, default=default_config, help="Path to permissions.json.")
    parser.add_argument("--dry-run", action="store_true", help="Show planned changes without modifying Entra ID.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    config = json.loads(args.config.read_text(encoding="utf-8"))

    graph_app_id: str = config["resourceAppIds"]["microsoftGraph"]
    legacy_res_app_id: str = config["resourceAppIds"]["legacyMcpServerForEnterprise"]
    grant_consent = not args.no_admin_consent

    if args.access_token:
        token = args.access_token
        resolved_tenant = args.tenant_id
    else:
        auth_scopes = ["Application.ReadWrite.All", "Directory.Read.All"]
        if grant_consent:
            auth_scopes.append("DelegatedPermissionGrant.ReadWrite.All")
        token, resolved_tenant = acquire_token_device_code(args.tenant_id, auth_scopes)

    graph = GraphClient(token)

    print("\n=== Loading Microsoft Graph Delegated Permission Catalog ===")
    graph_sp_resp = graph.request(
        "GET",
        f"/servicePrincipals?$filter=appId eq '{graph_app_id}'&$select=id,appId,displayName,oauth2PermissionScopes",
    )
    if not graph_sp_resp.get("value"):
        raise RuntimeError("Could not resolve Microsoft Graph service principal in tenant.")
    graph_sp = graph_sp_resp["value"][0]
    scopes_by_value = {
        s["value"].lower(): (s["value"], s["id"])
        for s in graph_sp.get("oauth2PermissionScopes", [])
        if s.get("isEnabled")
    }
    print(f"Loaded {len(scopes_by_value)} enabled Microsoft Graph delegated permissions.")

    print("\n=== Resolving Target Permissions ===")
    desired: dict[str, str] = {}

    def add_scope(name: str) -> None:
        cleaned = name.strip()
        if cleaned.startswith("MCP.") and cleaned != "MCP.Server.Access":
            cleaned = cleaned[4:]
        if cleaned:
            desired[cleaned.lower()] = cleaned

    for s in config["permissions"]["core"]:
        add_scope(s)
    if not args.skip_baseline_migrated:
        for s in config["permissions"]["entra_migrated"]:
            add_scope(s)
    if not args.no_intune:
        for s in config["permissions"]["intune_read"]:
            add_scope(s)
    if args.include_cloudpc:
        for s in config["permissions"]["optional_cloudpc"]:
            add_scope(s)
    if args.source_app_id:
        for s in discover_legacy_scopes(graph, args.source_app_id, legacy_res_app_id):
            add_scope(s)
    for s in args.extra_scopes:
        add_scope(s)

    resolved_scopes: list[tuple[str, str]] = []
    unresolved_scopes: list[str] = []
    for key in sorted(desired):
        if key in scopes_by_value:
            resolved_scopes.append(scopes_by_value[key])
        else:
            unresolved_scopes.append(desired[key])

    print(f"Resolved {len(resolved_scopes)} valid Microsoft Graph delegated permissions.")
    if unresolved_scopes:
        print(f"WARNING: Skipped unknown Graph permissions: {', '.join(unresolved_scopes)}", file=sys.stderr)

    # Redirect URIs
    presets = args.client_presets
    if presets is None and args.display_name:
        presets = ["universal"]
    desired_redirects: set[str] = set()
    if presets:
        preset_keys = (
            list(config["clientRedirectPresets"].keys()) if "all" in presets else presets
        )
        for key in preset_keys:
            desired_redirects.update(config["clientRedirectPresets"].get(key, []))
    for uri in args.redirect_uris:
        if uri.strip():
            desired_redirects.add(uri.strip())

    print("\n=== Configuring App Registration ===")
    if args.display_name:
        app_body = {
            "displayName": args.display_name,
            "signInAudience": "AzureADMyOrg",
            "isFallbackPublicClient": True,
            "publicClient": {"redirectUris": sorted(desired_redirects)},
            "requiredResourceAccess": [
                {
                    "resourceAppId": graph_app_id,
                    "resourceAccess": [{"id": sid, "type": "Scope"} for _, sid in resolved_scopes],
                }
            ],
        }
        if args.dry_run:
            print(
                f"[DRY RUN] Would create app '{args.display_name}' with "
                f"{len(desired_redirects)} redirect URIs and {len(resolved_scopes)} permissions."
            )
            return 0
        target_app = graph.request("POST", "/applications", app_body)
        print(f"Created App Registration: {target_app['displayName']} (appId: {target_app['appId']})")
    else:
        app_resp = graph.request(
            "GET",
            f"/applications?$filter=appId eq '{args.target_app_id}'"
            "&$select=id,appId,displayName,isFallbackPublicClient,publicClient,requiredResourceAccess",
        )
        if not app_resp.get("value"):
            raise RuntimeError(f"Target app with appId '{args.target_app_id}' not found.")
        target_app = app_resp["value"][0]
        print(f"Found target App Registration: {target_app['displayName']} (Object ID: {target_app['id']})")

        other_resources = []
        merged_graph: dict[str, dict[str, str]] = {}
        for rra in target_app.get("requiredResourceAccess", []):
            if rra.get("resourceAppId") == graph_app_id:
                for ra in rra.get("resourceAccess", []):
                    merged_graph[f"{ra['type']}:{ra['id']}"] = {"id": ra["id"], "type": ra["type"]}
            else:
                other_resources.append(rra)

        added = 0
        already = 0
        for _, sid in resolved_scopes:
            k = f"Scope:{sid}"
            if k in merged_graph:
                already += 1
            else:
                merged_graph[k] = {"id": sid, "type": "Scope"}
                added += 1

        patch_body: dict[str, Any] = {
            "requiredResourceAccess": other_resources
            + [{"resourceAppId": graph_app_id, "resourceAccess": list(merged_graph.values())}]
        }
        if args.client_presets is not None or args.redirect_uris:
            existing_uris = set((target_app.get("publicClient") or {}).get("redirectUris") or [])
            patch_body["publicClient"] = {"redirectUris": sorted(existing_uris | desired_redirects)}

        print(f"Permissions summary: {added} new to add, {already} already configured.")
        if args.dry_run:
            print(f"[DRY RUN] Would PATCH application {target_app['id']} (+{added} scopes).")
            return 0
        graph.request("PATCH", f"/applications/{target_app['id']}", patch_body)
        print(f"Updated API permissions on '{target_app['displayName']}'.")

    print("\n=== Ensuring Service Principal Exists ===")
    sp_resp = graph.request(
        "GET", f"/servicePrincipals?$filter=appId eq '{target_app['appId']}'&$select=id,appId,displayName"
    )
    if sp_resp.get("value"):
        target_sp = sp_resp["value"][0]
        print(f"Service Principal already exists (Object ID: {target_sp['id']}).")
    else:
        target_sp = graph.request("POST", "/servicePrincipals", {"appId": target_app["appId"]})
        print(f"Created Service Principal (Object ID: {target_sp['id']}).")

    if grant_consent:
        print("\n=== Granting Tenant-Wide Admin Consent ===")
        grants_resp = graph.request("GET", f"/servicePrincipals/{target_sp['id']}/oauth2PermissionGrants")
        existing_grant = next(
            (
                g
                for g in grants_resp.get("value", [])
                if g.get("consentType") == "AllPrincipals" and g.get("resourceId") == graph_sp["id"]
            ),
            None,
        )
        consented = set((existing_grant.get("scope") or "").split()) if existing_grant else set()
        for val, _ in resolved_scopes:
            consented.add(val)
        scope_str = " ".join(sorted(consented))

        if existing_grant:
            graph.request("PATCH", f"/oauth2PermissionGrants/{existing_grant['id']}", {"scope": scope_str})
            print(f"Updated tenant-wide admin consent ({len(consented)} scopes).")
        else:
            graph.request(
                "POST",
                "/oauth2PermissionGrants",
                {
                    "clientId": target_sp["id"],
                    "consentType": "AllPrincipals",
                    "resourceId": graph_sp["id"],
                    "scope": scope_str,
                },
            )
            print(f"Granted tenant-wide admin consent ({len(consented)} scopes).")

    print("\n=== Migration Complete ===")
    print(f"Display Name            : {target_app['displayName']}")
    print(f"Tenant ID               : {resolved_tenant}")
    print(f"Application (Client) ID : {target_app['appId']}")
    print(f"App Object ID           : {target_app['id']}")
    print(f"Enterprise App (SP) ID  : {target_sp['id']}")
    print(f"MCP Server Endpoint     : {config['endpoints']['current']}")
    print(f"Configured Graph Scopes : {len(resolved_scopes)}")
    print("\nClient OAuth Scopes (request ONLY these 3 in your MCP client config):")
    for core in config["permissions"]["core"]:
        print(f"  {config['endpoints']['current']}/{core}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
