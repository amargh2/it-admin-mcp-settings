# MCP Server for IT Admins — Entra ID Migration Toolkit

Automates creating or updating a Microsoft Entra ID app registration for the **Microsoft MCP Server for IT Admins** (`https://mcp.svc.cloud.microsoft/admin`), replacing the deprecated **Microsoft MCP Server for Enterprise** (`https://mcp.svc.cloud.microsoft/enterprise`).

Reference: [Migrate from Microsoft MCP Server for Enterprise](https://learn.microsoft.com/en-us/graph/mcp-server/get-started?tabs=vscode#migrate-from-microsoft-mcp-server-for-enterprise)

## What This Toolkit Does

- **Zero portal clicking** — adds all required Microsoft Graph delegated permissions and grants tenant-wide admin consent (`oauth2PermissionGrants`) in a single idempotent run.
- **Automatic legacy scope conversion** — dynamically inspects an existing Enterprise MCP app (`-SourceAppId` / `--source-app-id`), reads all `MCP.*` permissions on resource `e8c77dc2-69b3-43f4-bc51-3213c9d915b4`, strips the `MCP.` prefix, and validates each against Microsoft Graph (`00000003-0000-0000-c000-000000000000`).
- **All Intune read permissions included** — adds all 8 `DeviceManagement*.Read.All` delegated scopes (plus optional `CloudPC.Read.All`).
- **Client-agnostic & reusable** — supports updating an existing app registration OR creating a brand-new single-tenant public client app registration end-to-end with configurable redirect URI presets (including `http://127.0.0.1`, which the Entra portal UI rejects and normally requires manual manifest editing).
- **Safe & idempotent** — preserves existing permissions and redirect URIs, supports `-WhatIf` / `--dry-run`, and resolves permission GUIDs dynamically against the target tenant's Microsoft Graph service principal.

## Repository Structure

```text
mcp-it-admins-migration/
├── config/
│   ├── permissions.json              # Single source of truth: 3 core + 40 migrated Entra + 8 Intune read + redirect presets
│   └── manifest-snippet.json         # Ready-to-paste Entra App Manifest snippet (all 51 pre-resolved Graph GUIDs + redirect URIs)
├── scripts/
│   ├── Migrate-McpItAdminsApp.ps1    # PowerShell 7 script (uses Microsoft.Graph.Authentication only)
│   └── migrate_mcp_it_admins.py      # Cross-platform Python CLI (msal + requests, device-code or bearer token)
├── requirements.txt
└── README.md
```

## Prerequisites

- **Entra ID roles** for the signed-in admin running the script:
  - `Application Administrator` or `Cloud Application Administrator` (to create/update the app registration & service principal)
  - `Global Administrator` or `Privileged Role Administrator` (to grant tenant-wide admin consent via `DelegatedPermissionGrant.ReadWrite.All`)
- **PowerShell option**: `Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`
- **Python option**: `pip install -r requirements.txt`

## Usage

### Option A: Zero-Tooling Entra Manifest Paste (No CLI / Graph SDK Consent Needed)

Microsoft Graph's app ID (`00000003-0000-0000-c000-000000000000`) and all Microsoft Graph permission GUIDs are globally identical across commercial Entra ID tenants. If your tenant restricts **Microsoft Graph Command Line Tools** (`14d82eec-204b-4c2f-b7e8-296a70dab67e`) or you don't want to install any CLI tools:

1. In the **Microsoft Entra admin center**, open your target app registration (or create a new single-tenant app registration).
2. Go to **Manage → Manifest** (Microsoft Graph App Manifest format).
3. Open [`config/manifest-snippet.json`](config/manifest-snippet.json) and replace the `"requiredResourceAccess"` block (and optionally `"publicClient"` if you want all client-agnostic redirect URIs, including `http://127.0.0.1`) in your app's manifest.
4. Click **Save**.
5. Go to **Manage → API permissions**, verify the 51 permissions resolved cleanly, and click **Grant admin consent for \<tenant\>** once (requires **Global Administrator** or **Privileged Role Administrator**).

### Option B: Update an Existing App Registration via Script (Dev Tenant)

Updates `Antigravity - MCP Client for IT Admins` (`63d83ce6-9e99-4183-a975-1755c5b4e410`) with the 3 core permissions, all 40 migrated Entra/M365 read permissions (also dynamically cross-checked against the legacy app `d2bc362e-c3d5-40bd-ab77-68850755b2da`), and all 8 Intune read permissions, then grants tenant-wide admin consent:

**PowerShell:**
```powershell
# Preview changes first
.\scripts\Migrate-McpItAdminsApp.ps1 `
    -TargetAppId "63d83ce6-9e99-4183-a975-1755c5b4e410" `
    -SourceAppId "d2bc362e-c3d5-40bd-ab77-68850755b2da" `
    -WhatIf

# Apply permissions + grant admin consent
.\scripts\Migrate-McpItAdminsApp.ps1 `
    -TargetAppId "63d83ce6-9e99-4183-a975-1755c5b4e410" `
    -SourceAppId "d2bc362e-c3d5-40bd-ab77-68850755b2da"
```

**Python (Linux/macOS/Windows):**
```bash
# Preview changes first
python3 scripts/migrate_mcp_it_admins.py \
    --target-app-id 63d83ce6-9e99-4183-a975-1755c5b4e410 \
    --source-app-id d2bc362e-c3d5-40bd-ab77-68850755b2da \
    --dry-run

# Apply permissions + grant admin consent
python3 scripts/migrate_mcp_it_admins.py \
    --target-app-id 63d83ce6-9e99-4183-a975-1755c5b4e410 \
    --source-app-id d2bc362e-c3d5-40bd-ab77-68850755b2da
```

### Option C: End-to-End Work Tenant Migration via Script (New Client-Agnostic App)

Creates a brand-new single-tenant public client app registration with redirect URIs for multiple MCP clients, migrates whatever `MCP.*` scopes exist on your work tenant's legacy app, adds all Intune read permissions, creates the Enterprise Application, and grants tenant-wide admin consent:

**PowerShell:**
```powershell
.\scripts\Migrate-McpItAdminsApp.ps1 `
    -DisplayName "MCP Client for IT Admins" `
    -SourceAppId "<work-legacy-enterprise-mcp-app-id>" `
    -ClientPresets @("universal", "vscode", "antigravity", "claude") `
    -IncludeIntune $true `
    -GrantAdminConsent $true
```

**Python:**
```bash
python3 scripts/migrate_mcp_it_admins.py \
    --display-name "MCP Client for IT Admins" \
    --source-app-id "<work-legacy-enterprise-mcp-app-id>" \
    --client-presets universal vscode antigravity claude
```

> **Tip:** Pass `-SkipBaselineMigratedScopes` / `--skip-baseline-migrated` if you want the work tenant to *only* receive the 3 core scopes + Intune read scopes + whatever is dynamically discovered on `-SourceAppId`. Pass `-IncludeCloudPC` / `--include-cloudpc` to also include `CloudPC.Read.All`.

## Permission Catalog (`config/permissions.json`)

| Category | Count | Scopes |
| --- | ---: | --- |
| **Core (Mandatory)** | 3 | `MCP.Server.Access`, `User.Read`, `EntitlementMgmt-SubjectAccess.ReadWrite` |
| **Entra & M365 Read (Migrated from `MCP.*`)** | 40 | `AccessReview.Read.All`, `AdministrativeUnit.Read.All`, `Application.Read.All`, `AuditLog.Read.All`, `AuthenticationContext.Read.All`, `DelegatedPermissionGrant.Read.All`, `Device.Read.All`, `DirectoryRecommendations.Read.All`, `Domain.Read.All`, `EntitlementManagement.Read.All`, `Group.Read.All`, `GroupMember.Read.All`, `HealthMonitoringAlert.Read.All`, `IdentityRiskEvent.Read.All`, `IdentityRiskyServicePrincipal.Read.All`, `IdentityRiskyUser.Read.All`, `LicenseAssignment.Read.All`, `LifecycleWorkflows-CustomExt.Read.All`, `LifecycleWorkflows-Reports.Read.All`, `LifecycleWorkflows-Workflow.Read.All`, `LifecycleWorkflows-Workflow.ReadBasic.All`, `LifecycleWorkflows.Read.All`, `NetworkAccess-Reports.Read.All`, `NetworkAccess.Read.All`, `OrgContact.Read.All`, `Organization.Read.All`, `Policy.Read.All`, `Policy.Read.ConditionalAccess`, `ProvisioningLog.Read.All`, `Reports.Read.All`, `RoleAssignmentSchedule.Read.Directory`, `RoleEligibilitySchedule.Read.Directory`, `RoleManagement.Read.Directory`, `SecurityAlert.Read.All`, `SecurityIncident.Read.All`, `ServiceHealth.Read.All`, `ServiceMessage.Read.All`, `Synchronization.Read.All`, `User.Read.All`, `UserAuthenticationMethod.Read.All` |
| **Intune Read** | 8 | `DeviceManagementApps.Read.All`, `DeviceManagementCloudCA.Read.All`, `DeviceManagementConfiguration.Read.All`, `DeviceManagementDeploymentPlans.Read.All`, `DeviceManagementManagedDevices.Read.All`, `DeviceManagementRBAC.Read.All`, `DeviceManagementScripts.Read.All`, `DeviceManagementServiceConfig.Read.All` |
| **Optional (opt-in)** | 1 | `CloudPC.Read.All` |

*Note: Non-MCP Mail scopes from the legacy dev app (`Mail.Read`, `MailboxFolder.*`, etc.) are intentionally excluded unless explicitly passed via `-ExtraScopes` / `--extra-scopes`.*

## Important: MCP Client OAuth Scope Configuration

When configuring your MCP client (Antigravity, VS Code, Claude, etc.) to connect to `https://mcp.svc.cloud.microsoft/admin`, request **only the 3 core scopes** during OAuth sign-in:

```text
https://mcp.svc.cloud.microsoft/admin/MCP.Server.Access
https://mcp.svc.cloud.microsoft/admin/User.Read
https://mcp.svc.cloud.microsoft/admin/EntitlementMgmt-SubjectAccess.ReadWrite
```

Do **not** append the scenario-specific Graph scopes (like `User.Read.All` or `DeviceManagementManagedDevices.Read.All`) to the client's OAuth scope string. The MCP server executes Graph calls dynamically using the pre-consented permissions on your app registration intersected with the signed-in admin's Entra/Intune RBAC roles.
