<#
.SYNOPSIS
    Creates or updates a Microsoft Entra ID app registration for the Microsoft MCP Server for IT Admins
    (https://mcp.svc.cloud.microsoft/admin) with delegated Microsoft Graph permissions and admin consent.

.DESCRIPTION
    Automates migration from the deprecated Microsoft MCP Server for Enterprise (/enterprise) to the
    Microsoft MCP Server for IT Admins (/admin).

    Supports two primary workflows:
      1. Update an existing app registration (-TargetAppId) by adding the 3 required core MCP scopes,
         migrated Entra/M365 read scopes (from config/permissions.json and/or dynamically read from
         a legacy app via -SourceAppId), and Intune read scopes, then granting tenant-wide admin consent.
      2. Create a new, client-agnostic public client app registration (-DisplayName) end-to-end with
         configurable redirect URI presets (including http://127.0.0.1 which the Entra portal UI rejects),
         service principal creation, API permissions, and tenant-wide admin consent.

    Requires only the lightweight Microsoft.Graph.Authentication module.

.EXAMPLE
    # Update an existing app registration (e.g., dev tenant) with core + migrated Entra + Intune read scopes:
    .\scripts\Migrate-McpItAdminsApp.ps1 `
        -TargetAppId "63d83ce6-9e99-4183-a975-1755c5b4e410" `
        -SourceAppId "d2bc362e-c3d5-40bd-ab77-68850755b2da"

.EXAMPLE
    # Dry-run (-WhatIf) before applying changes:
    .\scripts\Migrate-McpItAdminsApp.ps1 `
        -TargetAppId "63d83ce6-9e99-4183-a975-1755c5b4e410" `
        -WhatIf

.EXAMPLE
    # End-to-end work tenant migration: create a new client-agnostic app and migrate scopes from legacy app:
    .\scripts\Migrate-McpItAdminsApp.ps1 `
        -DisplayName "MCP Client for IT Admins" `
        -SourceAppId "<legacy-enterprise-mcp-app-id>" `
        -ClientPresets @("universal", "vscode", "antigravity", "claude") `
        -IncludeIntune `
        -GrantAdminConsent
#>

[CmdletBinding(SupportsShouldProcess = $true, DefaultParameterSetName = 'UpdateExisting')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'UpdateExisting')]
    [ValidatePattern('^[0-9a-fA-F-]{36}$')]
    [string]$TargetAppId,

    [Parameter(Mandatory = $true, ParameterSetName = 'CreateNew')]
    [ValidateNotNullOrEmpty()]
    [string]$DisplayName,

    [Parameter(Mandatory = $false)]
    [ValidatePattern('^[0-9a-fA-F-]{36}$')]
    [string]$SourceAppId,

    [Parameter(Mandatory = $false)]
    [ValidateSet('universal', 'antigravity', 'vscode', 'claude', 'chatgpt', 'all')]
    [string[]]$ClientPresets = @('universal'),

    [Parameter(Mandatory = $false)]
    [string[]]$RedirectUris = @(),

    [Parameter(Mandatory = $false)]
    [bool]$IncludeIntune = $true,

    [Parameter(Mandatory = $false)]
    [switch]$IncludeCloudPC,

    [Parameter(Mandatory = $false)]
    [switch]$SkipBaselineMigratedScopes,

    [Parameter(Mandatory = $false)]
    [string[]]$ExtraScopes = @(),

    [Parameter(Mandatory = $false)]
    [bool]$GrantAdminConsent = $true,

    [Parameter(Mandatory = $false)]
    [string]$TenantId,

    [Parameter(Mandatory = $false)]
    [string]$ConfigPath = (Join-Path (Split-Path -Parent $PSScriptRoot) 'config/permissions.json')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

#region Helpers

function Write-Section {
    param([string]$Message)
    Write-Host "`n=== $Message ===" -ForegroundColor Cyan
}

function Invoke-Graph {
    param(
        [Parameter(Mandatory = $true)][string]$Method,
        [Parameter(Mandatory = $true)][string]$Uri,
        [Parameter(Mandatory = $false)]$Body
    )

    $params = @{
        Method      = $Method
        Uri         = $Uri
        ErrorAction = 'Stop'
    }

    if ($null -ne $Body) {
        $params.Body        = ($Body | ConvertTo-Json -Depth 15 -Compress)
        $params.ContentType = 'application/json'
    }

    return Invoke-MgGraphRequest @params
}

function Ensure-GraphConnection {
    param(
        [string]$Tenant,
        [bool]$NeedsAdminConsent
    )

    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
        throw "Microsoft.Graph.Authentication module is not installed. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser"
    }

    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop

    $requiredScopes = [System.Collections.Generic.List[string]]@(
        'Application.ReadWrite.All',
        'Directory.Read.All'
    )
    if ($NeedsAdminConsent) {
        $requiredScopes.Add('DelegatedPermissionGrant.ReadWrite.All')
    }

    $ctx = Get-MgContext
    $needsConnect = $true

    if ($null -ne $ctx) {
        $hasAllScopes = $true
        foreach ($scope in $requiredScopes) {
            if ($ctx.Scopes -notcontains $scope) {
                $hasAllScopes = $false
                break
            }
        }
        $tenantMatches = [string]::IsNullOrWhiteSpace($Tenant) -or ($ctx.TenantId -eq $Tenant)
        if ($hasAllScopes -and $tenantMatches) {
            $needsConnect = $false
        }
    }

    if ($needsConnect) {
        Write-Host "Connecting to Microsoft Graph with scopes: $($requiredScopes -join ', ')" -ForegroundColor Yellow
        $connectParams = @{
            Scopes   = $requiredScopes.ToArray()
            NoWelcome = $true
        }
        if (-not [string]::IsNullOrWhiteSpace($Tenant)) {
            $connectParams.TenantId = $Tenant
        }
        Connect-MgGraph @connectParams | Out-Null
        $ctx = Get-MgContext
    }

    Write-Host "Connected to tenant: $($ctx.TenantId) as $($ctx.Account)" -ForegroundColor Green
    return $ctx
}

function Get-LegacyMcpScopesFromApp {
    param(
        [string]$LegacyAppId,
        [string]$LegacyResourceAppId
    )

    $discovered = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    $spResp = Invoke-Graph -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$LegacyAppId'&`$select=id,appId,displayName"
    if (-not $spResp.value -or $spResp.value.Count -eq 0) {
        Write-Warning "No service principal found for legacy SourceAppId '$LegacyAppId'."
        return @()
    }

    $legacySp = $spResp.value[0]
    Write-Host "Inspecting legacy Enterprise App: $($legacySp.displayName) (SP ID: $($legacySp.id))" -ForegroundColor Gray

    # Resolve the legacy Microsoft MCP Server for Enterprise service principal ID in this tenant
    $legacyResourceSpResp = Invoke-Graph -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$LegacyResourceAppId'&`$select=id,appId,displayName,oauth2PermissionScopes"
    $legacyResourceSpId = $null
    $legacyScopeById = @{}
    if ($legacyResourceSpResp.value -and $legacyResourceSpResp.value.Count -gt 0) {
        $legacyResourceSpId = $legacyResourceSpResp.value[0].id
        foreach ($s in $legacyResourceSpResp.value[0].oauth2PermissionScopes) {
            $legacyScopeById[$s.id] = $s.value
        }
    }

    # 1) Read granted oauth2PermissionGrants on the legacy SP
    $grantsResp = Invoke-Graph -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$($legacySp.id)/oauth2PermissionGrants"
    foreach ($grant in $grantsResp.value) {
        if ($legacyResourceSpId -and $grant.resourceId -ne $legacyResourceSpId) {
            continue
        }
        if (-not [string]::IsNullOrWhiteSpace($grant.scope)) {
            foreach ($token in ($grant.scope -split '\s+')) {
                if ($token -like 'MCP.*') {
                    $null = $discovered.Add($token.Substring(4))
                }
            }
        }
    }

    # 2) Also check requiredResourceAccess on the legacy Application object (catches unconsented configured scopes)
    $appResp = Invoke-Graph -Method GET -Uri "https://graph.microsoft.com/v1.0/applications?`$filter=appId eq '$LegacyAppId'&`$select=id,appId,displayName,requiredResourceAccess"
    if ($appResp.value -and $appResp.value.Count -gt 0) {
        foreach ($rra in $appResp.value[0].requiredResourceAccess) {
            if ($rra.resourceAppId -eq $LegacyResourceAppId) {
                foreach ($ra in $rra.resourceAccess) {
                    if ($ra.type -eq 'Scope' -and $legacyScopeById.ContainsKey($ra.id)) {
                        $val = $legacyScopeById[$ra.id]
                        if ($val -like 'MCP.*') {
                            $null = $discovered.Add($val.Substring(4))
                        }
                    }
                }
            }
        }
    }

    Write-Host "Discovered $($discovered.Count) legacy MCP.* scopes from '$($legacySp.displayName)' and converted to Graph format." -ForegroundColor Green
    return @($discovered | Sort-Object)
}

#endregion

#region Load Config

if (-not (Test-Path -LiteralPath $ConfigPath)) {
    throw "Config file not found at '$ConfigPath'."
}

$config = Get-Content -LiteralPath $ConfigPath -Raw | ConvertFrom-Json
$graphAppId = $config.resourceAppIds.microsoftGraph
$legacyMcpResourceAppId = $config.resourceAppIds.legacyMcpServerForEnterprise

#endregion

#region Connect & Resolve Microsoft Graph Service Principal

Write-Section "Connecting to Microsoft Graph"
$ctx = Ensure-GraphConnection -Tenant $TenantId -NeedsAdminConsent $GrantAdminConsent

Write-Section "Loading Microsoft Graph Delegated Permission Catalog"
$graphSpResp = Invoke-Graph -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$graphAppId'&`$select=id,appId,displayName,oauth2PermissionScopes"
if (-not $graphSpResp.value -or $graphSpResp.value.Count -eq 0) {
    throw "Could not resolve Microsoft Graph service principal ($graphAppId) in tenant."
}

$graphSp = $graphSpResp.value[0]
$graphScopesByValue = @{}
$graphScopesById = @{}
foreach ($scope in $graphSp.oauth2PermissionScopes) {
    if ($scope.isEnabled) {
        $graphScopesByValue[$scope.value] = $scope.id
        $graphScopesById[$scope.id] = $scope.value
    }
}
Write-Host "Loaded $($graphScopesByValue.Count) enabled Microsoft Graph delegated permissions." -ForegroundColor Gray

#endregion

#region Build Target Permission Set

Write-Section "Resolving Target Permissions"
$desiredScopeNames = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

foreach ($s in $config.permissions.core) {
    $null = $desiredScopeNames.Add($s)
}

if (-not $SkipBaselineMigratedScopes) {
    foreach ($s in $config.permissions.entra_migrated) {
        $null = $desiredScopeNames.Add($s)
    }
}

if ($IncludeIntune) {
    foreach ($s in $config.permissions.intune_read) {
        $null = $desiredScopeNames.Add($s)
    }
}

if ($IncludeCloudPC) {
    foreach ($s in $config.permissions.optional_cloudpc) {
        $null = $desiredScopeNames.Add($s)
    }
}

if (-not [string]::IsNullOrWhiteSpace($SourceAppId)) {
    $migratedFromSource = Get-LegacyMcpScopesFromApp -LegacyAppId $SourceAppId -LegacyResourceAppId $legacyMcpResourceAppId
    foreach ($s in $migratedFromSource) {
        $null = $desiredScopeNames.Add($s)
    }
}

foreach ($s in $ExtraScopes) {
    if (-not [string]::IsNullOrWhiteSpace($s)) {
        $trimmed = $s.Trim()
        if ($trimmed -like 'MCP.*' -and $trimmed -ne 'MCP.Server.Access') {
            $trimmed = $trimmed.Substring(4)
        }
        $null = $desiredScopeNames.Add($trimmed)
    }
}

$resolvedScopes = [System.Collections.Generic.List[object]]::new()
$unresolvedScopes = [System.Collections.Generic.List[string]]::new()

foreach ($name in ($desiredScopeNames | Sort-Object)) {
    if ($graphScopesByValue.ContainsKey($name)) {
        $resolvedScopes.Add([PSCustomObject]@{
            Value = $name
            Id    = $graphScopesByValue[$name]
        })
    }
    else {
        $unresolvedScopes.Add($name)
    }
}

Write-Host "Resolved $($resolvedScopes.Count) valid Microsoft Graph delegated permissions." -ForegroundColor Green
if ($unresolvedScopes.Count -gt 0) {
    Write-Warning "The following requested permissions were NOT found on Microsoft Graph and will be skipped: $($unresolvedScopes -join ', ')"
}

#endregion

#region Build Redirect URI List

$desiredRedirectUris = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$presetNames = if ($ClientPresets -contains 'all') {
    $config.clientRedirectPresets.PSObject.Properties.Name
} else {
    $ClientPresets
}

foreach ($preset in $presetNames) {
    $uris = $config.clientRedirectPresets.$preset
    if ($uris) {
        foreach ($u in $uris) {
            $null = $desiredRedirectUris.Add($u)
        }
    }
}
foreach ($u in $RedirectUris) {
    if (-not [string]::IsNullOrWhiteSpace($u)) {
        $null = $desiredRedirectUris.Add($u.Trim())
    }
}

#endregion

#region Create or Fetch Target App Registration

Write-Section "Configuring App Registration"
$targetApp = $null

if ($PSCmdlet.ParameterSetName -eq 'CreateNew') {
    $appBody = @{
        displayName            = $DisplayName
        signInAudience         = 'AzureADMyOrg'
        isFallbackPublicClient = $true
        publicClient           = @{
            redirectUris = @($desiredRedirectUris | Sort-Object)
        }
        requiredResourceAccess = @(
            @{
                resourceAppId  = $graphAppId
                resourceAccess = @(
                    foreach ($sc in $resolvedScopes) {
                        @{ id = $sc.Id; type = 'Scope' }
                    }
                )
            }
        )
    }

    if ($PSCmdlet.ShouldProcess($DisplayName, "Create new single-tenant public client app registration with $($resolvedScopes.Count) Graph permissions")) {
        $targetApp = Invoke-Graph -Method POST -Uri 'https://graph.microsoft.com/v1.0/applications' -Body $appBody
        Write-Host "Created App Registration: $($targetApp.displayName)" -ForegroundColor Green
        Write-Host "  Application (client) ID : $($targetApp.appId)" -ForegroundColor White
        Write-Host "  Object ID               : $($targetApp.id)" -ForegroundColor White
    }
    else {
        Write-Host "[WhatIf] Would create app '$DisplayName' with $($desiredRedirectUris.Count) redirect URIs and $($resolvedScopes.Count) permissions." -ForegroundColor Yellow
        return
    }
}
else {
    $appResp = Invoke-Graph -Method GET -Uri "https://graph.microsoft.com/v1.0/applications?`$filter=appId eq '$TargetAppId'&`$select=id,appId,displayName,isFallbackPublicClient,publicClient,requiredResourceAccess"
    if (-not $appResp.value -or $appResp.value.Count -eq 0) {
        throw "Target application with appId '$TargetAppId' was not found in this tenant."
    }

    $targetApp = $appResp.value[0]
    Write-Host "Found target App Registration: $($targetApp.displayName) (Object ID: $($targetApp.id))" -ForegroundColor Green

    # Merge existing requiredResourceAccess cleanly (preserve other resources + existing Graph permissions)
    $existingOtherResources = [System.Collections.Generic.List[object]]::new()
    $mergedGraphAccessById = @{}

    foreach ($rra in $targetApp.requiredResourceAccess) {
        if ($rra.resourceAppId -eq $graphAppId) {
            foreach ($ra in $rra.resourceAccess) {
                $key = "$($ra.type):$($ra.id)"
                $mergedGraphAccessById[$key] = @{ id = $ra.id; type = $ra.type }
            }
        }
        else {
            $existingOtherResources.Add($rra)
        }
    }

    $addedCount = 0
    $alreadyPresentCount = 0
    foreach ($sc in $resolvedScopes) {
        $key = "Scope:$($sc.Id)"
        if ($mergedGraphAccessById.ContainsKey($key)) {
            $alreadyPresentCount++
        }
        else {
            $mergedGraphAccessById[$key] = @{ id = $sc.Id; type = 'Scope' }
            $addedCount++
        }
    }

    $newRequiredResourceAccess = [System.Collections.Generic.List[object]]::new()
    foreach ($other in $existingOtherResources) {
        $newRequiredResourceAccess.Add($other)
    }
    $newRequiredResourceAccess.Add(@{
        resourceAppId  = $graphAppId
        resourceAccess = @($mergedGraphAccessById.Values)
    })

    $patchBody = @{
        requiredResourceAccess = $newRequiredResourceAccess.ToArray()
    }

    # Only update redirect URIs on existing app if user explicitly passed -ClientPresets or -RedirectUris
    if ($PSBoundParameters.ContainsKey('ClientPresets') -or $PSBoundParameters.ContainsKey('RedirectUris')) {
        $mergedRedirects = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        if ($targetApp.publicClient -and $targetApp.publicClient.redirectUris) {
            foreach ($u in $targetApp.publicClient.redirectUris) {
                $null = $mergedRedirects.Add($u)
            }
        }
        foreach ($u in $desiredRedirectUris) {
            $null = $mergedRedirects.Add($u)
        }
        $patchBody.publicClient = @{
            redirectUris = @($mergedRedirects | Sort-Object)
        }
    }

    Write-Host "Permissions summary: $addedCount new to add, $alreadyPresentCount already configured." -ForegroundColor Gray

    if ($PSCmdlet.ShouldProcess("$($targetApp.displayName) ($($targetApp.appId))", "PATCH requiredResourceAccess (+$addedCount Graph scopes)")) {
        Invoke-Graph -Method PATCH -Uri "https://graph.microsoft.com/v1.0/applications/$($targetApp.id)" -Body $patchBody | Out-Null
        Write-Host "Updated API permissions on '$($targetApp.displayName)'." -ForegroundColor Green
    }
}

#endregion

#region Ensure Enterprise App (Service Principal) Exists

Write-Section "Ensuring Service Principal Exists"
$spResp = Invoke-Graph -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$($targetApp.appId)'&`$select=id,appId,displayName"
$targetSp = $null

if ($spResp.value -and $spResp.value.Count -gt 0) {
    $targetSp = $spResp.value[0]
    Write-Host "Service Principal already exists (Object ID: $($targetSp.id))." -ForegroundColor Gray
}
else {
    if ($PSCmdlet.ShouldProcess($targetApp.appId, "Create Service Principal (Enterprise Application)")) {
        $targetSp = Invoke-Graph -Method POST -Uri 'https://graph.microsoft.com/v1.0/servicePrincipals' -Body @{ appId = $targetApp.appId }
        Write-Host "Created Service Principal (Object ID: $($targetSp.id))." -ForegroundColor Green
    }
}

#endregion

#region Grant Tenant-Wide Admin Consent

if ($GrantAdminConsent -and $null -ne $targetSp) {
    Write-Section "Granting Tenant-Wide Admin Consent"

    $existingGrantsResp = Invoke-Graph -Method GET -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$($targetSp.id)/oauth2PermissionGrants"
    $existingGraphGrant = $null
    foreach ($g in $existingGrantsResp.value) {
        if ($g.consentType -eq 'AllPrincipals' -and $g.resourceId -eq $graphSp.id) {
            $existingGraphGrant = $g
            break
        }
    }

    $consentedScopes = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -ne $existingGraphGrant -and -not [string]::IsNullOrWhiteSpace($existingGraphGrant.scope)) {
        foreach ($s in ($existingGraphGrant.scope -split '\s+')) {
            if (-not [string]::IsNullOrWhiteSpace($s)) {
                $null = $consentedScopes.Add($s)
            }
        }
    }
    foreach ($sc in $resolvedScopes) {
        $null = $consentedScopes.Add($sc.Value)
    }

    $scopeString = (@($consentedScopes | Sort-Object) -join ' ')

    if ($null -ne $existingGraphGrant) {
        if ($PSCmdlet.ShouldProcess("Grant $($existingGraphGrant.id)", "PATCH AllPrincipals oauth2PermissionGrant ($($consentedScopes.Count) scopes)")) {
            Invoke-Graph -Method PATCH -Uri "https://graph.microsoft.com/v1.0/oauth2PermissionGrants/$($existingGraphGrant.id)" -Body @{ scope = $scopeString } | Out-Null
            Write-Host "Updated tenant-wide admin consent ($($consentedScopes.Count) scopes)." -ForegroundColor Green
        }
    }
    else {
        $grantBody = @{
            clientId    = $targetSp.id
            consentType = 'AllPrincipals'
            resourceId  = $graphSp.id
            scope       = $scopeString
        }
        if ($PSCmdlet.ShouldProcess($targetSp.displayName, "POST AllPrincipals oauth2PermissionGrant ($($consentedScopes.Count) scopes)")) {
            Invoke-Graph -Method POST -Uri 'https://graph.microsoft.com/v1.0/oauth2PermissionGrants' -Body $grantBody | Out-Null
            Write-Host "Granted tenant-wide admin consent ($($consentedScopes.Count) scopes)." -ForegroundColor Green
        }
    }
}

#endregion

#region Final Summary

Write-Section "Migration Complete"
Write-Host "Display Name            : $($targetApp.displayName)"
Write-Host "Tenant ID               : $($ctx.TenantId)"
Write-Host "Application (Client) ID : $($targetApp.appId)"
Write-Host "App Object ID           : $($targetApp.id)"
if ($null -ne $targetSp) {
    Write-Host "Enterprise App (SP) ID  : $($targetSp.id)"
}
Write-Host "MCP Server Endpoint     : $($config.endpoints.current)"
Write-Host "Configured Graph Scopes : $($resolvedScopes.Count)"
Write-Host "`nClient OAuth Scopes (request ONLY these 3 in your MCP client config):" -ForegroundColor Cyan
foreach ($core in $config.permissions.core) {
    Write-Host "  $($config.endpoints.current)/$core" -ForegroundColor White
}

#endregion
