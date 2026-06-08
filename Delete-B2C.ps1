<#
.SYNOPSIS
    Console tool to safely delete stale Azure AD B2C tenants end-to-end:
    sign in, list the B2C tenants you can delete, confirm, then purge every
    blocking resource and delete the tenant itself.

.DESCRIPTION
    A B2C tenant cannot be deleted while it still contains users, app
    registrations, identity providers, user flows, policy keys, or custom
    policies. This script removes all of those first (via Microsoft Graph,
    using the same Az -> Graph token bridge as the deploy tool), then deletes
    the tenant by removing its Azure resource
    (Microsoft.AzureActiveDirectory/b2cDirectories) — the symmetric inverse of
    how the tenant was created. That ARM call enforces the "must be empty"
    precheck and reports anything still blocking.

.PARAMETER TenantDomain
    Optional. One or more tenant domains (e.g. contoso.onmicrosoft.com) to
    pre-select instead of choosing interactively.

.PARAMETER DryRun
    List what WOULD be deleted (tenants + resource counts) without deleting
    anything. Nothing is purged or removed.

.PARAMETER Force
    Skip the typed "DELETE" confirmation. Use with care — deletion is permanent.

.NOTES
    - Requires: Az.Accounts, Az.Resources, Microsoft.Graph.Authentication.
    - You must be a Global Administrator in each B2C tenant you delete, and have
      access to the Azure subscription that hosts the tenant's b2cDirectories
      resource.
    - Run from a console:  pwsh -File .\Delete-B2C.ps1
    - DELETION IS PERMANENT AND IRREVERSIBLE.

    built by txfonseca · github.com/txfonseca/B2C-Toolkit
#>

[CmdletBinding()]
param(
    [string[]] $TenantDomain,
    [switch]   $DryRun,
    [switch]   $Force
)

$ErrorActionPreference = 'Stop'
$GraphBase  = 'https://graph.microsoft.com'
$ApiVersion = '2021-04-01'

#region ---------- Console helpers ----------
function Write-Step($t){ Write-Host ""; Write-Host "=== $t ===" -ForegroundColor Magenta }
function Write-Ok2($t){  Write-Host "  [OK]   $t" -ForegroundColor Green }
function Write-Info2($t){ Write-Host "         $t" -ForegroundColor Gray }
function Write-Warn3($t){ Write-Host "  [WARN] $t" -ForegroundColor Yellow }
function Write-Err3($t){  Write-Host "  [ERR]  $t" -ForegroundColor Red }
#endregion

#region ---------- Modules ----------
$needed  = 'Az.Accounts','Az.Resources','Microsoft.Graph.Authentication'
$missing = $needed | Where-Object { -not (Get-Module -ListAvailable -Name $_) }
if ($missing) {
    Write-Warn3 "Missing modules: $($missing -join ', ')"
    $ans = Read-Host 'Install them now for the current user? (y/N)'
    if ($ans -match '^(y|yes)$') {
        Install-Module $missing -Scope CurrentUser -Repository PSGallery -Force -AllowClobber
    } else {
        Write-Err3 'Required modules are missing; aborting.'; return
    }
}
Import-Module Az.Accounts, Az.Resources, Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
#endregion

#region ---------- Graph helpers ----------
function Connect-GraphForTenant([string]$TenantId){
    # Bridge the existing Az sign-in into Microsoft Graph for a specific tenant.
    try {
        $azTok = $null
        try   { $azTok = Get-AzAccessToken -ResourceUrl 'https://graph.microsoft.com' -TenantId $TenantId -WarningAction SilentlyContinue }
        catch { $azTok = Get-AzAccessToken -ResourceTypeName MSGraph -TenantId $TenantId -WarningAction SilentlyContinue }
        $sec = if ($azTok.Token -is [System.Security.SecureString]) { $azTok.Token }
               else { ConvertTo-SecureString ([string]$azTok.Token) -AsPlainText -Force }
        try   { Connect-MgGraph -AccessToken $sec -ErrorAction Stop | Out-Null }
        catch { Connect-MgGraph -AccessToken ([string]$azTok.Token) -ErrorAction Stop | Out-Null }
        return $true
    } catch { return $false }
}

function Invoke-Graph {
    param([string]$Method,[string]$Uri)
    return Invoke-MgGraphRequest -Method $Method -Uri $Uri -ErrorAction Stop
}

function Get-GraphAll([string]$Uri){
    # Follow @odata.nextLink and return all items in a collection.
    $items = New-Object System.Collections.Generic.List[object]
    $next  = $Uri
    while ($next) {
        $r = Invoke-MgGraphRequest -Method GET -Uri $next -ErrorAction Stop
        if ($r.value) { foreach($v in $r.value){ [void]$items.Add($v) } }
        $next = $r.'@odata.nextLink'
    }
    return $items
}

function Remove-Collection {
    param(
        [string]   $ListUri,
        [string]   $DeleteBase,   # e.g. "$GraphBase/v1.0/applications"
        [string]   $Label,
        [string[]] $SkipIds = @(),
        [switch]   $Optional      # don't treat enumeration failure as fatal
    )
    try   { $items = Get-GraphAll $ListUri }
    catch { if ($Optional) { Write-Info2 "$Label not accessible (skipping)."; return @{ ok=0; fail=0 } } else { throw } }

    $ok=0; $fail=0
    foreach ($it in $items) {
        $id = $it.id
        if (-not $id -or ($SkipIds -contains $id)) { continue }
        try { Invoke-Graph DELETE "$DeleteBase/$id" | Out-Null; $ok++ }
        catch { $fail++ }
    }
    if ($ok -gt 0 -or $fail -gt 0) {
        if ($fail -gt 0) { Write-Warn3 "$Label`: deleted $ok, $fail could not be deleted." }
        else             { Write-Ok2   "$Label`: deleted $ok." }
    } else {
        Write-Info2 "$Label`: none."
    }
    return @{ ok=$ok; fail=$fail }
}
#endregion

#region ---------- Sign in ----------
Write-Host ""
Write-Host "Azure AD B2C — Tenant Deletion" -ForegroundColor Cyan
Write-Host "------------------------------" -ForegroundColor Cyan
if ($DryRun) { Write-Warn3 'DRY RUN — nothing will be deleted.' }

$ctx = $null
try { $ctx = Get-AzContext } catch {}
if ($ctx -and $ctx.Account) {
    $ans = Read-Host "Use signed-in account '$($ctx.Account.Id)'? (Y/n)"
    if ($ans -match '^(n|no)$') { $ctx = $null }
}
if (-not $ctx) {
    Write-Info2 'A device code will appear below — complete sign-in in your browser.'
    Connect-AzAccount -UseDeviceAuthentication | Out-Null
}
$acct = (Get-AzContext).Account.Id
Write-Ok2 "Signed in as $acct"
#endregion

#region ---------- Discover B2C tenants + ARM resources ----------
Write-Step 'Discovering B2C tenants'
$b2cTenants = @( Get-AzTenant -WarningAction SilentlyContinue | Where-Object { $_.TenantType -eq 'AAD B2C' } )
if ($b2cTenants.Count -eq 0) { Write-Warn3 'No Azure AD B2C tenants are visible to this account.'; return }

# Map B2C tenantId -> hosting ARM resource (loop subscriptions, read properties.tenantId).
$resMap = @{}
foreach ($sub in (Get-AzSubscription -WarningAction SilentlyContinue)) {
    try {
        $r = Invoke-AzRestMethod -Method GET -Path "/subscriptions/$($sub.Id)/providers/Microsoft.AzureActiveDirectory/b2cDirectories?api-version=$ApiVersion"
        if ($r.StatusCode -eq 200) {
            foreach ($v in (($r.Content | ConvertFrom-Json).value)) {
                $tid = $v.properties.tenantId
                if ($tid) { $resMap[$tid] = @{ ResourceId=$v.id; Name=$v.name; SubName=$sub.Name } }
            }
        }
    } catch {}
}

# Build the selectable list (only tenants we can both reach and ARM-delete).
$rows = New-Object System.Collections.Generic.List[object]
foreach ($t in $b2cTenants) {
    $reachable = $true
    try { $null = Get-AzAccessToken -TenantId $t.Id -WarningAction SilentlyContinue } catch { $reachable = $false }
    $res = $resMap[$t.Id]
    $rows.Add([pscustomobject]@{
        Name       = $t.Name
        Domain     = ($t.Domains | Select-Object -First 1)
        TenantId   = $t.Id
        Reachable  = $reachable
        ResourceId = $(if ($res) { $res.ResourceId } else { $null })
        Subscription = $(if ($res) { $res.SubName } else { $null })
    })
}

Write-Host ""
Write-Host ("  {0,-3} {1,-34} {2,-40} {3}" -f '#','Domain','Tenant Id','Status') -ForegroundColor Cyan
$i = 0
foreach ($r in $rows) {
    $i++
    $status = if (-not $r.Reachable) { 'NO ACCESS' }
              elseif (-not $r.ResourceId) { 'no Azure resource — cannot ARM-delete' }
              else { "deletable (sub: $($r.Subscription))" }
    $color = if (-not $r.Reachable -or -not $r.ResourceId) { 'DarkGray' } else { 'White' }
    Write-Host ("  {0,-3} {1,-34} {2,-40} {3}" -f $i, $r.Domain, $r.TenantId, $status) -ForegroundColor $color
}
#endregion

#region ---------- Select ----------
$selected = @()
if ($TenantDomain) {
    $selected = $rows | Where-Object { $TenantDomain -contains $_.Domain }
    if (-not $selected) { Write-Err3 "None of the specified -TenantDomain values matched."; return }
} else {
    Write-Host ""
    $pick = Read-Host "Enter the number(s) to delete (comma-separated), 'all', or blank to cancel"
    if ([string]::IsNullOrWhiteSpace($pick)) { Write-Info2 'Cancelled.'; return }
    if ($pick -match '^\s*all\s*$') {
        $selected = $rows
    } else {
        $idx = $pick -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ }
        $selected = foreach ($n in $idx) { if ($n -ge 1 -and $n -le $rows.Count) { $rows[$n-1] } }
    }
}
$selected = @($selected | Where-Object { $_ })
if ($selected.Count -eq 0) { Write-Err3 'Nothing valid selected.'; return }

# Keep only tenants we can actually delete.
$deletable   = @($selected | Where-Object { $_.Reachable -and $_.ResourceId })
$undeletable = @($selected | Where-Object { -not ($_.Reachable -and $_.ResourceId) })
foreach ($u in $undeletable) {
    $why = if (-not $u.Reachable) { 'no access (not an admin / cannot get a token)' } else { 'no hosting Azure resource found' }
    Write-Warn3 "Skipping $($u.Domain): $why."
}
if ($deletable.Count -eq 0) { Write-Err3 'None of the selected tenants can be deleted.'; return }

Write-Host ""
Write-Host "The following tenant(s) will be PERMANENTLY DELETED:" -ForegroundColor Red
foreach ($d in $deletable) { Write-Host "    - $($d.Domain)  ($($d.TenantId))" -ForegroundColor Red }

if (-not $DryRun -and -not $Force) {
    Write-Host ""
    $confirm = Read-Host "Type DELETE (in capitals) to permanently remove the above"
    if ($confirm -cne 'DELETE') { Write-Info2 'Confirmation not given — aborting.'; return }
}
#endregion

#region ---------- Delete each ----------
$results = New-Object System.Collections.Generic.List[object]
foreach ($t in $deletable) {
    Write-Step "Tenant: $($t.Domain)"
  try {

    if ($DryRun) {
        if (Connect-GraphForTenant $t.TenantId) {
            try {
                $u = (Get-GraphAll "$GraphBase/v1.0/users?`$select=id").Count
                $a = (Get-GraphAll "$GraphBase/v1.0/applications?`$select=id").Count
                $p = (Get-GraphAll "$GraphBase/beta/trustFramework/policies?`$select=id").Count
                $k = (Get-GraphAll "$GraphBase/beta/trustFramework/keySets?`$select=id").Count
                Write-Info2 "Would purge ~ users:$u apps:$a policies:$p keySets:$k, then delete the tenant."
            } catch { Write-Info2 'Would purge resources, then delete the tenant.' }
        } else { Write-Warn3 'Could not connect to Graph to inspect (would still attempt delete).' }
        $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='DRY RUN' })
        continue
    }

    # --- Connect to Graph for this tenant ---
    $connected = $false
    for ($b=1; $b -le 4 -and -not $connected; $b++) {
        Write-Info2 "Connecting to Graph (attempt $b/4)..."
        if (Connect-GraphForTenant $t.TenantId) { $connected = $true; Write-Ok2 'Connected to Graph.' }
        else { Start-Sleep -Seconds 5 }
    }
    if (-not $connected) {
        Write-Err3 'Could not connect to Graph; skipping this tenant.'
        $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='FAILED (no Graph)' }); continue
    }

    # --- Identify the signed-in user so we don't delete ourselves ---
    $meId = $null
    try { $meId = (Invoke-Graph GET "$GraphBase/v1.0/me").id } catch {}

    # --- Purge blocking resources (order matters least; the ARM precheck is the gate) ---
    Write-Step 'Purging resources'

    # Custom policies and policy keys (Identity Experience Framework)
    Remove-Collection -ListUri "$GraphBase/beta/trustFramework/policies?`$select=id" `
                      -DeleteBase "$GraphBase/beta/trustFramework/policies" -Label 'Custom policies' -Optional | Out-Null
    Remove-Collection -ListUri "$GraphBase/beta/trustFramework/keySets?`$select=id" `
                      -DeleteBase "$GraphBase/beta/trustFramework/keySets" -Label 'Policy keys' -Optional | Out-Null

    # B2C user flows + identity providers (best effort; may need scopes test tenants rarely use)
    Remove-Collection -ListUri "$GraphBase/beta/identity/b2cUserFlows?`$select=id" `
                      -DeleteBase "$GraphBase/beta/identity/b2cUserFlows" -Label 'User flows' -Optional | Out-Null
    Remove-Collection -ListUri "$GraphBase/beta/identity/identityProviders?`$select=id" `
                      -DeleteBase "$GraphBase/beta/identity/identityProviders" -Label 'Identity providers' -Optional | Out-Null

    # App registrations (includes IEF apps, deployer, test app, b2c-extensions-app)
    Remove-Collection -ListUri "$GraphBase/v1.0/applications?`$select=id" `
                      -DeleteBase "$GraphBase/v1.0/applications" -Label 'App registrations' | Out-Null

    # Service principals owned by this tenant (enterprise apps), leaving first-party SPs alone
    try {
        $sps = Get-GraphAll "$GraphBase/v1.0/servicePrincipals?`$select=id,appOwnerOrganizationId,servicePrincipalType"
        $own = @($sps | Where-Object { $_.appOwnerOrganizationId -eq $t.TenantId })
        $ok=0;$fail=0
        foreach ($sp in $own) { try { Invoke-Graph DELETE "$GraphBase/v1.0/servicePrincipals/$($sp.id)" | Out-Null; $ok++ } catch { $fail++ } }
        if ($own.Count -gt 0) { Write-Ok2 "Enterprise apps: deleted $ok$(if($fail){", $fail failed"})." } else { Write-Info2 'Enterprise apps: none owned by tenant.' }
    } catch { Write-Info2 'Enterprise apps: not accessible (skipping).' }

    # Groups (best effort)
    Remove-Collection -ListUri "$GraphBase/v1.0/groups?`$select=id" `
                      -DeleteBase "$GraphBase/v1.0/groups" -Label 'Groups' -Optional | Out-Null

    # Users (everyone except the signed-in admin)
    Remove-Collection -ListUri "$GraphBase/v1.0/users?`$select=id" `
                      -DeleteBase "$GraphBase/v1.0/users" -Label 'Users' -SkipIds @($meId) | Out-Null

    # --- Delete the tenant via its Azure resource ---
    Write-Step 'Deleting the tenant'
    $path = "$($t.ResourceId)?api-version=$ApiVersion"
    $del  = Invoke-AzRestMethod -Method DELETE -Path $path
    if ($del.StatusCode -notin 200,202,204) {
        Write-Err3 "Delete request rejected (HTTP $($del.StatusCode))."
        if ($del.Content) { Write-Info2 $del.Content }
        Write-Warn3 'This usually means a resource still blocks deletion. Re-run to retry (purge is idempotent).'
        $results.Add([pscustomobject]@{ Domain=$t.Domain; Result="BLOCKED (HTTP $($del.StatusCode))" }); continue
    }

    Write-Info2 'Deletion accepted; waiting for the tenant to disappear...'
    $gone = $false
    for ($k=1; $k -le 30; $k++) {
        Start-Sleep -Seconds 10
        $g = Invoke-AzRestMethod -Method GET -Path $path
        if ($g.StatusCode -eq 404) { $gone = $true; break }
        Write-Info2 "Still deleting... ($k/30)"
    }
    if ($gone) { Write-Ok2 "Tenant $($t.Domain) deleted."; $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='DELETED' }) }
    else       { Write-Warn3 "Delete accepted but not yet confirmed gone for $($t.Domain) (it may finish shortly)."; $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='DELETING (pending)' }) }

    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
  }
  catch {
    Write-Err3 "Unexpected error on $($t.Domain): $($_.Exception.Message)"
    $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='FAILED (error)' })
    try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
  }
}
#endregion

#region ---------- Summary ----------
Write-Step 'Summary'
foreach ($r in $results) {
    $c = switch -Wildcard ($r.Result) { 'DELETED' {'Green'} 'DRY RUN' {'Cyan'} 'DELETING*' {'Yellow'} default {'Red'} }
    Write-Host ("  {0,-34} {1}" -f $r.Domain, $r.Result) -ForegroundColor $c
}
Write-Host ""
#endregion
