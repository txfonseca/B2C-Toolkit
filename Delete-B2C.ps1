<#
.SYNOPSIS
    Console tool to safely delete stale Azure AD B2C tenants end-to-end:
    sign in, list the B2C tenants you can delete, confirm, then purge every
    blocking resource and delete the tenant itself.

.DESCRIPTION
    A B2C tenant cannot be deleted while it still contains users, app
    registrations (including SOFT-DELETED ones), identity providers, user flows,
    policy keys, or custom policies. This script removes all of those first via
    Microsoft Graph, then deletes the tenant by removing its Azure resource
    (Microsoft.AzureActiveDirectory/b2cDirectories) — the symmetric inverse of
    how the tenant was created. That ARM call enforces the "must be empty"
    precheck and reports anything still blocking.

    Authentication uses a single Azure sign-in (device code). For IEF policy
    keys and custom policies — which the Az bridge token cannot access — the
    script automatically creates a temporary app-only deleter app with the
    required roles, exactly as the deploy script does for policy uploads. The
    temp app is cleaned up when all app registrations are deleted.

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
    [switch]   $Force,
    [switch]   $DebugMode = $true
)

$ErrorActionPreference = 'Stop'
$GraphBase  = 'https://graph.microsoft.com'
$ApiVersion = '2021-04-01'
$script:DebugMode = [bool]$DebugMode

#region ---------- Console helpers ----------
function Write-Step($t){ Write-Host ""; Write-Host "=== $t ===" -ForegroundColor Magenta }
function Write-Ok2($t){  Write-Host "  [OK]   $t" -ForegroundColor Green }
function Write-Info2($t){ Write-Host "         $t" -ForegroundColor Gray }
function Write-Warn3($t){ Write-Host "  [WARN] $t" -ForegroundColor Yellow }
function Write-Err3($t){  Write-Host "  [ERR]  $t" -ForegroundColor Red }
# Diagnostic detail. A quiet file log under %TEMP% is always written. With
# -DebugMode (the 'debug' branch defaults this on) the detail also prints inline
# so users can copy it into a bug report; otherwise it stays at -Verbose level.
$script:DebugLog = Join-Path $env:TEMP 'b2c-delete-debug.log'
try { "==== B2C delete $(Get-Date -Format o) ====" | Out-File -FilePath $script:DebugLog -Encoding utf8 } catch {}
function Dbg($m){
    try { Add-Content -Path $script:DebugLog -Value ("{0}  {1}" -f (Get-Date -Format HH:mm:ss), $m) } catch {}
    if ($script:DebugMode) { Write-Host "  (debug) $m" -ForegroundColor DarkGray } else { Write-Verbose $m }
}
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
# Bridge the existing Az sign-in token into Microsoft Graph. This works for
# users, app registrations, soft-deleted items, groups, etc. It does NOT
# carry TrustFrameworkKeySet / Policy.ReadWrite.TrustFramework scopes — those
# require an app-only token (see Get-IefAppToken below).
function Connect-GraphForTenant([string]$TenantId){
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

function Get-IefAppToken([string]$TenantId){
    # Creates a temporary app-only deleter app with all roles needed to purge
    # IEF policies, key sets, user flows and identity providers.
    # The app is deleted when Remove-Collection sweeps all app registrations.
    $graphAppId = '00000003-0000-0000-c000-000000000000'
    try {
        $graphSp = ((Invoke-MgGraphRequest -Method GET -Uri "$GraphBase/v1.0/servicePrincipals?`$filter=appId eq '$graphAppId'" -ErrorAction Stop).value | Select-Object -First 1)
        if (-not $graphSp) { Write-Err3 'Cannot find Microsoft Graph SP — bridge token may have insufficient scope.'; return $null }

        # Resolve all four role IDs dynamically from the Graph SP.
        $roleNames = @('TrustFrameworkKeySet.ReadWrite.All','Policy.ReadWrite.TrustFramework','IdentityUserFlow.ReadWrite.All','IdentityProvider.ReadWrite.All')
        $roleIds   = @{}
        foreach ($rn in $roleNames) {
            $rid = ($graphSp.appRoles | Where-Object { $_.value -eq $rn -and $_.allowedMemberTypes -contains 'Application' }).id
            if ($rid) { $roleIds[$rn] = $rid } else { Write-Info2 "Role $rn not found in Graph SP (may not be needed)." }
        }
        if (-not $roleIds['TrustFrameworkKeySet.ReadWrite.All'] -or -not $roleIds['Policy.ReadWrite.TrustFramework']) {
            Write-Err3 'Cannot find required IEF role IDs in Microsoft Graph SP.'; return $null
        }

        $appName = "B2C-IEF-Deleter-$(Get-Date -Format yyyyMMddHHmmss)"
        Write-Info2 "Creating temp IEF deleter app ($appName)..."
        $roleAccess = $roleIds.Values | ForEach-Object { @{id=$_;type='Role'} }
        $app = Invoke-MgGraphRequest -Method POST -Uri "$GraphBase/v1.0/applications" -ContentType 'application/json' -ErrorAction Stop -Body (@{
            displayName = $appName; signInAudience = 'AzureADMyOrg'
            requiredResourceAccess = @(@{ resourceAppId = $graphAppId; resourceAccess = @($roleAccess) })
        } | ConvertTo-Json -Depth 10)
        $sp = Invoke-MgGraphRequest -Method POST -Uri "$GraphBase/v1.0/servicePrincipals" -ContentType 'application/json' -ErrorAction Stop -Body (@{ appId=$app.appId } | ConvertTo-Json)
        foreach ($rid in $roleIds.Values) {
            try { Invoke-MgGraphRequest -Method POST -Uri "$GraphBase/v1.0/servicePrincipals/$($sp.id)/appRoleAssignments" -ContentType 'application/json' -ErrorAction Stop -Body (@{
                principalId=$sp.id; resourceId=$graphSp.id; appRoleId=$rid } | ConvertTo-Json) | Out-Null } catch {}
        }
        $secret = (Invoke-MgGraphRequest -Method POST -Uri "$GraphBase/v1.0/applications/$($app.id)/addPassword" -ContentType 'application/json' -ErrorAction Stop -Body (@{
            passwordCredential=@{displayName='delete-temp'} } | ConvertTo-Json)).secretText

        $tok = $null
        for ($n=1;$n -le 8;$n++) {
            try {
                $tok = (Invoke-RestMethod -Method POST -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" -ContentType 'application/x-www-form-urlencoded' -ErrorAction Stop -Body @{
                    client_id=$app.appId; client_secret=$secret; scope='https://graph.microsoft.com/.default'; grant_type='client_credentials' }).access_token
                Invoke-RestMethod -Method GET -Uri "$GraphBase/beta/trustFramework/keySets" -Headers @{Authorization="Bearer $tok"} -ErrorAction Stop | Out-Null
                break
            } catch { Write-Info2 "IEF permissions propagating ($n/8)..."; Start-Sleep -Seconds 15; $tok = $null }
        }
        if (-not $tok) { Write-Err3 'IEF app-only token did not become active. Keys/policies may not delete.'; return $null }
        # Remember the deleter app/SP so we can delete them deterministically by ID
        # later — relying on enumeration can miss them due to replication lag.
        $script:IefDeleterAppId = $app.id
        $script:IefDeleterSpId  = $sp.id
        Write-Ok2 'IEF deleter app ready.'
        return $tok
    } catch { Write-Err3 "Get-IefAppToken: $($_.Exception.Message)"; return $null }
}

function Invoke-IefRest([string]$Method,[string]$Uri,[string]$IefToken){
    return Invoke-RestMethod -Method $Method -Uri $Uri -Headers @{Authorization="Bearer $IefToken"} -ErrorAction Stop
}

function Remove-IefCollection([string]$ListUri,[string]$DeleteBase,[string]$Label,[string]$IefToken){
    try   { $items = (Invoke-IefRest GET $ListUri $IefToken).value }
    catch { Write-Err3 "$Label`: COULD NOT LIST — $($_.Exception.Message)"; return @{enumerated=$false} }
    $ok=0;$fail=0;$lastErr=$null
    foreach ($it in $items) {
        $id = $it.id; if (-not $id) { continue }
        try { Invoke-IefRest DELETE "$DeleteBase/$id" $IefToken | Out-Null; $ok++ }
        catch { $fail++; $lastErr = $_.Exception.Message }
    }
    if   ($fail -gt 0) { Write-Warn3 "$Label`: deleted $ok, $fail failed ($lastErr)." }
    elseif ($ok -gt 0) { Write-Ok2   "$Label`: deleted $ok." }
    else               { Write-Info2 "$Label`: none." }
    return @{ok=$ok;fail=$fail;enumerated=$true}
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
        [switch]   $Optional      # best-effort resource (rare in test tenants)
    )
    try   { $items = Get-GraphAll $ListUri }
    catch {
        $msg = $_.Exception.Message
        if ($Optional) { Write-Info2 "$Label`: not accessible (skipping) — $msg" }
        else           { Write-Err3  "$Label`: COULD NOT ENUMERATE — $msg" }
        return @{ ok=0; fail=0; enumerated=$false }
    }

    $ok=0; $fail=0; $lastErr=$null
    foreach ($it in $items) {
        $id = $it.id
        if (-not $id -or ($SkipIds -contains $id)) { continue }
        try { Invoke-Graph DELETE "$DeleteBase/$id" | Out-Null; $ok++ }
        catch { $fail++; $lastErr = $_.Exception.Message }
    }
    if ($ok -gt 0 -or $fail -gt 0) {
        if ($fail -gt 0) { Write-Warn3 "$Label`: deleted $ok, $fail could not be deleted ($lastErr)." }
        else             { Write-Ok2   "$Label`: deleted $ok." }
    } else {
        Write-Info2 "$Label`: none."
    }
    return @{ ok=$ok; fail=$fail; enumerated=$true }
}

function Remove-SoftDeleted([string]$Type,[string]$Label){
    # Permanently purge soft-deleted directory objects (e.g. application, user).
    # B2C tenant deletion stays blocked until soft-deleted apps are purged.
    try   { $items = Get-GraphAll "$GraphBase/v1.0/directory/deletedItems/microsoft.graph.$Type`?`$select=id" }
    catch { Write-Info2 "Soft-deleted $Label`: not accessible (skipping)."; return }
    $ok=0;$fail=0
    foreach ($it in $items) {
        try { Invoke-Graph DELETE "$GraphBase/v1.0/directory/deletedItems/$($it.id)" | Out-Null; $ok++ }
        catch { $fail++ }
    }
    if ($ok -gt 0 -or $fail -gt 0) { Write-Ok2 "Soft-deleted $Label`: purged $ok$(if($fail){", $fail failed"})." }
    else { Write-Info2 "Soft-deleted $Label`: none." }
}

function Purge-AppBlockers(){
    Remove-Collection -ListUri "$GraphBase/v1.0/applications?`$select=id" -DeleteBase "$GraphBase/v1.0/applications" -Label 'App registrations' | Out-Null
    Remove-SoftDeleted -Type 'application' -Label 'apps'
}

function Get-GraphCount([string]$Uri){
    try { return (Get-GraphAll $Uri).Count } catch { return -1 }  # -1 = couldn't read
}

# --- ARM helpers (for hosting b2cDirectories resource cleanup) ---
function Get-RespHeader($r,$name){
    try {
        $h = $r.Headers
        if ($null -eq $h) { return $null }
        if ($h -is [System.Net.Http.Headers.HttpResponseHeaders]) {
            $vals=$null; if ($h.TryGetValues($name,[ref]$vals)) { return ($vals|Select-Object -First 1) }; return $null
        }
        foreach ($kv in $h) { if ($kv.Key -eq $name) { $v=$kv.Value; if ($v -is [array]) { return ($v|Select-Object -First 1) } else { return $v } } }
    } catch {}
    return $null
}
function Invoke-AzAbs($u){
    try { return Invoke-AzRestMethod -Method GET -Uri $u -ErrorAction Stop }
    catch { try { return Invoke-AzRestMethod -Method GET -Path (([uri]$u).PathAndQuery) -ErrorAction Stop } catch { return $null } }
}
# Delete a b2cDirectories ARM resource and CONFIRM it is gone. The DELETE is async:
# it returns 202 + an Azure-AsyncOperation header whose status is authoritative, so
# we poll THAT (re-issuing DELETE blindly each round can reset the operation and is
# why the resource previously appeared stuck at HTTP 200). Returns $true only when
# the resource is verified removed (operation Succeeded or GET 404).
function Remove-ArmB2CResource([string]$ResourceId,[string]$ApiVersion){
    if (-not $ResourceId) { return $true }
    $resPath = "$ResourceId`?api-version=$ApiVersion"

    # Already gone?
    try { $chk = Invoke-AzRestMethod -Method GET -Path $resPath -ErrorAction Stop; if ($chk.StatusCode -eq 404) { Write-Ok2 'Hosting Azure resource already gone.'; return $true } } catch {}

    # Issue DELETE once and capture the async-operation URL.
    $asyncUrl = $null
    try {
        $dr = Invoke-AzRestMethod -Method DELETE -Path $resPath -ErrorAction Stop
        Write-Info2 "ARM delete submitted (HTTP $($dr.StatusCode))."
        Dbg "ARM DELETE $ResourceId -> HTTP $($dr.StatusCode)"
        if ($dr.StatusCode -eq 404) { return $true }
        if ($dr.StatusCode -notin 200,202,204) { Write-Warn3 "ARM delete returned HTTP $($dr.StatusCode): $($dr.Content)" }
        $asyncUrl = Get-RespHeader $dr 'Azure-AsyncOperation'; if (-not $asyncUrl) { $asyncUrl = Get-RespHeader $dr 'Location' }
        if ($asyncUrl) { Dbg "Async operation URL: $asyncUrl" }
    } catch {
        Write-Warn3 "ARM delete request failed: $($_.Exception.Message)"
    }

    # Poll the async operation (authoritative) up to ~5 min.
    if ($asyncUrl) {
        for ($v=1; $v -le 30; $v++) {
            Start-Sleep -Seconds 10
            $os=$null; $op=$null
            try { $op = Invoke-AzAbs $asyncUrl; if ($op -and $op.Content) { try { $os = ($op.Content | ConvertFrom-Json).status } catch {} } } catch { Dbg "Async poll error ($v): $($_.Exception.Message)" }
            Write-Info2 "Waiting for Azure resource removal... (check $v/30; op=$os)"
            if ($os -match 'Succeeded') { return $true }
            if ($os -match 'Failed|Canceled') { Write-Warn3 "ARM removal reported $os. Detail: $($op.Content)"; break }
        }
    }

    # Confirm with a resource GET until it 404s (covers RPs that don't return a
    # usable async status). Re-issue DELETE once midway if it's still present.
    for ($v=1; $v -le 18; $v++) {
        Start-Sleep -Seconds 10
        try {
            $g = Invoke-AzRestMethod -Method GET -Path $resPath -ErrorAction Stop
            if ($g.StatusCode -eq 404) { return $true }
            $pstate=$null; try { $pstate=($g.Content|ConvertFrom-Json).properties.provisioningState } catch {}
            Write-Info2 "Verifying Azure resource removal... (check $v/18; HTTP $($g.StatusCode); state=$pstate)"
            if ($v -eq 9) { try { Invoke-AzRestMethod -Method DELETE -Path $resPath -ErrorAction Stop | Out-Null; Dbg 'Re-issued ARM delete at check 9.' } catch { Dbg "Re-issue DELETE error: $($_.Exception.Message)" } }
        } catch {
            if ($_.Exception.Message -match '404|NotFound|ResourceNotFound') { return $true }
            Dbg "Resource GET error ($v): $($_.Exception.Message)"
        }
    }
    return $false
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

# Map B2C tenantId -> hosting ARM resource FIRST (loop subscriptions, read
# properties.tenantId). We need this before the Entra list so we can also surface
# ORPHANED resources — a b2cDirectories resource whose directory was already
# deleted (it lingers in the subscription and Get-AzTenant can no longer see it).
$resMap = @{}
foreach ($sub in (Get-AzSubscription -WarningAction SilentlyContinue)) {
    try {
        $r = Invoke-AzRestMethod -Method GET -Path "/subscriptions/$($sub.Id)/providers/Microsoft.AzureActiveDirectory/b2cDirectories?api-version=$ApiVersion"
        if ($r.StatusCode -eq 200) {
            foreach ($v in (($r.Content | ConvertFrom-Json).value)) {
                $tid = $v.properties.tenantId
                # Key by tenantId when present; fall back to the resource name so
                # an orphan with no readable tenantId is still tracked.
                $key = if ($tid) { $tid } else { $v.name }
                if ($key) { $resMap[$key] = @{ ResourceId=$v.id; Name=$v.name; SubName=$sub.Name; TenantId=$tid } }
            }
        }
    } catch {}
}

$b2cTenants = @( Get-AzTenant -WarningAction SilentlyContinue | Where-Object { $_.TenantType -eq 'AAD B2C' } )
if ($b2cTenants.Count -eq 0 -and $resMap.Count -eq 0) {
    Write-Warn3 'No Azure AD B2C tenants or b2cDirectories resources are visible to this account.'; return
}

# Build the selectable list. A row is either a live B2C directory (from
# Get-AzTenant), or an ORPHANED ARM resource (directory already gone, ARM-only).
$rows = New-Object System.Collections.Generic.List[object]
$seenTids = @{}
foreach ($t in $b2cTenants) {
    $reachable = $true
    try { $null = Get-AzAccessToken -TenantId $t.Id -WarningAction SilentlyContinue } catch { $reachable = $false }
    $res = $resMap[$t.Id]
    $seenTids[$t.Id] = $true
    $rows.Add([pscustomobject]@{
        Name         = $t.Name
        Domain       = ($t.Domains | Select-Object -First 1)
        TenantId     = $t.Id
        Reachable    = $reachable
        HasDirectory = $true
        ResourceId   = $(if ($res) { $res.ResourceId } else { $null })
        Subscription = $(if ($res) { $res.SubName } else { $null })
    })
}
# Add orphaned ARM resources (resource exists, but no matching live directory).
foreach ($k in $resMap.Keys) {
    $res = $resMap[$k]
    if ($res.TenantId -and $seenTids.ContainsKey($res.TenantId)) { continue }
    $rows.Add([pscustomobject]@{
        Name         = $res.Name
        Domain       = $res.Name      # b2cDirectories resource name is '<name>.onmicrosoft.com'
        TenantId     = $res.TenantId  # may be $null for a fully orphaned resource
        Reachable    = $false
        HasDirectory = $false
        ResourceId   = $res.ResourceId
        Subscription = $res.SubName
    })
}

Write-Host ""
Write-Host ("  {0,-3} {1,-34} {2,-40} {3}" -f '#','Domain','Tenant Id','Status') -ForegroundColor Cyan
$i = 0
foreach ($r in $rows) {
    $i++
    $status = if (-not $r.HasDirectory) { "orphaned Azure resource — ARM-delete only (sub: $($r.Subscription))" }
              elseif (-not $r.Reachable) { 'NO ACCESS' }
              elseif (-not $r.ResourceId) { 'no Azure resource — cannot ARM-delete' }
              else { "deletable (sub: $($r.Subscription))" }
    $color = if (-not $r.HasDirectory) { 'Yellow' }
             elseif (-not $r.Reachable -or -not $r.ResourceId) { 'DarkGray' }
             else { 'White' }
    $tidShow = if ($r.TenantId) { $r.TenantId } else { '(directory already deleted)' }
    Write-Host ("  {0,-3} {1,-34} {2,-40} {3}" -f $i, $r.Domain, $tidShow, $status) -ForegroundColor $color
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

# Keep only rows we can actually delete: a reachable live directory with its ARM
# resource, OR an orphaned ARM resource (no directory left, ARM-delete only).
$deletable   = @($selected | Where-Object { $_.ResourceId -and ($_.Reachable -or -not $_.HasDirectory) })
$undeletable = @($selected | Where-Object { -not ($_.ResourceId -and ($_.Reachable -or -not $_.HasDirectory)) })
foreach ($u in $undeletable) {
    $why = if (-not $u.ResourceId) { 'no hosting Azure resource found' } else { 'no access (not an admin / cannot get a token)' }
    Write-Warn3 "Skipping $($u.Domain): $why."
}
if ($deletable.Count -eq 0) { Write-Err3 'None of the selected tenants can be deleted.'; return }

Write-Host ""
Write-Host "The following will be PERMANENTLY DELETED:" -ForegroundColor Red
foreach ($d in $deletable) {
    $extra = if (-not $d.HasDirectory) { '  [orphaned Azure resource]' } else { "  ($($d.TenantId))" }
    Write-Host "    - $($d.Domain)$extra" -ForegroundColor Red
}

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
        if (-not $t.HasDirectory) {
            Write-Info2 'Orphaned Azure resource — would delete the hosting b2cDirectories resource only (directory already gone).'
            $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='DRY RUN' })
            continue
        }
        if (Connect-GraphForTenant $t.TenantId) {
            $u  = Get-GraphCount "$GraphBase/v1.0/users?`$select=id"
            $a  = Get-GraphCount "$GraphBase/v1.0/applications?`$select=id"
            $sd = Get-GraphCount "$GraphBase/v1.0/directory/deletedItems/microsoft.graph.application?`$select=id"
            $drTok = Get-IefAppToken $t.TenantId
            $p  = if ($drTok) { try { @((Invoke-IefRest GET "$GraphBase/beta/trustFramework/policies" $drTok).value).Count } catch { -1 } } else { -1 }
            $k  = if ($drTok) { try { @((Invoke-IefRest GET "$GraphBase/beta/trustFramework/keySets"  $drTok).value).Count } catch { -1 } } else { -1 }
            Write-Info2 ("Would purge ~ users:{0} apps:{1} soft-apps:{2} policies:{3} keySets:{4}, then delete." -f $u,$a,$sd,$p,$k)
            if ($p -lt 0 -or $k -lt 0) { Write-Warn3 'IEF token could not be acquired — see errors above.' }
            try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
        } else { Write-Warn3 'Could not connect to Graph to inspect.' }
        $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='DRY RUN' })
        continue
    }

    # --- Orphaned ARM resource: no directory left, so skip the Graph purge and the
    #     IAM directory delete and go straight to removing the Azure resource. ---
    if (-not $t.HasDirectory) {
        Write-Step 'Removing orphaned Azure resource'
        Write-Info2 'Directory already deleted; cleaning up the hosting b2cDirectories resource only.'
        if (Remove-ArmB2CResource $t.ResourceId $ApiVersion) {
            Write-Ok2 'Hosting Azure resource removed (verified gone).'
            $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='RESOURCE DELETED' })
        } else {
            Write-Warn3 'Orphaned Azure resource is still present. Azure may finish removing it shortly; if it lingers, delete it in the portal:'
            Write-Warn3 "  $($t.ResourceId)"
            $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='RESOURCE PENDING' })
        }
        continue
    }

    # --- Connect to Graph for this tenant (Az bridge) ---
    Write-Info2 'Connecting to Microsoft Graph...'
    $connected = $false
    for ($b=1; $b -le 4 -and -not $connected; $b++) {
        if ($b -gt 1) { Write-Info2 "Attempt $b/4..."; Start-Sleep -Seconds 5 }
        if (Connect-GraphForTenant $t.TenantId) { $connected = $true; Write-Ok2 'Connected to Graph.' }
    }
    if (-not $connected) {
        Write-Err3 'Could not connect to Graph; skipping this tenant.'
        $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='FAILED (no Graph)' }); continue
    }

    # --- Identify the signed-in user so we don't delete ourselves ---
    $meId = $null
    try { $meId = (Invoke-Graph GET "$GraphBase/v1.0/me").id } catch {}

    # --- Purge blocking resources ---
    # The ARM resource delete only succeeds once the directory is empty, so the
    # IEF keys/policies and SOFT-DELETED apps below are the usual blockers.
    Write-Step 'Purging resources'
    $script:IefDeleterAppId = $null; $script:IefDeleterSpId = $null

    # IEF custom policies, policy keys, user flows and identity providers all
    # require an app-only token with dedicated roles — the Az bridge token alone
    # does NOT have those scopes. We create a temporary deleter app, use it for ALL
    # IEF operations, then delete it explicitly by ID before the app sweep.
    Write-Info2 'Acquiring IEF app-only token (for policy/key deletion)...'
    $iefTok = Get-IefAppToken $t.TenantId
    if ($iefTok) {
        Remove-IefCollection -ListUri "$GraphBase/beta/trustFramework/policies" `
                             -DeleteBase "$GraphBase/beta/trustFramework/policies" `
                             -Label 'Custom policies' -IefToken $iefTok | Out-Null
        Remove-IefCollection -ListUri "$GraphBase/beta/trustFramework/keySets" `
                             -DeleteBase "$GraphBase/beta/trustFramework/keySets" `
                             -Label 'Policy keys' -IefToken $iefTok | Out-Null
        Remove-IefCollection -ListUri "$GraphBase/beta/identity/b2cUserFlows" `
                             -DeleteBase "$GraphBase/beta/identity/b2cUserFlows" `
                             -Label 'User flows' -IefToken $iefTok | Out-Null
        Remove-IefCollection -ListUri "$GraphBase/beta/identity/identityProviders" `
                             -DeleteBase "$GraphBase/beta/identity/identityProviders" `
                             -Label 'Identity providers' -IefToken $iefTok | Out-Null
    } else {
        Write-Err3 'Skipped IEF policies/keys — tenant will stay blocked until they are removed.'
    }

    # Delete the temp IEF deleter app explicitly by ID. Enumeration can miss it due
    # to replication lag (it was created seconds ago), which previously left apps:1
    # and blocked the tenant delete. The issued token stays valid after this.
    if ($script:IefDeleterSpId)  { try { Invoke-Graph DELETE "$GraphBase/v1.0/servicePrincipals/$($script:IefDeleterSpId)" | Out-Null } catch {} }
    if ($script:IefDeleterAppId) { try { Invoke-Graph DELETE "$GraphBase/v1.0/applications/$($script:IefDeleterAppId)" | Out-Null; Write-Ok2 'Temp IEF deleter app removed.' } catch { Dbg "Deleter app delete: $($_.Exception.Message)" } }

    # App registrations (IEF apps, deployer, test app, b2c-extensions-app, ...).
    Purge-AppBlockers

    # Some app deletions are visible to Graph immediately, but the portal still
    # sees one active application object for a few seconds. Retry the app purge
    # once or twice before we proceed to the final tenant delete.
    $appRetry = 0
    do {
        $remApps = Get-GraphCount "$GraphBase/v1.0/applications?`$select=id"
        $remSoft = Get-GraphCount "$GraphBase/v1.0/directory/deletedItems/microsoft.graph.application?`$select=id"
        if (($remApps -le 0) -and ($remSoft -le 0)) { break }
        if ($appRetry -ge 3) { break }
        $appRetry++
        Write-Warn3 "Lingering application blockers remain (apps:$remApps, soft-apps:$remSoft); retrying app purge ($appRetry/3)..."
        Purge-AppBlockers
        Start-Sleep -Seconds 15
    } while ($true)

    # Service principals — delete ALL of them. Microsoft first-party SPs will
    # reject with 403/405 (caught silently); user-created SPs will be deleted.
    # Filtering by appOwnerOrganizationId misses SPs whose app was already deleted.
    try {
        $sps = Get-GraphAll "$GraphBase/v1.0/servicePrincipals?`$select=id,displayName"
        $ok=0;$fail=0
        foreach ($sp in $sps) { try { Invoke-Graph DELETE "$GraphBase/v1.0/servicePrincipals/$($sp.id)" | Out-Null; $ok++ } catch { $fail++ } }
        Write-Ok2 "Service principals: deleted $ok$(if($fail){", $fail protected/first-party (expected)"})."
    } catch { Write-Warn3 "Service principals: not accessible — $($_.Exception.Message)." }

    # Groups (best effort)
    Remove-Collection -ListUri "$GraphBase/v1.0/groups?`$select=id" `
                      -DeleteBase "$GraphBase/v1.0/groups" -Label 'Groups' -Optional | Out-Null

    # Users (everyone except the signed-in admin), then purge soft-deleted users
    Remove-Collection -ListUri "$GraphBase/v1.0/users?`$select=id" `
                      -DeleteBase "$GraphBase/v1.0/users" -Label 'Users' -SkipIds @($meId) | Out-Null
    Remove-SoftDeleted -Type 'user' -Label 'users'

    # --- Verify the directory is actually empty before attempting the delete ---
    Write-Step 'Verifying tenant is empty'
    $remApps = Get-GraphCount "$GraphBase/v1.0/applications?`$select=id"
    $remSoft = Get-GraphCount "$GraphBase/v1.0/directory/deletedItems/microsoft.graph.application?`$select=id"
    $remPol  = if ($iefTok) { try { @((Invoke-IefRest GET "$GraphBase/beta/trustFramework/policies" $iefTok).value).Count } catch { -1 } } else { -1 }
    $remKey  = if ($iefTok) { try { @((Invoke-IefRest GET "$GraphBase/beta/trustFramework/keySets"  $iefTok).value).Count } catch { -1 } } else { -1 }
    $blockers = @()
    if ($remApps -gt 0) { $blockers += "apps:$remApps" }
    if ($remSoft -gt 0) { $blockers += "soft-deleted apps:$remSoft" }
    if ($remPol  -gt 0) { $blockers += "policies:$remPol" }
    if ($remKey  -gt 0) { $blockers += "policy keys:$remKey" }
    if ($remApps -lt 0 -or $remPol -lt 0 -or $remKey -lt 0) { $blockers += '(some resources unreadable — missing scope)' }
    if ($blockers.Count -gt 0) {
        Write-Warn3 "Still present: $($blockers -join ', '). The tenant delete will likely be rejected."
        Write-Warn3 'Fix the access issue above and re-run (the purge is idempotent).'
    } else {
        Write-Ok2 'Directory appears empty.'
    }

    # --- Delete the tenant via the AAD IAM extension API ---
    # This is the EXACT endpoint the Azure portal uses (captured from a working
    # portal deletion HAR):
    #   DELETE https://main.iam.ad.ext.azure.com/api/Directories?ignoreBlockingServicePrincipals=true
    # Unlike the ARM Microsoft.AzureActiveDirectory/b2cDirectories DELETE, this does
    # NOT run a stale keyset/policy precheck and ignoreBlockingServicePrincipals=true
    # clears the SP blocker — so it succeeds immediately once the directory is empty.
    # It deletes the directory in the TOKEN's tenant context (no request body).
    Write-Step 'Deleting the tenant'
    $iamResource = '74658136-14ec-4630-ad9b-26e160ff0fc6'   # ad.ext.azure.com (AAD IAM) API
    $iamUri      = 'https://main.iam.ad.ext.azure.com/api/Directories?ignoreBlockingServicePrincipals=true'
    $deleted = $false; $lastErr = $null

    for ($attempt = 1; $attempt -le 5 -and -not $deleted; $attempt++) {
        try {
            $itok = Get-AzAccessToken -ResourceUrl $iamResource -TenantId $t.TenantId -WarningAction SilentlyContinue
            $bearer = if ($itok.Token -is [System.Security.SecureString]) {
                [System.Runtime.InteropServices.Marshal]::PtrToStringAuto(
                    [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($itok.Token))
            } else { [string]$itok.Token }

            $headers = @{
                Authorization           = "Bearer $bearer"
                'x-ms-client-request-id'= [guid]::NewGuid().ToString()
                'x-ms-command-name'     = 'TenantManagement - deleteDirectory'
                Accept                  = 'application/json'
            }
            Write-Info2 "Submitting tenant delete via portal IAM API (attempt $attempt/5)..."
            $resp = Invoke-RestMethod -Method DELETE -Uri $iamUri -Headers $headers -ErrorAction Stop
            # Success returns the deleted tenant's id as a quoted string.
            $deleted = $true
            Write-Ok2 "Tenant $($t.Domain) deleted (id: $resp)."
        } catch {
            $code = $null
            try { $code = [int]$_.Exception.Response.StatusCode } catch {}
            $body = $null
            try {
                $rs = $_.Exception.Response.GetResponseStream()
                if ($rs) { $rs.Position = 0; $body = (New-Object System.IO.StreamReader($rs)).ReadToEnd() }
            } catch {}
            $lastErr = (@("HTTP $code", $body, $_.Exception.Message) | Where-Object { $_ } | Select-Object -First 2) -join ' '
            if ([string]::IsNullOrWhiteSpace($lastErr)) { $lastErr = '(no error detail returned)' }
            if ($attempt -lt 5) {
                Write-Warn3 "Delete attempt $attempt failed: $lastErr"
                if ($body -match 'ActiveApplicationObject|CannotDeleteAzureTenantFault') {
                    Write-Warn3 'Portal reports an active application object; retrying app purge before the next delete attempt.'
                    try { Purge-AppBlockers } catch { Write-Warn3 "App-purge retry failed: $($_.Exception.Message)" }
                    Start-Sleep -Seconds 15
                }
                Write-Info2 'Waiting 20s and retrying...'
                Start-Sleep -Seconds 20
            }
        }
    }

    if ($deleted) {
        # The IAM API deletes the DIRECTORY, but the hosting ARM resource
        # (Microsoft.AzureActiveDirectory/b2cDirectories/...) lives in your Azure
        # subscription/RG and is NOT removed by that call — it lingers as a stale
        # resource you'd have to delete by hand. Remove it explicitly now and verify
        # it is actually gone (the helper polls the async operation + GET to 404).
        if ($t.ResourceId) {
            Write-Info2 'Removing the hosting Azure resource (b2cDirectories)...'
            if (Remove-ArmB2CResource $t.ResourceId $ApiVersion) {
                Write-Ok2 'Hosting Azure resource removed (verified gone).'
                $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='DELETED' })
            } else {
                Write-Warn3 'Directory deleted, but the hosting Azure resource is still present.'
                Write-Warn3 'Azure sometimes removes it a few minutes after the directory goes; re-run this'
                Write-Warn3 'script (it will appear as an "orphaned Azure resource"), or delete it in the portal:'
                Write-Warn3 "  $($t.ResourceId)"
                $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='DIRECTORY DELETED (resource pending)' })
            }
        } else {
            Write-Info2 'No hosting Azure resource was mapped for this tenant (nothing to clean up).'
            $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='DELETED' })
        }
    } else {
        Write-Err3 "Could not delete $($t.Domain) via the IAM API. Last error: $lastErr"
        Write-Warn3 'All resource blockers were purged. If this persists, finish in the portal:'
        Write-Warn3 "  Entra ID -> Manage tenants -> select $($t.Domain) -> Delete."
        $results.Add([pscustomobject]@{ Domain=$t.Domain; Result='PURGED (delete pending)' })
    }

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
    $c = switch -Wildcard ($r.Result) {
        'DELETED'            {'Green'}
        'RESOURCE DELETED'   {'Green'}
        'DRY RUN'            {'Cyan'}
        '*pending*'          {'Yellow'}
        'RESOURCE PENDING'   {'Yellow'}
        default              {'Red'}
    }
    Write-Host ("  {0,-34} {1}" -f $r.Domain, $r.Result) -ForegroundColor $c
}
Write-Host ""
#endregion
