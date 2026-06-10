<#
.SYNOPSIS
    Modern dark-themed GUI for end-to-end Azure AD B2C deployment: sign in, pick or
    create a tenant, and deploy the custom-policy foundation — with a live log pane.

.DESCRIPTION
    Same engine as Deploy-B2C.ps1 (device-code Azure sign-in + Az->Graph token bridge
    + app-only deployer), wrapped in a Windows Forms UI. Sign-in still uses device
    code, which prints in the PowerShell CONSOLE window behind the app — so launch
    this from a console:  pwsh -File .\Deploy-B2C-GUI.ps1   (or run in ISE).

.NOTES
    - Windows only (System.Windows.Forms).
    - Requires: Az.Accounts, Az.Resources, Microsoft.Graph.Authentication.
    - Tenant creation must run as a real user; new tenants take a few minutes to
      become ready (the app waits). Foundation steps are idempotent.
#>

[CmdletBinding()]
param(
    [bool]   $IncludeBreakglassDefault = $true,
    [bool]   $IncludeTestAppDefault     = $true,
    [string] $BreakglassPrefix          = 'breakglass',
    [string] $DeployerAppName           = 'B2C-Policy-Deployer',
    [switch] $DebugMode
)

# Surface verbose diagnostics in the log pane. OFF here on the clean branch; the
# 'debug' branch ships this defaulted ON so users can capture detail for bug
# reports. A quiet file log under %TEMP% is written regardless of this switch.
$script:DebugMode = [bool]$DebugMode

if ($env:OS -ne 'Windows_NT') { Write-Error 'This GUI runs on Windows only.'; return }
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# ---------- Debug log + startup error trap ----------
# Verbose startup + authentication tracing always goes to this file so we can see
# exactly what the auth flow does (context reuse vs device code, module versions,
# Az config, etc.). Share this file when reporting an auth problem.
$script:DebugLog = Join-Path $env:TEMP 'b2c-themed-gui-debug.log'
try { "==== B2C Themed GUI start $(Get-Date -Format o) ====" | Out-File -FilePath $script:DebugLog -Encoding utf8 } catch {}
function Dbg($m){ try { Add-Content -Path $script:DebugLog -Value ("{0}  {1}" -f (Get-Date -Format HH:mm:ss.fff), $m) } catch {} }
# Dump the current Azure auth state (context, autosave, login-experience config,
# module versions, persisted-context file) with a label, so each step is traceable.
function Dbg-AzState([string]$label){
    Dbg "----- AZ STATE: $label -----"
    try {
        $c = Get-AzContext -ErrorAction SilentlyContinue
        if ($c) { Dbg "  context: account=$($c.Account.Id) type=$($c.Account.Type) tenant=$($c.Tenant.Id) sub=$($c.Subscription.Name)" }
        else    { Dbg '  context: <none> (Get-AzContext returned null)' }
    } catch { Dbg "  context: ERROR $($_.Exception.Message)" }
    try { $all = @(Get-AzContext -ListAvailable -ErrorAction SilentlyContinue); Dbg "  contexts available (persisted): $($all.Count)" } catch { Dbg "  list contexts ERROR: $($_.Exception.Message)" }
    try { $as = (Get-AzContextAutosaveSetting -ErrorAction SilentlyContinue).Mode; Dbg "  autosave mode: $as" } catch {}
    try { $lx = (Get-AzConfig -LoginExperienceV2 -ErrorAction SilentlyContinue); Dbg "  LoginExperienceV2: value=$($lx.Value) scope=$($lx.Scope)" } catch {}
    try { $m = Get-Module Az.Accounts; if($m){ Dbg "  Az.Accounts loaded: $($m.Version)" } } catch {}
    try { $pf = Join-Path $env:USERPROFILE '.Azure\AzureRmContext.json'; if (Test-Path $pf) { Dbg "  AzureRmContext.json: $((Get-Item $pf).Length) bytes ($((Get-Item $pf).LastWriteTime))" } else { Dbg '  AzureRmContext.json: <missing>' } } catch {}
}
trap {
    Dbg "TRAP: $($_.Exception.Message)`n$($_.ScriptStackTrace)"
    try { [System.Windows.Forms.MessageBox]::Show("Startup error:`n$($_.Exception.Message)`n`nFull log:`n$script:DebugLog",'B2C Deploy — Error','OK','Error') | Out-Null } catch { Write-Host $_.Exception.Message -ForegroundColor Red }
    break
}

$GraphBase = 'https://graph.microsoft.com'

# Resolve the script's own folder once, here at top level where $PSScriptRoot is reliable.
# (Inside WinForms event handlers, or when dot-sourced, $PSScriptRoot can be empty.)
$script:ScriptDir = $PSScriptRoot
if (-not $script:ScriptDir -and $PSCommandPath) { $script:ScriptDir = Split-Path -Parent $PSCommandPath }
if (-not $script:ScriptDir -and $MyInvocation.MyCommand.Path) { $script:ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not $script:ScriptDir) { $script:ScriptDir = (Get-Location).Path }

#region ---------- Theme (Catppuccin Mocha) ----------
function RGB($r,$g,$b){ [System.Drawing.Color]::FromArgb($r,$g,$b) }
$cBase   = RGB 30 30 46     # #1E1E2E
$cMantle = RGB 24 24 37     # #181825
$cCrust  = RGB 17 17 27     # #11111B
$cSurf0  = RGB 49 50 68     # #313244
$cText   = RGB 205 214 244  # #CDD6F4
$cSub    = RGB 166 173 200  # #A6ADC8
$cPink   = RGB 245 194 231  # #F5C2E7
$cMauve  = RGB 203 166 247  # #CBA6F7
$cBlue   = RGB 137 180 250  # #89B4FA
$cGreenP = RGB 166 227 161  # #A6E3A1
$cYellow = RGB 249 226 175  # #F9E2AF
$cRed    = RGB 243 139 168  # #F38BA8
# Aliases used across the UI
$cBg=$cBase; $cPanel=$cSurf0; $cInput=$cMantle; $cAccent=$cMauve; $cGreen=$cGreenP; $cTxt=$cText; $cMuted=$cSub

# Pick the first installed font (Cascadia Code preferred) so it degrades gracefully.
$script:_fams = (New-Object System.Drawing.Text.InstalledFontCollection).Families.Name
function Pick-Font([string[]]$names,[single]$size,[System.Drawing.FontStyle]$style=[System.Drawing.FontStyle]::Regular){
    foreach($n in $names){ if($script:_fams -contains $n){ return New-Object System.Drawing.Font($n,$size,$style) } }
    return New-Object System.Drawing.Font('Segoe UI',$size,$style)
}
$fNorm = Pick-Font @('Cascadia Code','Cascadia Mono','Consolas') 9.5
$fBold = Pick-Font @('Cascadia Code SemiBold','Cascadia Code','Cascadia Mono','Consolas') 10 ([System.Drawing.FontStyle]::Bold)
$fMono = Pick-Font @('Cascadia Code','Cascadia Mono','Consolas') 9.5

function Set-Rounded($ctrl,[int]$r=8){
    $gp = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = $r*2
    $gp.AddArc(0,0,$d,$d,180,90)
    $gp.AddArc(($ctrl.Width-$d),0,$d,$d,270,90)
    $gp.AddArc(($ctrl.Width-$d),($ctrl.Height-$d),$d,$d,0,90)
    $gp.AddArc(0,($ctrl.Height-$d),$d,$d,90,90)
    $gp.CloseFigure()
    $ctrl.Region = New-Object System.Drawing.Region($gp)
}
function New-FlatButton($text,$x,$y,$w,$h,$back){
    $b = New-Object System.Windows.Forms.Button
    $b.Text=$text; $b.Location=New-Object System.Drawing.Point($x,$y); $b.Size=New-Object System.Drawing.Size($w,$h)
    $b.FlatStyle='Flat'; $b.FlatAppearance.BorderSize=0; $b.BackColor=$back; $b.ForeColor=$cCrust
    $b.FlatAppearance.MouseOverBackColor=[System.Drawing.Color]::FromArgb([math]::Min(255,$back.R+18),[math]::Min(255,$back.G+18),[math]::Min(255,$back.B+18))
    $b.Font=$fBold; $b.Cursor='Hand'
    Set-Rounded $b 8
    return $b
}
function New-Combo($x,$y,$w){
    $c = New-Object System.Windows.Forms.ComboBox
    $c.DropDownStyle='DropDownList'; $c.Location=New-Object System.Drawing.Point($x,$y); $c.Size=New-Object System.Drawing.Size($w,26)
    $c.FlatStyle='Flat'; $c.BackColor=$cInput; $c.ForeColor=$cTxt; $c.Font=$fNorm
    return $c
}
function New-Text($x,$y,$w){
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location=New-Object System.Drawing.Point($x,$y); $t.Size=New-Object System.Drawing.Size($w,26)
    $t.BorderStyle='FixedSingle'; $t.BackColor=$cInput; $t.ForeColor=$cTxt; $t.Font=$fNorm
    return $t
}
function New-Label($text,$x,$y,$w=140,$muted=$true){
    $l = New-Object System.Windows.Forms.Label
    $l.Text=$text; $l.AutoSize=$true; $l.Location=New-Object System.Drawing.Point($x,$y)
    $l.ForeColor=$(if($muted){$cMuted}else{$cTxt}); $l.Font=$fNorm; $l.BackColor=[System.Drawing.Color]::Transparent
    return $l
}
#endregion

#region ---------- Module check ----------
$needed = 'Az.Accounts','Az.Resources','Microsoft.Graph.Authentication'
$missing = $needed | Where-Object { -not (Get-Module -ListAvailable -Name $_) }
if ($missing) {
    $r = [System.Windows.Forms.MessageBox]::Show("Missing modules:`n$($missing -join "`n")`n`nInstall now (CurrentUser)?",'B2C Deploy','YesNo','Warning')
    if ($r -eq 'Yes') { Install-Module $missing -Scope CurrentUser -Repository PSGallery -Force -AllowClobber }
    else { return }
}
Import-Module Az.Accounts, Az.Resources, Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
Dbg "Modules imported. Az.Accounts=$((Get-Module Az.Accounts).Version)"
Dbg-AzState 'after module import (before any sign-in)'

# Suppress Az.Accounts 5.x interactive "[Tenant and subscription selection]" grid on
# login (LoginExperienceV2). PROCESS scope only — does not change global Az config or
# affect the original deploy script. This GUI selects tenant/subscription itself.
try {
    Update-AzConfig -LoginExperienceV2 Off -Scope Process -ErrorAction SilentlyContinue | Out-Null
    Dbg "Update-AzConfig LoginExperienceV2=Off (Process) applied; now=$((Get-AzConfig -LoginExperienceV2).Value)"
} catch { Dbg "Update-AzConfig LoginExperienceV2 failed: $($_.Exception.Message)" }
#endregion

#region ---------- Build window ----------
$form = New-Object System.Windows.Forms.Form
$form.Text='Azure AD B2C — Deploy + Theme'; $form.Size=New-Object System.Drawing.Size(900,884)
$form.StartPosition='CenterScreen'; $form.BackColor=$cBg; $form.Font=$fNorm; $form.ForeColor=$cTxt
$form.FormBorderStyle='FixedDialog'; $form.MaximizeBox=$false

$header = New-Object System.Windows.Forms.Panel
$header.Size=New-Object System.Drawing.Size(900,64); $header.Location=New-Object System.Drawing.Point(0,0); $header.BackColor=$cAccent
$form.Controls.Add($header)
$hTitle = New-Object System.Windows.Forms.Label
$hTitle.Text='Azure AD B2C  —  Deploy + Aesthetic Theme'; $hTitle.ForeColor=$cCrust
$hTitle.Font=New-Object System.Drawing.Font('Segoe UI',14,[System.Drawing.FontStyle]::Bold); $hTitle.AutoSize=$true
$hTitle.Location=New-Object System.Drawing.Point(20,16); $hTitle.BackColor=[System.Drawing.Color]::Transparent
$header.Controls.Add($hTitle)

# Sign in row
$btnSignIn = New-FlatButton '1.  Sign in to Azure' 20 80 200 34 $cBlue
$form.Controls.Add($btnSignIn)
$lblAccount = New-Label 'Not signed in' 232 88 360
$lblAccount.ForeColor=$cMuted
$form.Controls.Add($lblAccount)
# Optional: sign in with a different account. This does NOT change the initial
# sign-in flow — it just clears the session and re-runs the same Sign in handler.
$btnSwitch = New-FlatButton 'Switch account' 700 80 172 34 $cSurf0
$btnSwitch.ForeColor=$cTxt
$form.Controls.Add($btnSwitch)

# Tenant selection
$form.Controls.Add((New-Label 'Existing tenant:' 20 137))
$cmbTenant = New-Combo 180 133 360
$cmbTenant.Enabled=$false
$form.Controls.Add($cmbTenant)
$chkCreate = New-Object System.Windows.Forms.CheckBox
$chkCreate.Text='Create a NEW tenant'; $chkCreate.Location=New-Object System.Drawing.Point(560,134); $chkCreate.AutoSize=$true
$chkCreate.ForeColor=$cTxt; $chkCreate.Font=$fNorm
$form.Controls.Add($chkCreate)

# New-tenant panel
$pnlNew = New-Object System.Windows.Forms.Panel
$pnlNew.Location=New-Object System.Drawing.Point(20,168); $pnlNew.Size=New-Object System.Drawing.Size(852,156); $pnlNew.BackColor=$cPanel
Set-Rounded $pnlNew 10
$form.Controls.Add($pnlNew)
$pnlNew.Controls.Add((New-Label 'Subscription:' 16 17 90 $false))
$cmbSub = New-Combo 160 14 670; $pnlNew.Controls.Add($cmbSub)
$pnlNew.Controls.Add((New-Label 'Name:' 16 51)); $txtName = New-Text 80 47 175; $pnlNew.Controls.Add($txtName)
$lblSuffix = New-Label '.onmicrosoft.com' 262 51; $pnlNew.Controls.Add($lblSuffix)
$pnlNew.Controls.Add((New-Label 'Display:' 430 51)); $txtDisplay = New-Text 520 47 310; $pnlNew.Controls.Add($txtDisplay)
$pnlNew.Controls.Add((New-Label 'Resource grp:' 16 87)); $txtRg = New-Text 160 83 140; $txtRg.Text='rg-b2c'; $pnlNew.Controls.Add($txtRg)
$pnlNew.Controls.Add((New-Label 'Region:' 320 87)); $txtRegion = New-Text 400 83 130; $txtRegion.Text='westeurope'; $pnlNew.Controls.Add($txtRegion)
$pnlNew.Controls.Add((New-Label 'Country:' 552 87)); $txtCountry = New-Text 642 83 80; $txtCountry.Text='PT'; $pnlNew.Controls.Add($txtCountry)
$pnlNew.Controls.Add((New-Label 'Data loc:' 16 123)); $cmbData = New-Combo 110 119 165; @('Europe','United States','Asia Pacific','Australia')|%{[void]$cmbData.Items.Add($_)}; $cmbData.SelectedIndex=0; $pnlNew.Controls.Add($cmbData)
$pnlNew.Controls.Add((New-Label 'SKU:' 300 123)); $cmbSku = New-Combo 350 119 150; @('PremiumP1','PremiumP2','Standard')|%{[void]$cmbSku.Items.Add($_)}; $cmbSku.SelectedIndex=0; $pnlNew.Controls.Add($cmbSku)
foreach($c in $pnlNew.Controls){ if($c -is [System.Windows.Forms.TextBox] -or $c -is [System.Windows.Forms.ComboBox]){ $c.Enabled=$false } }

# Options
$form.Controls.Add((New-Label 'Starter pack:' 20 340))
$cmbPack = New-Combo 165 336 250; @('SocialAndLocalAccounts','LocalAccounts','SocialAccounts','SocialAndLocalAccountsWithMfa')|%{[void]$cmbPack.Items.Add($_)}; $cmbPack.SelectedIndex=0
$form.Controls.Add($cmbPack)
$chkBg = New-Object System.Windows.Forms.CheckBox; $chkBg.Text='Breakglass admin'; $chkBg.Checked=$IncludeBreakglassDefault; $chkBg.Location=New-Object System.Drawing.Point(440,338); $chkBg.AutoSize=$true; $chkBg.ForeColor=$cTxt; $form.Controls.Add($chkBg)
$chkTa = New-Object System.Windows.Forms.CheckBox; $chkTa.Text='Test app (jwt.ms)'; $chkTa.Checked=$IncludeTestAppDefault; $chkTa.Location=New-Object System.Drawing.Point(640,338); $chkTa.AutoSize=$true; $chkTa.ForeColor=$cTxt; $form.Controls.Add($chkTa)

# Branding / theme
$pnlTheme = New-Object System.Windows.Forms.Panel
$pnlTheme.Location=New-Object System.Drawing.Point(20,372); $pnlTheme.Size=New-Object System.Drawing.Size(852,84); $pnlTheme.BackColor=$cPanel
Set-Rounded $pnlTheme 10
$form.Controls.Add($pnlTheme)
$chkTheme = New-Object System.Windows.Forms.CheckBox
$chkTheme.Text='Also apply the theme right after Deploy foundation'
$chkTheme.Location=New-Object System.Drawing.Point(16,12); $chkTheme.AutoSize=$true; $chkTheme.ForeColor=$cTxt; $chkTheme.Font=$fNorm
$pnlTheme.Controls.Add($chkTheme)
$pnlTheme.Controls.Add((New-Label 'Palette:' 16 50 60 $false))
$cmbPalette = New-Combo 84 46 150; @('Vivid','Twilight','Frost','Lagoon')|%{[void]$cmbPalette.Items.Add($_)}; $cmbPalette.SelectedIndex=0
$pnlTheme.Controls.Add($cmbPalette)
$pnlTheme.Controls.Add((New-Label 'Brand name:' 250 50 80 $false))
$txtBrand = New-Text 340 46 200; $txtBrand.Enabled=$true; $pnlTheme.Controls.Add($txtBrand)
# Theme-only action: re-theme / update the SELECTED existing tenant in place. Reuses
# the same storage account (deterministic name) and idempotent branding/policies — it
# updates what's there and applies the chosen palette without duplicating anything.
$btnThemeOnly = New-FlatButton 'Apply / update theme' 556 44 280 30 $cMauve
$btnThemeOnly.Enabled=$false
$pnlTheme.Controls.Add($btnThemeOnly)

# Deploy + progress
$btnDeploy = New-FlatButton '2.  Deploy foundation' 20 472 220 38 $cGreen
$btnDeploy.Enabled=$false
$form.Controls.Add($btnDeploy)
$progress = New-Object System.Windows.Forms.ProgressBar
$progress.Style='Marquee'; $progress.MarqueeAnimationSpeed=0; $progress.Location=New-Object System.Drawing.Point(260,482); $progress.Size=New-Object System.Drawing.Size(612,18)
$form.Controls.Add($progress)

# Log
$log = New-Object System.Windows.Forms.RichTextBox
$log.Location=New-Object System.Drawing.Point(20,520); $log.Size=New-Object System.Drawing.Size(852,252)
$log.ReadOnly=$true; $log.BackColor=$cCrust; $log.ForeColor=$cTxt; $log.Font=$fMono
$log.BorderStyle='None'
$form.Controls.Add($log)

# Credit box (bottom-right)
$credit = New-Object System.Windows.Forms.Panel
$credit.Size=New-Object System.Drawing.Size(548,34); $credit.Location=New-Object System.Drawing.Point(324,786); $credit.BackColor=$cSurf0
$form.Controls.Add($credit); Set-Rounded $credit 8
$lnkCredit = New-Object System.Windows.Forms.LinkLabel
$lnkCredit.Text='built by txfonseca  ·  github.com/txfonseca/B2C-Toolkit'
$lnkCredit.AutoSize=$true; $lnkCredit.BackColor=[System.Drawing.Color]::Transparent; $lnkCredit.Font=$fNorm
$lnkCredit.ForeColor=$cSub; $lnkCredit.LinkColor=$cMauve; $lnkCredit.ActiveLinkColor=$cPink; $lnkCredit.LinkBehavior='HoverUnderline'
$lnkCredit.Location=New-Object System.Drawing.Point(14,8)
$lnkCredit.Links.Clear(); [void]$lnkCredit.Links.Add(0,$lnkCredit.Text.Length,'https://github.com/txfonseca/B2C-Toolkit')
$lnkCredit.Add_LinkClicked({ param($s,$e) try { Start-Process ([string]$e.Link.LinkData) } catch {} })
$credit.Controls.Add($lnkCredit)
#endregion

#region ---------- Logging + helpers ----------
function Log($text,$kind='info'){
    $color = switch($kind){ 'ok'{$cGreenP} 'warn'{$cYellow} 'err'{$cRed} 'sec'{$cMauve} 'mag'{$cPink} default{$cSub} }
    $log.SelectionStart=$log.TextLength; $log.SelectionColor=$color
    if($kind -eq 'sec'){ $log.AppendText("`r`n=== $text ===`r`n") }
    elseif($kind -eq 'mag'){ $log.AppendText("$text`r`n") }
    else {
        $tag = switch($kind){ 'ok'{'[OK]  '} 'warn'{'[WARN]'} 'err'{'[ERR] '} default{'      '} }
        $log.AppendText("  $tag $text`r`n")
    }
    $log.SelectionStart=$log.TextLength; $log.ScrollToCaret()
    Dbg ("[{0}] {1}" -f $kind, $text)
    [System.Windows.Forms.Application]::DoEvents()
}
function Write-Section($t){ Log $t 'sec' }
function Write-Ok($t){ Log $t 'ok' }
function Write-Info($t){ Log $t 'info' }
function Write-Warn2($t){ Log $t 'warn' }
function Write-Err2($t){ Log $t 'err' }
function Pump-Sleep([int]$seconds){ $end=(Get-Date).AddSeconds($seconds); while((Get-Date) -lt $end){ [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 150 } }
function Spin($on){ $progress.MarqueeAnimationSpeed=$(if($on){30}else{0}); [System.Windows.Forms.Application]::DoEvents() }

function Invoke-Graph {
    param([string]$Method,[string]$Uri,[object]$Body,[string]$ContentType='application/json')
    $p = @{ Method=$Method; Uri=$Uri; ErrorAction='Stop' }
    if ($PSBoundParameters.ContainsKey('Body') -and $null -ne $Body) {
        if ($ContentType -eq 'application/json' -and $Body -isnot [string]) { $p.Body=($Body|ConvertTo-Json -Depth 20) } else { $p.Body=$Body }
        $p.ContentType=$ContentType
    }
    return Invoke-MgGraphRequest @p
}
function Get-AppByName($name){ (Invoke-Graph GET "$GraphBase/v1.0/applications?`$filter=displayName eq '$name'").value | Select-Object -First 1 }
function Get-OrCreateApp($name,$body){ $e=Get-AppByName $name; if($e){ Write-Info "$name already exists; reusing."; return $e }; return Invoke-Graph POST "$GraphBase/v1.0/applications" $body }
function Get-SpId($appId){
    $sp = (Invoke-Graph GET "$GraphBase/v1.0/servicePrincipals?`$filter=appId eq '$appId'").value | Select-Object -First 1
    if ($sp) { return $sp.id }
    return $null
}
function New-SpFor($appId){
    try {
        $sp = Invoke-Graph POST "$GraphBase/v1.0/servicePrincipals" @{ appId=$appId }
        if ($sp) { return $sp.id }
        return Get-SpId $appId
    } catch {
        return Get-SpId $appId
    }
}
function Bridge-Graph($tenantId){
    try {
        $azTok = $null
        try   { $azTok = Get-AzAccessToken -ResourceUrl 'https://graph.microsoft.com' -TenantId $tenantId -ErrorAction Stop -WarningAction SilentlyContinue }
        catch { $azTok = Get-AzAccessToken -ResourceTypeName MSGraph -TenantId $tenantId -ErrorAction Stop -WarningAction SilentlyContinue }
        $sec = if ($azTok.Token -is [System.Security.SecureString]) { $azTok.Token } else { ConvertTo-SecureString ([string]$azTok.Token) -AsPlainText -Force }
        try   { Connect-MgGraph -AccessToken $sec -ErrorAction Stop | Out-Null }
        catch { Connect-MgGraph -AccessToken ([string]$azTok.Token) -ErrorAction Stop | Out-Null }
        return $true
    } catch { return $false }
}

# Ensure we can get a Microsoft GRAPH token for a (B2C) tenant. The branding/policy
# work needs Graph, but B2C tenants commonly enforce MFA / Conditional Access, so a
# SILENT token for Graph in that tenant may not be available even though the ARM token
# is. This MUST run on the UI thread (not the worker) so the device code is visible in
# the console. It does an interactive sign-in scoped to that tenant + Graph only when
# the silent probe fails, then restores the original hosting context. Returns $true if
# a Graph token is available afterwards.
function Ensure-TenantGraphAccess($tenantId,$tenantLabel){
    try { $null = Get-AzAccessToken -ResourceUrl 'https://graph.microsoft.com' -TenantId $tenantId -ErrorAction Stop -WarningAction SilentlyContinue; Dbg "Graph token already available for $tenantId"; return $true } catch { Dbg "silent Graph probe failed for ${tenantId}: $($_.Exception.Message)" }
    Write-Section 'Grant Graph access to the tenant'
    Write-Warn2 "$tenantLabel requires an interactive sign-in for Microsoft Graph (MFA / Conditional Access)."
    Write-Info  'A device code will appear in the PowerShell CONSOLE window behind this app — complete it there. This is a one-time step per session for this tenant.'
    [System.Windows.Forms.Application]::DoEvents()
    $homeTenant=$null; $homeSub=$null
    try { $hc=Get-AzContext; $homeTenant=$hc.Tenant.Id; $homeSub=$hc.Subscription.Id } catch {}
    $ok=$false
    try {
        Connect-AzAccount -TenantId $tenantId -AuthScope MicrosoftGraphEndpointResourceId -UseDeviceAuthentication -ErrorAction Stop | Out-Null
        Write-Ok 'Interactive sign-in to the tenant completed.'
    } catch { Write-Err2 "Interactive sign-in to the tenant failed: $($_.Exception.Message)"; Dbg "Connect-AzAccount(tenant=$tenantId) failed: $($_.Exception.Message)" }
    # Restore the original hosting context (the B2C connect makes that tenant active
    # and it usually has no subscription, which would break asset hosting).
    if ($homeSub) {
        try { Set-AzContext -Tenant $homeTenant -Subscription $homeSub -ErrorAction Stop | Out-Null }
        catch { try { Set-AzContext -Subscription $homeSub -ErrorAction SilentlyContinue | Out-Null } catch {} }
    }
    try { $null = Get-AzAccessToken -ResourceUrl 'https://graph.microsoft.com' -TenantId $tenantId -ErrorAction Stop -WarningAction SilentlyContinue; $ok=$true } catch { Dbg "post-connect Graph probe still failing: $($_.Exception.Message)" }
    if ($ok) { Write-Ok 'Microsoft Graph access for the tenant is ready.' } else { Write-Err2 'Still cannot get a Microsoft Graph token for the tenant after interactive sign-in.' }
    return $ok
}

# Ensure we can get an Azure STORAGE data-plane token for the tenant that owns the
# hosting subscription. The theme step uploads CSS/HTML to a Storage account; when the
# account has shared-key access disabled by policy (common in managed subscriptions),
# uploads must use Azure AD (-UseConnectedAccount), which needs a token for the storage
# resource. That token can require an INTERACTIVE sign-in (MFA / Conditional Access),
# which - like Graph - must happen on the UI thread so the device code is visible. Runs
# the interactive sign-in only when the silent probe fails, then restores the hosting
# context. Returns $true if a storage token is available afterwards.
function Ensure-StorageAccess($tenantId,$tenantLabel){
    try { $null = Get-AzAccessToken -ResourceUrl 'https://storage.azure.com/' -TenantId $tenantId -ErrorAction Stop -WarningAction SilentlyContinue; Dbg "Storage token already available for $tenantId"; return $true } catch { Dbg "silent Storage probe failed for ${tenantId}: $($_.Exception.Message)" }
    Write-Section 'Grant storage access for hosting'
    Write-Warn2 "Hosting the theme assets in $tenantLabel needs an interactive sign-in for Azure Storage (MFA / Conditional Access)."
    Write-Info  'A device code will appear in the PowerShell CONSOLE window behind this app — complete it there. This is a one-time step per session.'
    [System.Windows.Forms.Application]::DoEvents()
    $homeTenant=$null; $homeSub=$null
    try { $hc=Get-AzContext; $homeTenant=$hc.Tenant.Id; $homeSub=$hc.Subscription.Id } catch {}
    $ok=$false
    try {
        Connect-AzAccount -TenantId $tenantId -AuthScope 'https://storage.azure.com/' -UseDeviceAuthentication -ErrorAction Stop | Out-Null
        Write-Ok 'Interactive sign-in for storage completed.'
    } catch { Write-Err2 "Interactive sign-in for storage failed: $($_.Exception.Message)"; Dbg "Connect-AzAccount(storage,tenant=$tenantId) failed: $($_.Exception.Message)" }
    # Restore the original hosting context (the interactive connect can change the
    # active subscription, which would break the asset-hosting step).
    if ($homeSub) {
        try { Set-AzContext -Tenant $homeTenant -Subscription $homeSub -ErrorAction Stop | Out-Null }
        catch { try { Set-AzContext -Subscription $homeSub -ErrorAction SilentlyContinue | Out-Null } catch {} }
    }
    try { $null = Get-AzAccessToken -ResourceUrl 'https://storage.azure.com/' -TenantId $tenantId -ErrorAction Stop -WarningAction SilentlyContinue; $ok=$true } catch { Dbg "post-connect Storage probe still failing: $($_.Exception.Message)" }
    if ($ok) { Write-Ok 'Azure Storage access for hosting is ready.' } else { Write-Err2 'Still cannot get an Azure Storage token after interactive sign-in.' }
    return $ok
}
#endregion

#region ---------- Sign-in + populate ----------
$btnSignIn.Add_Click({
    try {
        Spin $true; $btnSignIn.Enabled=$false
        Dbg '=== Sign in clicked ==='
        Dbg-AzState 'sign-in: entry'
        $preCtx = Get-AzContext -ErrorAction SilentlyContinue
        if (-not $preCtx) {
            Dbg 'sign-in: NO existing context -> calling Connect-AzAccount -UseDeviceAuthentication'
            Write-Info 'A device code will appear in the PowerShell CONSOLE window behind this app — complete sign-in there.'
            $connectStart = Get-Date
            Connect-AzAccount -UseDeviceAuthentication -ErrorAction Stop | Out-Null
            Dbg ("sign-in: Connect-AzAccount returned after {0:n1}s" -f ((Get-Date)-$connectStart).TotalSeconds)
            Dbg-AzState 'sign-in: after Connect-AzAccount'
        } else {
            Dbg "sign-in: REUSING existing context (no device code) account=$($preCtx.Account.Id)"
        }
        $acct = (Get-AzContext).Account.Id
        Dbg "sign-in: resolved account=$acct"
        $lblAccount.Text = "Signed in: $acct"; $lblAccount.ForeColor=$cGreen
        Write-Ok "Signed in as $acct"

        # Tenants. List ALL B2C tenants; don't hard-exclude on a per-tenant token
        # probe (that probe often fails transiently right after create/delete or
        # when a tenant needs fresh consent — the deploy-time Graph bridge retries
        # anyway). We still note which ones look immediately reachable.
        $cmbTenant.Items.Clear(); $script:TenantMap=@{}
        Write-Info 'Fetching B2C tenants...'
        [System.Windows.Forms.Application]::DoEvents()
        $b2c = @(Get-AzTenant -ErrorAction SilentlyContinue -WarningAction SilentlyContinue | Where-Object { $_.TenantType -eq 'AAD B2C' })
        Dbg "Get-AzTenant returned $($b2c.Count) AAD B2C tenant(s)."
        foreach ($t in $b2c) {
            [System.Windows.Forms.Application]::DoEvents()
            $reach=$true
            try { $null=Get-AzAccessToken -TenantId $t.Id -ErrorAction Stop -WarningAction SilentlyContinue } catch { $reach=$false; Dbg "Token probe failed for $($t.Name): $($_.Exception.Message)" }
            $dom=($t.Domains|Select-Object -First 1)
            $label="$($t.Name)  ($dom)" + $(if(-not $reach){'  [needs sign-in]'}else{''})
            [void]$cmbTenant.Items.Add($label)
            $script:TenantMap[$label]=@{ TenantName=$t.Name; TenantId=$t.Id; Domain=$dom }
        }
        if ($cmbTenant.Items.Count -gt 0) { $cmbTenant.SelectedIndex=0; $cmbTenant.Enabled=-not $chkCreate.Checked }
        Write-Ok "Found $($cmbTenant.Items.Count) B2C tenant(s)."

        # Subscriptions — run in a background job with a 30s timeout so the UI
        # thread never blocks. DoEvents keeps the window alive while we poll.
        $cmbSub.Items.Clear(); $script:SubMap=@{}; $script:SubTenantMap=@{}
        Write-Info 'Fetching subscriptions...'
        [System.Windows.Forms.Application]::DoEvents()
        try {
            $ctx = Get-AzContext
            $subJob = Start-Job -ScriptBlock {
                param($tid)
                Import-Module Az.Accounts -ErrorAction SilentlyContinue
                Get-AzSubscription -TenantId $tid -ErrorAction SilentlyContinue -WarningAction SilentlyContinue |
                    Sort-Object Name | Select-Object Name,Id,TenantId
            } -ArgumentList $ctx.Tenant.Id

            $deadline = (Get-Date).AddSeconds(30)
            while ($subJob.State -eq 'Running' -and (Get-Date) -lt $deadline) {
                [System.Windows.Forms.Application]::DoEvents()
                Start-Sleep -Milliseconds 200
            }

            if ($subJob.State -eq 'Completed') {
                $subs = Receive-Job $subJob
                foreach ($s in $subs) {
                    $label="$($s.Name)  ($($s.Id))"; [void]$cmbSub.Items.Add($label); $script:SubMap[$label]=$s.Id; $script:SubTenantMap[$label]=$s.TenantId
                }
                if ($cmbSub.Items.Count -gt 0) { $cmbSub.SelectedIndex=0 }
                Write-Ok "Found $($cmbSub.Items.Count) subscription(s)."
            } else {
                Stop-Job $subJob -ErrorAction SilentlyContinue
                Write-Warn2 "Subscription fetch timed out. Re-click Sign in to retry (only needed for the Create tenant path)."
            }
            Remove-Job $subJob -Force -ErrorAction SilentlyContinue
        } catch {
            Write-Warn2 "Could not fetch subscriptions: $($_.Exception.Message). Re-click Sign in to retry."
        }

        $btnDeploy.Enabled=$true
        & $script:UpdateThemeBtn
        & $script:UpdateSubEnabled
        Spin $false
        Dbg "sign-in: complete. tenants=$($cmbTenant.Items.Count) subs=$($cmbSub.Items.Count)"
    } catch { Spin $false; Dbg "sign-in: FAILED $($_.Exception.Message)`n$($_.ScriptStackTrace)"; Write-Err2 "Sign-in failed: $($_.Exception.Message)" }
    finally { $btnSignIn.Enabled=$true }
})

# Theme-only ("Apply / update theme") is available when we're targeting an EXISTING
# tenant (not the create path) and one is selected. It re-themes that tenant in place.
$script:UpdateThemeBtn = {
    $btnThemeOnly.Enabled = ((-not $chkCreate.Checked) -and $cmbTenant.SelectedItem -and $cmbTenant.Items.Count -gt 0)
}

$chkCreate.Add_CheckedChanged({
    $cmbTenant.Enabled = -not $chkCreate.Checked
    foreach($c in $pnlNew.Controls){ if($c -is [System.Windows.Forms.TextBox] -or $c -is [System.Windows.Forms.ComboBox]){ $c.Enabled=$chkCreate.Checked } }
    & $script:UpdateSubEnabled
    & $script:UpdateThemeBtn
})
$cmbTenant.Add_SelectedIndexChanged({ & $script:UpdateThemeBtn })

# The subscription dropdown is used to create a tenant AND (optionally) to host
# theme assets for custom-policy pages. Palette + brand are always usable (they feed
# both the post-deploy theme and the theme-only button). The subscription dropdown is
# always usable so all tenant/subscription selection stays here in the app, not in a
# console: required for create, optional context for theming.
$script:UpdateSubEnabled = { $cmbSub.Enabled = $true }

$chkTheme.Add_CheckedChanged({ & $script:UpdateSubEnabled })

# Optional alternative sign-in. It forces a fresh interactive login as a different
# account and ONLY then repopulates. We connect first and replace the context on
# success; we do NOT pre-emptively Disconnect (a Disconnect with no following login
# wipes the persisted CurrentUser context and would make every later run device-code).
$btnSwitch.Add_Click({
    try {
        Spin $true; $btnSwitch.Enabled=$false; $btnSignIn.Enabled=$false
        Write-Section 'Switch account'
        Write-Info 'A device code will appear in the PowerShell CONSOLE window behind this app — sign in with the other account there.'
        try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
        # Connect-AzAccount always starts a fresh interactive login, so it lets you
        # pick a different account and replaces the active context — WITHOUT wiping
        # the persisted store (no Disconnect/Clear, which previously broke reuse).
        Connect-AzAccount -UseDeviceAuthentication -ErrorAction Stop | Out-Null
        $acct = (Get-AzContext).Account.Id
        $lblAccount.Text = "Signed in: $acct"; $lblAccount.ForeColor=$cGreen
        Write-Ok "Switched to $acct"
        $cmbTenant.Items.Clear(); $cmbSub.Items.Clear(); $btnDeploy.Enabled=$false
    } catch { Write-Err2 "Switch account failed: $($_.Exception.Message)" }
    finally { Spin $false; $btnSwitch.Enabled=$true; $btnSignIn.Enabled=$true }
    # Repopulate tenants/subscriptions for the (now signed-in) account via the
    # standard handler — it sees the context and skips the device-code prompt.
    $btnSignIn.PerformClick()
})
#endregion

#region ---------- Create tenant ----------
function New-B2CTenant($subId,$name,$display,$rg,$region,$country,$dataLoc,$sku){
    if(-not $display){$display=$name}
    $fullName="$name.onmicrosoft.com"; $apiVersion='2021-04-01'
    Write-Section "Creating tenant $fullName"
    Write-Info 'Switching subscription context...'
    # Resolve the subscription first and then explicitly switch to it. Some
    # environments reject a tenant+subscription combination that was cached from
    # a previous sign-in, so we validate the subscription and fall back safely.
    $subTid = $null
    try { if ($Work.SubTenantId) { $subTid = $Work.SubTenantId } elseif ($Work.HomeTenantId) { $subTid = $Work.HomeTenantId } } catch {}

    $sub = $null
    try {
        $sub = Get-AzSubscription -SubscriptionId $subId -ErrorAction Stop -WarningAction SilentlyContinue
    } catch {
        Dbg "Get-AzSubscription($subId) failed: $($_.Exception.Message)"
    }
    if (-not $sub -and $subTid) {
        try {
            $sub = Get-AzSubscription -SubscriptionId $subId -TenantId $subTid -ErrorAction Stop -WarningAction SilentlyContinue
        } catch {
            Dbg "Get-AzSubscription($subId, tenant=$subTid) failed: $($_.Exception.Message)"
        }
    }

    $ctxSet = $false
    if ($sub) {
        if ($subTid) {
            try { Set-AzContext -Tenant $subTid -Subscription $sub.Id -ErrorAction Stop | Out-Null; $ctxSet = $true }
            catch { Dbg "Set-AzContext -Tenant $subTid -Subscription $($sub.Id) failed: $($_.Exception.Message)" }
        }
        if (-not $ctxSet) {
            try { Set-AzContext -Subscription $sub.Id -ErrorAction Stop | Out-Null; $ctxSet = $true }
            catch { Dbg "Set-AzContext -Subscription $($sub.Id) failed: $($_.Exception.Message)" }
        }
        if (-not $ctxSet) {
            try { Select-AzSubscription -SubscriptionId $sub.Id -ErrorAction Stop | Out-Null; $ctxSet = $true }
            catch { Dbg "Select-AzSubscription($($sub.Id)) failed: $($_.Exception.Message)" }
        }
    }

    if (-not $ctxSet) {
        Write-Err2 "Could not switch to subscription $subId in this Azure context. Re-click Sign in and retry."; return $null
    }
    Write-Info 'Checking resource provider...'
    $ctxSub = $null
    try { $ctxSub = (Get-AzContext).Subscription.Id } catch {}
    Dbg "Provider check running in subscription context: $ctxSub (target sub: $subId)"
    $prov = Get-AzResourceProvider -ProviderNamespace Microsoft.AzureActiveDirectory -ErrorAction SilentlyContinue
    $curState = if ($prov) { $prov[0].RegistrationState } else { '(none)' }
    Dbg "Initial Microsoft.AzureActiveDirectory state: $curState"
    if (-not $prov -or $prov[0].RegistrationState -ne 'Registered') {
        Write-Info "Registering provider Microsoft.AzureActiveDirectory (current state: $curState)..."
        $regForbidden = $false
        try { Register-AzResourceProvider -ProviderNamespace Microsoft.AzureActiveDirectory -ErrorAction Stop | Out-Null; Dbg 'Register-AzResourceProvider call accepted.' }
        catch {
            $rerr = $_.Exception.Message
            Write-Warn2 "Register call returned: $rerr"; Dbg "Register-AzResourceProvider error: $rerr"
            if ($rerr -match '403|Forbidden|does not have authorization|AuthorizationFailed') { $regForbidden = $true }
        }
        if ($regForbidden) {
            Write-Err2 "Not authorized to register 'Microsoft.AzureActiveDirectory' on subscription $ctxSub."
            Write-Err2 "Your account ($(try { (Get-AzContext).Account.Id } catch { 'current user' })) needs the 'Microsoft.AzureActiveDirectory/register/action' permission (Contributor or Owner on the subscription)."
            Write-Warn2 'Fix it one of these ways, then re-run Deploy:'
            Write-Warn2 '  - Portal: Subscription -> Resource providers -> search "Microsoft.AzureActiveDirectory" -> Register.'
            Write-Warn2 '  - Or have an Owner grant you Contributor on the subscription (or run as an account that has it).'
            Write-Warn2 "  - CLI: az provider register --namespace Microsoft.AzureActiveDirectory --subscription $ctxSub"
            return $null
        }
        $st=$curState
        for ($r=1; $r -le 30; $r++) {
            Pump-Sleep 8
            try {
                $p = Get-AzResourceProvider -ProviderNamespace Microsoft.AzureActiveDirectory -ErrorAction Stop
                $st = $p[0].RegistrationState
            } catch { Dbg "Get-AzResourceProvider error ($r/30): $($_.Exception.Message)"; $st = "(read error: $($_.Exception.Message))" }
            if ($st -eq 'Registered') { break }
            Write-Info "Provider registration state: $st ($r/30; ~$([int]($r*8))s elapsed)..."
            # Some subscriptions need the registration nudged again if it never
            # leaves 'NotRegistered' (the first call can be dropped silently).
            if ($st -eq 'NotRegistered' -and ($r % 4 -eq 0)) {
                Write-Info 'Still NotRegistered; re-issuing the registration request...'
                try { Register-AzResourceProvider -ProviderNamespace Microsoft.AzureActiveDirectory -ErrorAction Stop | Out-Null; Dbg "Re-issued Register at iteration $r." }
                catch {
                    $rerr2 = $_.Exception.Message
                    Write-Warn2 "Re-register call returned: $rerr2"
                    if ($rerr2 -match '403|Forbidden|does not have authorization|AuthorizationFailed') {
                        Write-Err2 "Not authorized to register 'Microsoft.AzureActiveDirectory' on subscription $ctxSub. Grant Contributor/Owner or register it in the portal, then re-run."
                        return $null
                    }
                }
            }
        }
        if ($st -ne 'Registered') {
            Write-Err2 "Provider Microsoft.AzureActiveDirectory did not reach 'Registered' (last state: $st)."
            Write-Warn2 "Check that your account can register providers on subscription $ctxSub (needs Contributor/Owner), or register it once in the portal: Subscription -> Resource providers -> Microsoft.AzureActiveDirectory -> Register."
            return $null
        }
        Write-Ok 'Provider Microsoft.AzureActiveDirectory registered.'
    } else {
        Write-Ok 'Provider already registered.'
    }
    Write-Info 'Checking resource group...'
    if (-not (Get-AzResourceGroup -Name $rg -ErrorAction SilentlyContinue)) { New-AzResourceGroup -Name $rg -Location $region | Out-Null }
    $path = "/subscriptions/$subId/resourceGroups/$rg/providers/Microsoft.AzureActiveDirectory/b2cDirectories/$fullName`?api-version=$apiVersion"
    $body = @{ location=$dataLoc; sku=@{name=$sku;tier='A0'}; properties=@{ createTenantProperties=@{ displayName=$display; countryCode=$country } } } | ConvertTo-Json -Depth 10
    Write-Info "Submitting creation request..."
    $resp = Invoke-AzRestMethod -Method PUT -Path $path -Payload $body
    if ($resp.StatusCode -notin 200,201,202) { Write-Err2 "Create failed (HTTP $($resp.StatusCode)): $($resp.Content)"; return $null }

    # Pull a header value out of the Invoke-AzRestMethod response, tolerant of the
    # different header container types across Az versions.
    function Get-RespHeader($r,$name){
        try {
            $h=$r.Headers
            if ($null -eq $h) { return $null }
            if ($h -is [System.Net.Http.Headers.HttpResponseHeaders]) {
                $vals=$null; if ($h.TryGetValues($name,[ref]$vals)) { return ($vals|Select-Object -First 1) }; return $null
            }
            foreach ($kv in $h) { if ($kv.Key -eq $name) { $v=$kv.Value; if ($v -is [array]) { return ($v|Select-Object -First 1) } else { return $v } } }
        } catch {}
        return $null
    }
    # GET an absolute ARM URL, falling back to -Path on older Az without -Uri.
    function Invoke-AzAbs($u){
        try { return Invoke-AzRestMethod -Method GET -Uri $u -ErrorAction Stop }
        catch { try { return Invoke-AzRestMethod -Method GET -Path (([uri]$u).PathAndQuery) -ErrorAction Stop } catch { return $null } }
    }

    # The tenantId is sometimes already present in the PUT response body.
    $newId = $null
    try { if ($resp.Content) { $newId = ($resp.Content | ConvertFrom-Json).properties.tenantId } } catch {}
    if ($newId) { Dbg "tenantId resolved from PUT response: $newId" }

    # Canonical ARM async pattern: B2C create returns 202 + an Azure-AsyncOperation
    # (or Location) header. The resource GET 404s until creation completes. Some
    # RPs (incl. microsoft.azureactivedirectory) don't return a parseable .status
    # on the operation URL, so we DON'T rely on it alone: each iteration we check
    # the async status AND try to resolve the tenantId from the resource GET AND
    # from Get-AzTenant by domain. The first signal that yields an id wins.
    $asyncUrl = Get-RespHeader $resp 'Azure-AsyncOperation'
    if (-not $asyncUrl) { $asyncUrl = Get-RespHeader $resp 'Location' }
    if ($asyncUrl) { Dbg "Async operation URL: $asyncUrl" }

    if (-not $newId) {
        for ($k=1; $k -le 36 -and -not $newId; $k++) {
            # 1) Async operation status (best-effort; may be empty for this RP).
            $os=$null; $op=$null
            if ($asyncUrl) {
                try {
                    $op = Invoke-AzAbs $asyncUrl
                    if ($op -and $op.Content) { try { $os = ($op.Content | ConvertFrom-Json).status } catch {} }
                    if ($k -le 2) { Dbg "Async op HTTP=$($op.StatusCode) body=$($op.Content)" }
                } catch { Dbg "Async poll error: $($_.Exception.Message)" }
                if ($os -match 'Failed|Canceled') {
                    $eCode=$null; $eMsg=$null
                    try { $j=$op.Content|ConvertFrom-Json; $eCode=$j.error.code; $eMsg=$j.error.message } catch {}
                    Dbg "Provisioning $os raw: $($op.Content)"
                    if ($eMsg -match 'PerSubscriptionTenantLimit' -or $eMsg -match 'resource quota exceeded') {
                        $consumed=$null; $allowed=$null
                        try { if ($eMsg -match "allowed\s*=\s*'(\d+)'") { $allowed=$Matches[1] }; if ($eMsg -match "consumed\s*=\s*'(\d+)'") { $consumed=$Matches[1] } } catch {}
                        Write-Err2 "Subscription B2C tenant quota reached ($consumed/$allowed). Azure caps B2C tenants per subscription — delete unused tenants or pick a different subscription, then try again."
                    } elseif ($eCode -or $eMsg) {
                        Write-Err2 "Provisioning $os ($eCode): $eMsg"
                    } else {
                        Write-Err2 "Provisioning $os. Detail: $($op.Content)"
                    }
                    return $null
                }
            }

            # 2) Resource GET — returns the tenantId once the directory exists.
            try {
                $g = Invoke-AzRestMethod -Method GET -Path $path
                if ($g -and $g.Content) { try { $jc=$g.Content|ConvertFrom-Json; if ($jc.properties.tenantId) { $newId=$jc.properties.tenantId; Dbg "tenantId from resource GET: $newId" } } catch {} }
            } catch { Dbg "Resource GET error ($k): $($_.Exception.Message)" }
            if ($newId) { break }

            # 3) Directory list — succeeds even when the ARM GET hasn't caught up.
            try {
                $match = Get-AzTenant -ErrorAction SilentlyContinue -WarningAction SilentlyContinue |
                         Where-Object { ($_.Domains -contains $fullName) -or ($_.Name -eq $display) } | Select-Object -First 1
                if ($match) { $newId=$match.Id; Dbg "tenantId from Get-AzTenant: $newId"; break }
            } catch { Dbg "Get-AzTenant poll error ($k): $($_.Exception.Message)" }

            Write-Info "Provisioning... (check $k/36; op=$os)"
            Pump-Sleep 10
        }
    }

    if (-not $newId) { Write-Err2 'Tenant resource was created but its tenantId did not become readable in time. Re-open the app and pick it from the "Existing tenant" list (it usually appears within a few minutes), then Deploy again.'; return $null }
    Write-Ok "Tenant created: $fullName (tenantId $newId)"
    return [pscustomobject]@{ TenantName=$display; TenantId=$newId; Domain=$fullName }
}
#endregion

#region ---------- Deploy ----------
function Deploy-Foundation($target,$starterPack,$includeBg,$includeTa){
    if ($DebugMode) { Write-Info "Deploy engine build 2026-06-09-r11 starting for $($target.Domain)" }
    $tenantDomain=$target.Domain; $tenantShort=($tenantDomain -replace '\.onmicrosoft\.com$',''); $tenantId=$target.TenantId
    Write-Section "Connecting to $tenantDomain via Microsoft Graph"
    $ok=$false
    for ($b=1;$b -le 6 -and -not $ok;$b++){ Write-Info "Bridging Azure sign-in into Graph (attempt $b/6)..."; if (Bridge-Graph $tenantId) { $ok=$true; Write-Ok 'Connected to Graph.' } else { Pump-Sleep 15 } }
    if (-not $ok) { Write-Err2 'Could not connect to Graph for the tenant.'; return }

    $graphAppId='00000003-0000-0000-c000-000000000000'; $graphOpenId='37f7f235-527c-4136-accd-4a02d197296e'; $graphOfflineAccess='7427e0e9-2fba-42fe-b0c0-848c9e6a8182'

    Write-Section 'Waiting for the tenant to accept Graph admin operations'
    $ready=$false
    for ($g=1;$g -le 30;$g++){
        try { Invoke-Graph GET "$GraphBase/v1.0/applications?`$top=1" | Out-Null; $ready=$true; break }
        catch {
            $em = $_.Exception.Message
            Dbg "Readiness probe ${g}: $em"
            # Surface the real reason instead of a blind "still provisioning".
            if ($em -match 'Authentication|Authorization|token|401|403|InvalidAuthenticationToken|expired') {
                Write-Info "Auth not ready ($g/30); re-bridging token... ($em)"
            } else {
                Write-Info "Directory still provisioning ($g/30): $em"
            }
            Pump-Sleep 20
            # Force a fresh token for THIS tenant id (avoids reusing a cached token
            # from a deleted tenant that shared the same name/domain).
            try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
            if (-not (Bridge-Graph $tenantId)) { Write-Info "Re-bridge failed; will retry." }
        }
    }
    if (-not $ready) { Write-Err2 'Tenant not ready for Graph admin ops yet. Wait ~5 min and deploy again (idempotent).'; return }
    Write-Ok 'Tenant ready for Graph operations.'

    # 3a IEF apps
    Write-Section 'IEF apps'
    $iefScopeId=[guid]::NewGuid().ToString()
    $iefApp = Get-OrCreateApp 'IdentityExperienceFramework' @{ displayName='IdentityExperienceFramework'; signInAudience='AzureADMyOrg'
        web=@{ redirectUris=@("https://$tenantShort.b2clogin.com/$tenantDomain") }
        requiredResourceAccess=@(@{ resourceAppId=$graphAppId; resourceAccess=@(@{id=$graphOpenId;type='Scope'},@{id=$graphOfflineAccess;type='Scope'}) })
        api=@{ oauth2PermissionScopes=@(@{ id=$iefScopeId; value='user_impersonation'; type='Admin'; adminConsentDisplayName='Access IdentityExperienceFramework'; adminConsentDescription='Allow access to IEF on behalf of the signed-in user.'; isEnabled=$true }) } }
    $iefAppId=$iefApp.appId
    if (-not $iefAppId) { Write-Err2 'IEF app returned no appId — tenant not fully ready. Deploy again shortly.'; return }
    $es = $iefApp.api.oauth2PermissionScopes | Where-Object { $_.value -eq 'user_impersonation' } | Select-Object -First 1; if ($es){ $iefScopeId=$es.id }
    Invoke-Graph PATCH "$GraphBase/v1.0/applications/$($iefApp.id)" @{ identifierUris=@("https://$tenantDomain/$iefAppId") } | Out-Null
    $iefSpId=New-SpFor $iefAppId
    if (-not $iefSpId) { Write-Warn2 'IEF service principal was not created; retrying the deployment may succeed once the tenant catches up.'; return }
    Write-Ok "IdentityExperienceFramework ready ($iefAppId)"
    $proxyApp = Get-OrCreateApp 'ProxyIdentityExperienceFramework' @{ displayName='ProxyIdentityExperienceFramework'; signInAudience='AzureADMyOrg'; isFallbackPublicClient=$true
        publicClient=@{ redirectUris=@('myapp://auth') }
        requiredResourceAccess=@(@{ resourceAppId=$iefAppId; resourceAccess=@(@{id=$iefScopeId;type='Scope'}) }, @{ resourceAppId=$graphAppId; resourceAccess=@(@{id=$graphOpenId;type='Scope'},@{id=$graphOfflineAccess;type='Scope'}) }) }
    $proxyAppId=$proxyApp.appId; $proxySpId=New-SpFor $proxyAppId
    if (-not $proxySpId) { Write-Warn2 'Proxy IEF service principal was not created; retrying the deployment may succeed once the tenant catches up.'; return }
    Write-Ok "ProxyIdentityExperienceFramework ready ($proxyAppId)"
    $graphSpId=Get-SpId $graphAppId
    if (-not $graphSpId) {
        Write-Warn2 'Microsoft Graph service principal is not yet available; cannot finish delegated consent. Retry after the tenant is fully ready.'
        return
    }
    foreach ($g in @(@($proxySpId,$iefSpId,'user_impersonation'),@($proxySpId,$graphSpId,'openid offline_access'),@($iefSpId,$graphSpId,'openid offline_access'))) {
        try { Invoke-Graph POST "$GraphBase/v1.0/oauth2PermissionGrants" @{ clientId=$g[0]; consentType='AllPrincipals'; resourceId=$g[1]; scope=$g[2] } | Out-Null } catch { Dbg "oauth2PermissionGrant ($($g[2])) skipped: $($_.Exception.Message)" }
    }
    Write-Ok 'Delegated admin consent ensured.'

    # 3b deployer
    Write-Section 'App-only deployer'
    $graphSp = (Invoke-Graph GET "$GraphBase/v1.0/servicePrincipals?`$filter=appId eq '$graphAppId'").value | Select-Object -First 1
    if (-not $graphSp -or -not $graphSp.appRoles) {
        Write-Warn2 'Microsoft Graph service principal/app-role metadata is not yet usable; retrying the deployer setup may succeed.'
        return
    }
    $roleKeyset = ($graphSp.appRoles | Where-Object { $_.value -eq 'TrustFrameworkKeySet.ReadWrite.All' -and $_.allowedMemberTypes -contains 'Application' }).id
    $rolePolicy = ($graphSp.appRoles | Where-Object { $_.value -eq 'Policy.ReadWrite.TrustFramework' -and $_.allowedMemberTypes -contains 'Application' }).id
    if (-not $roleKeyset -or -not $rolePolicy) {
        Write-Warn2 'Microsoft Graph app-role IDs were not resolved; the deployer token may be missing TrustFramework permissions.'
        return
    }
    $deployer = Get-OrCreateApp $DeployerAppName @{ displayName=$DeployerAppName; signInAudience='AzureADMyOrg'; requiredResourceAccess=@(@{ resourceAppId=$graphAppId; resourceAccess=@(@{id=$roleKeyset;type='Role'},@{id=$rolePolicy;type='Role'}) }) }
    $deployerAppId=$deployer.appId
    if (-not $deployerAppId) { Write-Warn2 'Deployer app was not created; cannot continue.'; return }
    $deployerSpId=New-SpFor $deployerAppId
    if (-not $deployerSpId) { Write-Warn2 'Deployer service principal was not created; cannot continue.'; return }
    # A just-created SP may not be replicated yet, so the appRoleAssignment POST can
    # 404 (ResourceNotFound). Retry with backoff and VERIFY each assignment landed —
    # silently skipping this is what makes the app-only token never gain its roles.
    foreach ($rid in @($roleKeyset,$rolePolicy)) {
        $assigned=$false
        for ($a=1; $a -le 8 -and -not $assigned; $a++) {
            try {
                Invoke-Graph POST "$GraphBase/v1.0/servicePrincipals/$deployerSpId/appRoleAssignments" @{ principalId=$deployerSpId; resourceId=$graphSpId; appRoleId=$rid } | Out-Null
                $assigned=$true
            } catch {
                $msg=$_.Exception.Message
                if ($msg -match 'already exists|conflict|Permission being assigned was already assigned') { $assigned=$true; break }
                Dbg "appRoleAssignment $rid attempt $a`: $msg"; Pump-Sleep 3
            }
        }
        if (-not $assigned) { Write-Warn2 "Could not assign Graph role $rid to the deployer (will retry token anyway)." }
    }
    # Confirm both roles are actually present before relying on the app-only token.
    try {
        $have = @((Invoke-Graph GET "$GraphBase/v1.0/servicePrincipals/$deployerSpId/appRoleAssignments").value | ForEach-Object { $_.appRoleId })
        $need = @($roleKeyset,$rolePolicy) | Where-Object { $have -notcontains $_ }
        if ($need) { Write-Warn2 "Deployer is missing $($need.Count) Graph role assignment(s); token may lack permissions." }
        else { Write-Ok 'Deployer Graph roles assigned.' }
    } catch { Dbg "Role-assignment verify failed: $($_.Exception.Message)" }
    $deployerSecret = (Invoke-Graph POST "$GraphBase/v1.0/applications/$($deployer.id)/addPassword" @{ passwordCredential=@{ displayName="deploy-$(Get-Date -Format yyyyMMddHHmmss)" } }).secretText
    Write-Ok "Deployer ready ($deployerAppId)"
    $script:AppToken=$null
    function Get-AppToken2($appId,$secret){ $b=@{client_id=$appId;client_secret=$secret;scope='https://graph.microsoft.com/.default';grant_type='client_credentials'}; for($n=1;$n -le 12;$n++){ try { return (Invoke-RestMethod -Method POST -Uri "https://login.microsoftonline.com/$tenantId/oauth2/v2.0/token" -Body $b -ContentType 'application/x-www-form-urlencoded' -ErrorAction Stop).access_token } catch { Write-Info "Deployer token not ready ($n)..."; Pump-Sleep 5 } }; return $null }
    function Invoke-GA($m,$u,$bytes,$ct){ $h=@{Authorization="Bearer $script:AppToken"}; if($bytes){ return Invoke-RestMethod -Method $m -Uri $u -Headers $h -Body $bytes -ContentType $ct -ErrorAction Stop } else { return Invoke-RestMethod -Method $m -Uri $u -Headers $h -ErrorAction Stop } }
    function Invoke-GAjson($m,$u,$obj){ $h=@{Authorization="Bearer $script:AppToken"}; if($obj){ return Invoke-RestMethod -Method $m -Uri $u -Headers $h -Body ($obj|ConvertTo-Json -Depth 20) -ContentType 'application/json' -ErrorAction Stop } else { return Invoke-RestMethod -Method $m -Uri $u -Headers $h -ErrorAction Stop } }
    Write-Info 'Acquiring app-only token...'
    $script:AppToken = Get-AppToken2 $deployerAppId $deployerSecret
    $cOk=$false; for($n=1;$n -le 30;$n++){ try { Invoke-GAjson GET "$GraphBase/beta/trustFramework/keySets" | Out-Null; $cOk=$true; break } catch { Write-Info "Waiting for deployer permissions to activate ($n)..."; Pump-Sleep 5; $script:AppToken=Get-AppToken2 $deployerAppId $deployerSecret } }
    if ($cOk){ Write-Ok 'App-only token active.' } else { Write-Warn2 'App-only permissions not active yet; keys/policies may fail — deploy again.' }

    # 3c keys
    Write-Section 'Policy keys'
    function Get-KS($id){ try { return Invoke-GAjson GET "$GraphBase/beta/trustFramework/keySets/$id" } catch { return $null } }
    # The FIRST trustFramework write on a brand-new tenant frequently 500s (backend
    # cold-start), which previously left the signing key set missing and then made
    # every policy upload 400. Create the key set with its own retry loop, re-reading
    # it each pass so a 500-that-actually-created doesn't produce a duplicate.
    function Ensure-KeySet($id,$name){
        $ks=Get-KS $id; if($ks){ return $ks }
        for($c=1;$c -le 10;$c++){
            try { $ks=Invoke-GAjson POST "$GraphBase/beta/trustFramework/keySets" @{id=$name}; if($ks){ return $ks } }
            catch { Dbg "keySet create $id attempt $c/10: $($_.Exception.Message)"; if($c -eq 1){ Write-Info "$id backend warming up (new tenants can take 1-2 min); retrying..." } }
            Pump-Sleep 10
            $ks=Get-KS $id; if($ks){ return $ks }
        }
        return $null
    }
    function New-Key($name,$use){
        $id="B2C_1A_$name"
        for($a=1;$a -le 8;$a++){
            $ks=Ensure-KeySet $id $name
            if(-not $ks){ Dbg "New-Key ${id}: key set not ready (attempt $a/8)"; if($a -lt 8){ Pump-Sleep 8; continue }; Write-Err2 "Key ${id}: key set could not be created (backend kept failing)."; return }
            $realId = if($ks.id){ $ks.id } else { $id }
            if($ks.keys -and @($ks.keys).Count -gt 0){ Write-Info "$realId already has a key."; return }
            try { Invoke-GAjson POST "$GraphBase/beta/trustFramework/keySets/$realId/generateKey" @{use=$use;kty='RSA'} | Out-Null; Write-Ok "Key $realId ($use) ready"; return }
            catch {
                $em=$_.Exception.Message; Dbg "generateKey $realId attempt $a/8: $em"
                $chk=Get-KS $realId; if($chk -and $chk.keys -and @($chk.keys).Count -gt 0){ Write-Ok "Key $realId ($use) ready"; return }
                if($a -lt 8){ Pump-Sleep 8 } else { Write-Err2 "generateKey ${realId}: $em" }
            }
        }
    }
    function New-Secret($name,$val,$use){
        $id="B2C_1A_$name"
        for($a=1;$a -le 8;$a++){
            $ks=Ensure-KeySet $id $name
            if(-not $ks){ Dbg "New-Secret ${id}: key set not ready (attempt $a/8)"; if($a -lt 8){ Pump-Sleep 8; continue }; Write-Err2 "Secret ${id}: key set could not be created (backend kept failing)."; return }
            $realId = if($ks.id){ $ks.id } else { $id }
            if($ks.keys -and @($ks.keys).Count -gt 0){ Write-Info "$realId already has a secret."; return }
            try { Invoke-GAjson POST "$GraphBase/beta/trustFramework/keySets/$realId/uploadSecret" @{use=$use;k=$val} | Out-Null; Write-Ok "Manual secret $realId ready"; return }
            catch {
                $em=$_.Exception.Message; Dbg "uploadSecret $realId attempt $a/8: $em"
                $chk=Get-KS $realId; if($chk -and $chk.keys -and @($chk.keys).Count -gt 0){ Write-Ok "Manual secret $realId ready"; return }
                if($a -lt 8){ Pump-Sleep 8 } else { Write-Err2 "uploadSecret ${realId}: $em" }
            }
        }
    }
    New-Key 'TokenSigningKeyContainer' 'sig'; New-Key 'TokenEncryptionKeyContainer' 'enc'
    if ($starterPack -match 'Social') { New-Secret 'FacebookSecret' 'placeholder_replace_with_real_facebook_app_secret' 'sig' }

    # 3d policies
    Write-Section "SUSI starter pack ($starterPack)"
    # The whole starter-pack step is wrapped so ANY unexpected error reports its
    # exact line here instead of bubbling up as a bare "Failed:" with no location.
    try {
        $rawBase = "https://raw.githubusercontent.com/Azure-Samples/active-directory-b2c-custom-policy-starterpack/master/$starterPack"
        $localPack = $null
        if ($script:ScriptDir) { $localPack = Join-Path $script:ScriptDir "StarterPack\$starterPack" }
        $workDir = Join-Path $env:TEMP "b2c-starterpack-$tenantShort"
        New-Item -ItemType Directory -Path $workDir -Force | Out-Null

        # IEF/Proxy app IDs must exist before substitution; without them every
        # policy would upload with broken AppId references.
        $safeIef   = [string]$iefAppId
        $safeProxy = [string]$proxyAppId
        if ([string]::IsNullOrWhiteSpace($safeIef) -or [string]::IsNullOrWhiteSpace($safeProxy)) {
            Write-Err2 "IEF/Proxy app IDs unavailable (ief='$safeIef' proxy='$safeProxy'); cannot upload policies. Deploy again once the tenant is fully ready."
            return
        }
        Dbg "Policy substitution IDs: tenant=$tenantDomain ief=$safeIef proxy=$safeProxy"

        $prevProgress = $ProgressPreference; $ProgressPreference = 'SilentlyContinue'
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}
        try {
            foreach ($f in 'TrustFrameworkBase.xml','TrustFrameworkLocalization.xml','TrustFrameworkExtensions.xml','SignUpOrSignin.xml','ProfileEdit.xml','PasswordReset.xml') {
                $critical = ($f -eq 'TrustFrameworkBase.xml' -or $f -eq 'TrustFrameworkExtensions.xml')
                try {
                    $dest = Join-Path $workDir $f
                    $got  = $false
                    try {
                        Invoke-WebRequest "$rawBase/$f" -OutFile $dest -UseBasicParsing -ErrorAction Stop
                        $got = $true
                    } catch {
                        Dbg "Download failed for ${f}: $($_.Exception.Message)"
                        if ($localPack) {
                            $lf = Join-Path $localPack $f
                            if (Test-Path $lf) { Copy-Item $lf $dest -Force; $got = $true; Write-Warn2 "Download failed for $f; using bundled copy." }
                        }
                    }
                    if (-not $got) {
                        if ($critical) { Write-Err2 "Critical policy file $f could not be downloaded or found locally; aborting policy upload."; return }
                        Write-Warn2 "Skipping optional policy file $f."; continue
                    }

                    # Coerce content to an explicit string so the substitution and
                    # the .TrimStart/.Substring calls below can never hit $null.
                    $raw = ''
                    if (Test-Path $dest) { $tmp = Get-Content $dest -Raw -ErrorAction SilentlyContinue; if ($null -ne $tmp) { $raw = [string]$tmp } }
                    if ([string]::IsNullOrWhiteSpace($raw) -and $localPack) {
                        $lf2 = Join-Path $localPack $f
                        if (Test-Path $lf2) { $tmp = Get-Content $lf2 -Raw -ErrorAction SilentlyContinue; if ($null -ne $tmp) { $raw = [string]$tmp; Write-Warn2 "Downloaded $f was empty; using bundled copy." } }
                    }
                    if ([string]::IsNullOrWhiteSpace($raw)) {
                        if ($critical) { Write-Err2 "Critical policy file $f is empty; aborting policy upload."; return }
                        Write-Warn2 "Policy file $f is empty; skipping."; continue
                    }

                    $xml = [string]($raw -replace 'yourtenant\.onmicrosoft\.com',$tenantDomain -replace 'IdentityExperienceFrameworkAppId',$safeIef -replace 'ProxyIdentityExperienceFrameworkAppId',$safeProxy)
                    if ([string]::IsNullOrWhiteSpace($xml)) { Write-Warn2 "Policy file $f produced empty content after substitution; skipping."; continue }
                    $xml = $xml.TrimStart([char]0xFEFF,[char]0xFFFE)
                    $lt = $xml.IndexOf('<?xml'); if ($lt -lt 0) { $lt = $xml.IndexOf('<') }; if ($lt -gt 0) { $xml = $xml.Substring($lt) }

                    $pm = [regex]::Match($xml,'PolicyId="([^"]+)"')
                    if ($pm.Success) {
                        $polId = $pm.Groups[1].Value
                        $uri   = "$GraphBase/beta/trustFramework/policies/$polId/" + '$value'
                        $bytes = (New-Object System.Text.UTF8Encoding($false)).GetBytes($xml)
                        # Uploads can 500/400 for a while after the key sets and the
                        # parent (BasePolicy) land — the backend needs time to index
                        # the dependency before a child policy validates. Retry
                        # patiently (this can take 1-2 min on a brand-new tenant).
                        $uploaded = $false
                        for ($u=1; $u -le 8 -and -not $uploaded; $u++) {
                            try { Invoke-GA PUT $uri $bytes 'application/xml' | Out-Null; Write-Ok "Uploaded $polId"; $uploaded = $true }
                            catch {
                                $uem = $_.Exception.Message
                                Dbg "Upload $polId attempt $u/8: $uem"
                                if ($u -eq 1) { Write-Info "$polId not accepted yet (dependency propagating); retrying..." }
                                if ($u -lt 8) { Pump-Sleep 15 } else { Write-Err2 "Upload ${polId}: $uem" }
                            }
                        }
                        if (-not $uploaded -and $critical) { Write-Err2 "Critical policy $polId failed to upload; later policies depend on it. Re-run Deploy in a minute (idempotent) — the backend was still warming up."; return }
                    } else {
                        Write-Warn2 "No PolicyId found in $f; skipping."
                    }
                } catch {
                    Write-Err2 "Error processing $f at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"
                    if ($critical) { return }
                }
            }
        } finally { $ProgressPreference = $prevProgress }
    } catch {
        Write-Err2 "Starter-pack step failed at line $($_.InvocationInfo.ScriptLineNumber): $($_.Exception.Message)"
        return
    }

    # 3e breakglass
    if ($includeBg) {
        Write-Section 'Breakglass admin'
        $upn="$BreakglassPrefix@$tenantDomain"
        $ex = (Invoke-Graph GET "$GraphBase/v1.0/users?`$filter=userPrincipalName eq '$upn'").value | Select-Object -First 1
        if ($ex) { Write-Info "Breakglass $upn already exists." }
        else {
            Add-Type -AssemblyName System.Web -ErrorAction SilentlyContinue
            try { $pwd=[System.Web.Security.Membership]::GeneratePassword(24,6) } catch { $set=(33..126|%{[char]$_}); $pwd=-join(1..24|%{$set|Get-Random}) }
            try {
                $u=Invoke-Graph POST "$GraphBase/v1.0/users" @{ accountEnabled=$true; displayName='Break Glass (Emergency Admin)'; mailNickname=$BreakglassPrefix; userPrincipalName=$upn; passwordProfile=@{password=$pwd;forceChangePasswordNextSignIn=$false} }
                $gaT='62e90394-69f5-4237-9190-012177145e10'
                $ga=(Invoke-Graph GET "$GraphBase/v1.0/directoryRoles").value | Where-Object roleTemplateId -eq $gaT | Select-Object -First 1
                if(-not $ga){ $ga=Invoke-Graph POST "$GraphBase/v1.0/directoryRoles" @{ roleTemplateId=$gaT } }
                Invoke-Graph POST "$GraphBase/v1.0/directoryRoles/$($ga.id)/members/`$ref" @{ '@odata.id'="$GraphBase/v1.0/directoryObjects/$($u.id)" } | Out-Null
                Write-Ok 'Breakglass created + Global Admin.'
                Log "    UPN:      $upn" 'mag'; Log "    Password: $pwd  (shown once — store it now)" 'mag'
                [System.Windows.Forms.Clipboard]::SetText("$upn`n$pwd")
                Write-Info 'Credentials copied to clipboard. Store in your vault and exclude from Conditional Access.'
            } catch { Write-Err2 "Breakglass: $($_.Exception.Message)" }
        }
    }

    # 3f test app
    if ($includeTa) {
        Write-Section 'Test app (jwt.ms)'
        $ta = Get-OrCreateApp 'B2C-Test-WebApp' @{ displayName='B2C-Test-WebApp'; signInAudience='AzureADandPersonalMicrosoftAccount'
            web=@{ redirectUris=@('https://jwt.ms'); implicitGrantSettings=@{ enableIdTokenIssuance=$true; enableAccessTokenIssuance=$false } }
            requiredResourceAccess=@(@{ resourceAppId=$graphAppId; resourceAccess=@(@{id=$graphOpenId;type='Scope'},@{id=$graphOfflineAccess;type='Scope'}) }) }
        New-SpFor $ta.appId | Out-Null; Write-Ok "Test app ready ($($ta.appId)) -> https://jwt.ms"
    }

    Write-Section 'Done'
    Write-Ok "Foundation deployed to $tenantDomain"
    Write-Info "Test: portal -> $tenantDomain -> Identity Experience Framework -> B2C_1A_signup_signin -> Run now."
}

# Runs the create+deploy workload on a background STA runspace so the UI never
# freezes. Worker logs by enqueuing to a thread-safe queue; a UI Timer drains it.
function Start-DeployWork {
    # Pull the existing logic functions verbatim (full source via AST) so we don't
    # duplicate them. UI-coupled infra (Log/Pump-Sleep/Spin/Dbg) is redefined below
    # as background-safe versions that the pulled functions will resolve to.
    $names = 'Write-Section','Write-Ok','Write-Info','Write-Warn2','Write-Err2',
             'Invoke-Graph','Get-AppByName','Get-OrCreateApp','Get-SpId','New-SpFor',
             'Bridge-Graph','New-B2CTenant','Deploy-Foundation'
    $defs = ($names | ForEach-Object { (Get-Command $_).ScriptBlock.Ast.Extent.Text }) -join "`r`n"

    $bg = @'
function Log($text,$kind='info'){ $Work.Q.Enqueue([pscustomobject]@{ t=$text; k=$kind }) }
function Pump-Sleep([int]$seconds){ if($seconds -gt 0){ Start-Sleep -Seconds $seconds } }
function Spin($on){}
function Dbg($m){ if($DebugMode){ $Work.Q.Enqueue([pscustomobject]@{ t="(debug) $m"; k='info' }) } }
'@
    $main = @'
$DebugMode = [bool]$Work.DebugMode
if ($DebugMode) { Log "B2C deploy worker build 2026-06-09-r11 (DEBUG mode)" 'ok' }
$GraphBase='https://graph.microsoft.com'
$DeployerAppName=$Work.DeployerAppName
$BreakglassPrefix=$Work.BreakglassPrefix
$script:ScriptDir=$Work.ScriptDir
Import-Module Az.Accounts,Az.Resources,Az.Storage,Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
# Load the FULL Az context (incl. subscriptions) exported by the UI thread.
# A fresh runspace does not share the in-memory context/subscription cache, so
# without this Set-AzContext -Subscription fails with "valid tenant/subscription".
if ($Work.CtxFile -and (Test-Path $Work.CtxFile)) {
    try { Import-AzContext -Path $Work.CtxFile -ErrorAction Stop | Out-Null; Log "Az context imported into worker." 'info' }
    catch { Log "Could not import Az context: $($_.Exception.Message)" 'warn' }
} else {
    Log "No Az context file was provided to the worker (CtxFile='$($Work.CtxFile)')." 'warn'
}
$wctx = Get-AzContext -ErrorAction SilentlyContinue
if (-not $wctx) {
    Log 'Azure context not available in worker. Click "Sign in to Azure" again, then retry Deploy.' 'err'
    $Work.Ok=$false; $Work.Done=$true; return
}
try { $wsubs = @(Get-AzSubscription -ErrorAction SilentlyContinue -WarningAction SilentlyContinue); Log "Worker sees $($wsubs.Count) subscription(s); context tenant=$($wctx.Tenant.Id)." 'info' } catch { Log "Worker Get-AzSubscription failed: $($_.Exception.Message)" 'warn' }
try {
    $target=$null
    if ($Work.ThemeOnly) {
        # Update an existing tenant's theme only — no foundation deploy.
        $target = [pscustomobject]@{ TenantName=$Work.TargetName; TenantId=$Work.TargetTenantId; Domain=$Work.TargetDomain }
        Log "Updating theme on existing tenant $($target.Domain)" 'sec'
    }
    elseif ($Work.Create) {
        $target = New-B2CTenant $Work.SubId $Work.Name $Work.Display $Work.Rg $Work.Region $Work.Country $Work.DataLoc $Work.Sku
    } else {
        $target = [pscustomobject]@{ TenantName=$Work.TargetName; TenantId=$Work.TargetTenantId; Domain=$Work.TargetDomain }
    }
    if ($target) {
        if (-not $Work.ThemeOnly) {
            Deploy-Foundation $target $Work.Pack $Work.Bg $Work.Ta
        }
        $Work.Ok=$true

        # Theme step — runs HERE in the same runspace, reusing the Azure sign-in.
        # No separate window, no second device-code login, and no console
        # tenant/subscription prompts: the theme engine is dot-sourced as a library
        # and called with -UseCurrentContext (which forbids any interactive
        # Connect-AzAccount / tenant / subscription selection). It reuses the same
        # deterministic storage account and idempotent branding/policies, so an
        # existing tenant is UPDATED in place — nothing is duplicated.
        if ($Work.ApplyTheme -and $target.TenantId) {
            try {
                $themeScript = $Work.ThemeEnginePath
                if (-not $themeScript -or -not (Test-Path $themeScript)) { $themeScript = Join-Path $script:ScriptDir 'Set-B2C-Monokai.ps1' }
                if (-not (Test-Path $themeScript)) {
                    Log "Theme engine could not be loaded (embedded extraction failed and no on-disk copy present)." 'err'
                } else {
                    $B2CThemeAsLibrary = $true
                    . $themeScript
                    $script:ScriptDir = $Work.ScriptDir   # keep backups in the app folder, not the temp engine dir
                    # Redirect the engine's console writers into the GUI log pane.
                    function Write-Section($t){ Log $t 'sec' }
                    function Write-Ok($t){ Log $t 'ok' }
                    function Write-Info($t){ Log $t 'info' }
                    function Write-Warn2($t){ Log $t 'warn' }
                    function Write-Err2($t){ Log $t 'err' }
                    function Dbg($m){ if($DebugMode){ Log "(debug) $m" 'info' } }
                    function Pump-Sleep([int]$s){ if($s -gt 0){ Start-Sleep -Seconds $s } }
                    $themeSub = $null; try { $themeSub = $Work.ThemeSubId } catch {}
                    Invoke-B2CTheme -UseCurrentContext `
                        -TenantId $target.TenantId -TenantDomain $target.Domain `
                        -SubscriptionId $themeSub -CompanyName $Work.Brand -Palette $Work.Palette
                }
            } catch { Log "Theme step failed: $($_.Exception.Message)" 'err'; if ($Work.ThemeOnly) { $Work.Ok=$false } }
        }
    } else { $Work.Ok=$false }
} catch {
    Log "Failed: $($_.Exception.Message)" 'err'
    $stk = $_.ScriptStackTrace
    if ($stk) { foreach ($ln in ($stk -split "`n")) { Log "  at $ln" 'err' } }
    $pos = $_.InvocationInfo.PositionMessage
    if ($pos) { foreach ($ln in ($pos -split "`n")) { Log "  $ln" 'err' } }
    $Work.Ok=$false
}
finally { $Work.Done=$true }
'@
    $workerText = $bg + "`r`n" + $defs + "`r`n" + $main

    # Export the full Az context (with subscriptions) to a temp file the worker
    # runspace will import. This is the reliable way to move Az auth across runspaces.
    $script:CtxFile = Join-Path $env:TEMP "b2c-azctx-$([guid]::NewGuid().ToString('N')).json"
    try { Save-AzContext -Path $script:CtxFile -Force -ErrorAction Stop | Out-Null; $script:Work.CtxFile = $script:CtxFile }
    catch { Dbg "Save-AzContext failed: $($_.Exception.Message)"; $script:Work.CtxFile = $null }

    $script:Rs = [runspacefactory]::CreateRunspace()
    $script:Rs.ApartmentState = 'STA'
    $script:Rs.ThreadOptions  = 'ReuseThread'
    $script:Rs.Open()
    $script:Rs.SessionStateProxy.SetVariable('Work', $script:Work)
    $script:Ps = [powershell]::Create()
    $script:Ps.Runspace = $script:Rs
    [void]$script:Ps.AddScript($workerText)
    $script:Async = $script:Ps.BeginInvoke()

    $script:Timer = New-Object System.Windows.Forms.Timer
    $script:Timer.Interval = 120
    $script:Timer.Add_Tick({
        $item = $null
        while ($script:Work.Q.TryDequeue([ref]$item)) { Log $item.t $item.k }
        if ($script:Work.Done) {
            $script:Timer.Stop()
            $i2 = $null
            while ($script:Work.Q.TryDequeue([ref]$i2)) { Log $i2.t $i2.k }
            Spin $false; $btnDeploy.Enabled=$true; $btnSignIn.Enabled=$true; $btnSwitch.Enabled=$true
            & $script:UpdateThemeBtn
            try { $script:Ps.EndInvoke($script:Async) } catch { Dbg "EndInvoke: $($_.Exception.Message)" }
            try { $script:Ps.Dispose() } catch {}
            try { $script:Rs.Close(); $script:Rs.Dispose() } catch {}
            if ($script:CtxFile -and (Test-Path $script:CtxFile)) { try { Remove-Item $script:CtxFile -Force -ErrorAction SilentlyContinue } catch {} }
            if ($script:Work.Ok) {
                $msg = if ($script:Work.ThemeOnly) { 'Theme updated on the selected tenant. See the log for details.' }
                       elseif ($script:Work.ApplyTheme) { 'Foundation deployed and theme applied. See the log for details.' }
                       else { 'Foundation deployment finished. See the log for details.' }
                [System.Windows.Forms.MessageBox]::Show($msg,'Done','OK','Information') | Out-Null
            } else {
                $emsg = if ($script:Work.ThemeOnly) { 'Theme update finished with errors. See the log.' } else { 'Deployment finished with errors. See the log.' }
                [System.Windows.Forms.MessageBox]::Show($emsg,'B2C Deploy','OK','Warning') | Out-Null
            }
            $script:Timer.Dispose()
        }
    })
    $script:Timer.Start()
}

$btnDeploy.Add_Click({
    # Validate inputs on the UI thread before launching the background worker.
    if ($chkCreate.Checked) {
        if (-not $cmbSub.SelectedItem) { Write-Err2 'Pick a subscription.'; return }
        if ($txtName.Text.Trim() -notmatch '^[a-zA-Z0-9]{1,60}$') { Write-Err2 'Tenant name must be 1-60 letters/digits.'; return }
    } elseif (-not $cmbTenant.SelectedItem) {
        Write-Err2 'Select a tenant or check "Create a NEW tenant".'; return
    }

    $btnDeploy.Enabled=$false; $btnSignIn.Enabled=$false; $btnSwitch.Enabled=$false; $btnThemeOnly.Enabled=$false; Spin $true

    $homeTenantId = $null
    try { $homeTenantId = (Get-AzContext).Tenant.Id } catch {}

    $script:Work = [hashtable]::Synchronized(@{
        Q   = New-Object System.Collections.Concurrent.ConcurrentQueue[object]
        Done=$false; Ok=$false
        Create=[bool]$chkCreate.Checked
        Pack=[string]$cmbPack.SelectedItem; Bg=[bool]$chkBg.Checked; Ta=[bool]$chkTa.Checked
        DeployerAppName=$DeployerAppName; BreakglassPrefix=$BreakglassPrefix; ScriptDir=$script:ScriptDir; ThemeEnginePath=$script:ThemeEnginePath; DebugMode=[bool]$script:DebugMode
        HomeTenantId=$homeTenantId
    })
    if ($chkCreate.Checked) {
        $d=$txtDisplay.Text.Trim(); if(-not $d){ $d=$txtName.Text.Trim() }
        $script:Work.SubId   = $script:SubMap[$cmbSub.SelectedItem]
        $script:Work.SubTenantId = $script:SubTenantMap[$cmbSub.SelectedItem]
        $script:Work.Name    = $txtName.Text.Trim()
        $script:Work.Display = $d
        $script:Work.Rg      = $txtRg.Text.Trim()
        $script:Work.Region  = $txtRegion.Text.Trim()
        $script:Work.Country = $txtCountry.Text.Trim()
        $script:Work.DataLoc = [string]$cmbData.SelectedItem
        $script:Work.Sku     = [string]$cmbSku.SelectedItem
    } else {
        $tt = $script:TenantMap[$cmbTenant.SelectedItem]
        if (-not (Ensure-TenantGraphAccess $tt.TenantId ($tt.Domain))) {
            Spin $false; $btnDeploy.Enabled=$true; $btnSignIn.Enabled=$true; $btnSwitch.Enabled=$true
            & $script:UpdateThemeBtn
            Write-Err2 'Cannot reach Microsoft Graph for that tenant — aborted. Try "Switch account" into the tenant admin, then retry.'
            return
        }
        $script:Work.TargetName     = $tt.TenantName
        $script:Work.TargetTenantId = $tt.TenantId
        $script:Work.TargetDomain   = $tt.Domain
    }

    # Theme settings (applied in-worker after a successful deploy — same session,
    # same sign-in, no new window, no prompts).
    $script:Work.ApplyTheme = [bool]$chkTheme.Checked
    $script:Work.Palette    = [string]$cmbPalette.SelectedItem
    $brand = $txtBrand.Text.Trim()
    if (-not $brand) {
        if ($chkCreate.Checked) { $brand = $txtDisplay.Text.Trim(); if (-not $brand) { $brand = $txtName.Text.Trim() } }
        elseif ($script:TenantMap[$cmbTenant.SelectedItem]) { $brand = $script:TenantMap[$cmbTenant.SelectedItem].TenantName }
    }
    if (-not $brand) { $brand = 'My B2C' }
    $script:Work.Brand = $brand
    if ($cmbSub.SelectedItem) { $script:Work.ThemeSubId = $script:SubMap[$cmbSub.SelectedItem] }

    # The theme step hosts assets in a Storage account whose shared-key access may be
    # disabled by policy, forcing Azure AD uploads that can need an interactive (MFA)
    # storage token. Pre-authorize it on the UI thread (visible device code) so the
    # background worker can upload silently.
    if ($chkTheme.Checked) {
        $hostSubTid = if ($cmbSub.SelectedItem -and $script:SubTenantMap[$cmbSub.SelectedItem]) { $script:SubTenantMap[$cmbSub.SelectedItem] } else { try { (Get-AzContext).Tenant.Id } catch { $null } }
        $hostSubLbl = if ($cmbSub.SelectedItem) { [string]$cmbSub.SelectedItem } else { 'the hosting subscription' }
        if ($hostSubTid -and -not (Ensure-StorageAccess $hostSubTid $hostSubLbl)) {
            Spin $false; $btnDeploy.Enabled=$true; $btnSignIn.Enabled=$true; $btnSwitch.Enabled=$true
            & $script:UpdateThemeBtn
            Write-Err2 'Cannot reach Azure Storage for hosting — aborted. Try "Switch account" into an account with storage access, then retry.'
            return
        }
    }

    try { Start-DeployWork }
    catch {
        Spin $false; $btnDeploy.Enabled=$true; $btnSignIn.Enabled=$true; $btnSwitch.Enabled=$true
        & $script:UpdateThemeBtn
        Write-Err2 "Could not start deployment: $($_.Exception.Message)"
    }
})

# Theme-only: re-theme / update the SELECTED existing tenant in place. Skips the whole
# foundation deploy and runs ONLY the theme step (which reuses the same deterministic
# storage account and idempotent branding/policies — updating, never duplicating).
$btnThemeOnly.Add_Click({
    if ($chkCreate.Checked -or -not $cmbTenant.SelectedItem) {
        Write-Err2 'Select an existing tenant (uncheck "Create a NEW tenant") to apply or update its theme.'; return
    }
    $tt = $script:TenantMap[$cmbTenant.SelectedItem]
    if (-not $tt) { Write-Err2 'Could not resolve the selected tenant.'; return }

    $btnDeploy.Enabled=$false; $btnSignIn.Enabled=$false; $btnSwitch.Enabled=$false; $btnThemeOnly.Enabled=$false; Spin $true

    if (-not (Ensure-TenantGraphAccess $tt.TenantId ($tt.Domain))) {
        Spin $false; $btnDeploy.Enabled=$true; $btnSignIn.Enabled=$true; $btnSwitch.Enabled=$true
        & $script:UpdateThemeBtn
        Write-Err2 'Cannot reach Microsoft Graph for that tenant — theme update aborted. Try "Switch account" into the tenant admin, then retry.'
        return
    }

    # Pre-authorize the storage data-plane token (visible device code) so the worker
    # can upload theme assets silently even when shared-key access is disabled.
    $hostSubTid = if ($cmbSub.SelectedItem -and $script:SubTenantMap[$cmbSub.SelectedItem]) { $script:SubTenantMap[$cmbSub.SelectedItem] } else { $null }
    if (-not $hostSubTid) { try { $hostSubTid = (Get-AzContext).Tenant.Id } catch {} }
    $hostSubLbl = if ($cmbSub.SelectedItem) { [string]$cmbSub.SelectedItem } else { 'the hosting subscription' }
    if ($hostSubTid -and -not (Ensure-StorageAccess $hostSubTid $hostSubLbl)) {
        Spin $false; $btnDeploy.Enabled=$true; $btnSignIn.Enabled=$true; $btnSwitch.Enabled=$true
        & $script:UpdateThemeBtn
        Write-Err2 'Cannot reach Azure Storage for hosting — theme update aborted. Try "Switch account" into an account with storage access, then retry.'
        return
    }

    $homeTenantId = $null
    try { $homeTenantId = (Get-AzContext).Tenant.Id } catch {}

    $brand = $txtBrand.Text.Trim()
    if (-not $brand) { $brand = $tt.TenantName }
    if (-not $brand) { $brand = 'My B2C' }

    $script:Work = [hashtable]::Synchronized(@{
        Q   = New-Object System.Collections.Concurrent.ConcurrentQueue[object]
        Done=$false; Ok=$false
        ThemeOnly=$true; ApplyTheme=$true
        DeployerAppName=$DeployerAppName; BreakglassPrefix=$BreakglassPrefix; ScriptDir=$script:ScriptDir; ThemeEnginePath=$script:ThemeEnginePath; DebugMode=[bool]$script:DebugMode
        HomeTenantId=$homeTenantId
        TargetName=$tt.TenantName; TargetTenantId=$tt.TenantId; TargetDomain=$tt.Domain
        Palette=[string]$cmbPalette.SelectedItem; Brand=$brand
    })
    if ($cmbSub.SelectedItem) { $script:Work.ThemeSubId = $script:SubMap[$cmbSub.SelectedItem] }

    try { Start-DeployWork }
    catch {
        Spin $false; $btnDeploy.Enabled=$true; $btnSignIn.Enabled=$true; $btnSwitch.Enabled=$true
        & $script:UpdateThemeBtn
        Write-Err2 "Could not start theme update: $($_.Exception.Message)"
    }
})
#endregion

function Resolve-EmbeddedThemeEngine {
    # The B2C theme engine is embedded below (base64) so this GUI is fully self-
    # contained and needs no external Set-B2C-Monokai.ps1 on disk. It is decoded once
    # to a temp .ps1 that the background worker dot-sources as a library.
    try {
        $b64 = @'
PCMNCi5TWU5PUFNJUw0KICAgIFBlcnNvbmFsaXplIGFuIEF6dXJlIEFEIEIyQyB0ZW5hbnQgdG9wLXRvLWJvdHRvbSBpbiB0aGUgTW9ub2thaSB0aGVtZToN
CiAgICBjb21wYW55IGJyYW5kaW5nLCB1c2VyIGZsb3dzLCBBTkQgY3VzdG9tIHBvbGljaWVzIC0gYWxsIGZyb20gb25lIHNjcmlwdC4NCg0KLkRFU0NSSVBU
SU9ODQogICAgU2libGluZyB0byBEZXBsb3ktQjJDLUdVSS5wczEgLyBEZWxldGUtQjJDLnBzMS4gUmV1c2VzIHRoZSBzYW1lIGVuZ2luZToNCiAgICBkZXZp
Y2UtY29kZSBBenVyZSBzaWduLWluIC0+IEF6LT5HcmFwaCB0b2tlbiBicmlkZ2UgLT4gYW4gYXBwLW9ubHkgImRlcGxveWVyIg0KICAgIGFwcCAoY2xpZW50
IGNyZWRlbnRpYWxzKSBmb3IgcHJpdmlsZWdlZCB3cml0ZXMuDQoNCiAgICBJdCBkb2VzIHRocmVlIHRoaW5ncywgZW5kIHRvIGVuZDoNCg0KICAgICAgMS4g
R2VuZXJhdGVzIGEgZnVsbCBNb25va2FpIGFzc2V0IHNldCBsb2NhbGx5IChubyBleHRlcm5hbCBkZXBzKToNCiAgICAgICAgIGEgc3R5bGVzaGVldCB0aGF0
IHRhcmdldHMgdGhlIEIyQyBET00sIGZvdXIgY3VzdG9tLXBhZ2UgSFRNTCB0ZW1wbGF0ZXMNCiAgICAgICAgIChlYWNoIHdpdGggPGRpdiBpZD0iYXBpIj48
L2Rpdj4pLCBhIHRleHR1cmVkIGJhY2tncm91bmQsIGEgd29yZG1hcmsNCiAgICAgICAgIGJhbm5lciwgc3F1YXJlIGxvZ29zIGFuZCBhIGZhdmljb24gKFN5
c3RlbS5EcmF3aW5nKS4NCg0KICAgICAgMi4gSG9zdHMgdGhvc2UgYXNzZXRzIG9uIGEgYnJhbmQtbmV3IEF6dXJlIEJsb2IgU3RvcmFnZSAqc3RhdGljIHdl
YnNpdGUqDQogICAgICAgICB3aXRoIENPUlMgZW5hYmxlZCAoY3VzdG9tIHBvbGljaWVzIGFuZCBjdXN0b20gdXNlci1mbG93IGxheW91dHMgY2FuIG9ubHkN
CiAgICAgICAgIGxvYWQgSFRNTC9DU1MgZnJvbSBhIENPUlMtZW5hYmxlZCBvcmlnaW4pLiBQYXNzIC1Bc3NldEJhc2VVcmwgdG8gcmV1c2UgYW4NCiAgICAg
ICAgIGV4aXN0aW5nIGVuZHBvaW50IGFuZCBza2lwIHByb3Zpc2lvbmluZy4NCg0KICAgICAgMy4gQXBwbGllcyB0aGUgdGhlbWUgYWNyb3NzIHRoZSB0ZW5h
bnQ6DQogICAgICAgICAtIENvbXBhbnkgYnJhbmRpbmcgKGNvbG9ycywgaW1hZ2VzLCBzaWduSW5QYWdlVGV4dCArIGN1c3RvbUNTUykgdmlhDQogICAgICAg
ICAgIE1pY3Jvc29mdCBHcmFwaC4gVGhpcyByZXN0eWxlcyB0aGUgbmF0aXZlIHBhZ2VzIEFORCBldmVyeSB1c2VyIGZsb3cuDQogICAgICAgICAtIFVzZXIg
Zmxvd3M6IGVudW1lcmF0ZWQgYW5kIGNvbmZpcm1lZCAodGhleSBpbmhlcml0IGNvbXBhbnkgYnJhbmRpbmcpLg0KICAgICAgICAgLSBDdXN0b20gcG9saWNp
ZXM6IHRoZSBUcnVzdEZyYW1ld29ya0V4dGVuc2lvbnMgcG9saWN5IGlzIHBhdGNoZWQgc28gdGhlDQogICAgICAgICAgIHBhZ2UgQ29udGVudERlZmluaXRp
b25zIExvYWRVcmkgcG9pbnQgYXQgdGhlIGhvc3RlZCBNb25va2FpIHRlbXBsYXRlcy4NCiAgICAgICAgICAgVGhlIG9yaWdpbmFsIGlzIGJhY2tlZCB1cCBm
aXJzdCBhbmQgdGhlIGVkaXQgaXMgaWRlbXBvdGVudCAobWFya2VyDQogICAgICAgICAgIGd1YXJkZWQpLg0KDQouTk9URVMNCiAgICAtIFdpbmRvd3MgKyBQ
b3dlclNoZWxsIDcgKHB3c2gpIHJlY29tbWVuZGVkOyBwYXJzZXMgdW5kZXIgNS4xLg0KICAgIC0gUmVxdWlyZXM6IEF6LkFjY291bnRzLCBBei5SZXNvdXJj
ZXMsIEF6LlN0b3JhZ2UsIE1pY3Jvc29mdC5HcmFwaC5BdXRoZW50aWNhdGlvbg0KICAgICAgKHRoZSBzY3JpcHQgb2ZmZXJzIHRvIGluc3RhbGwgbWlzc2lu
ZyBvbmVzKS4NCiAgICAtIFlvdSBtdXN0IGJlIEdsb2JhbCBBZG1pbmlzdHJhdG9yIGluIHRoZSB0YXJnZXQgQjJDIHRlbmFudCwgYW5kIGhhdmUgYWNjZXNz
DQogICAgICB0byBhbiBBenVyZSBzdWJzY3JpcHRpb24gdG8gaG9zdCB0aGUgYXNzZXRzIChpdCBjYW4gbGl2ZSBpbiBhbnkgdGVuYW50IC0gdGhlDQogICAg
ICBCMkMgcG9saWNpZXMganVzdCBuZWVkIGEgcHVibGljLCBDT1JTLWVuYWJsZWQgVVJMKS4NCiAgICAtIFJlLXJ1bm5hYmxlOiBldmVyeSBzdGVwIGlzIGlk
ZW1wb3RlbnQuIFRoZSBzdG9yYWdlIGFjY291bnQgbmFtZSBpcyBkZXJpdmVkDQogICAgICBkZXRlcm1pbmlzdGljYWxseSBmcm9tIHRoZSB0ZW5hbnQgaWQs
IHNvIHJlLXJ1bm5pbmcgUkVVU0VTIHRoZSBzYW1lIGFjY291bnQNCiAgICAgIChpbnN0ZWFkIG9mIGNyZWF0aW5nIGEgbmV3IGIyY21vbm9rYWk8cmFuZG9t
PiBvbmUgZWFjaCB0aW1lIGFuZCBvcnBoYW5pbmcgdGhlDQogICAgICBvbGQpLiBQYXNzIC1TdG9yYWdlQWNjb3VudE5hbWUgdG8gcGluIGEgc3BlY2lmaWMg
bmFtZSwgb3IgLUNsZWFudXBPbGRTdG9yYWdlDQogICAgICB0byBkZWxldGUgbGVmdG92ZXIgYjJjbW9ub2thaSogYWNjb3VudHMgZnJvbSBlYXJsaWVyIHJh
bmRvbS1uYW1lZCBydW5zLg0KICAgICAgVXNlIC1EcnlSdW4gdG8gcHJldmlldyB3aXRoIHplcm8gc2lkZSBlZmZlY3RzIChnZW5lcmF0ZXMgYXNzZXRzIGxv
Y2FsbHksDQogICAgICBwcmludHMgdGhlIHBsYW4sIHdyaXRlcyB0aGUgcHJvcG9zZWQgRXh0ZW5zaW9ucyBYTUwgdG8gZGlzaywgYW5kIGNoYW5nZXMNCiAg
ICAgIG5vdGhpbmcgaW4gQXp1cmUgb3IgdGhlIHRlbmFudCkuDQogICAgLSBSb2J1c3QgZXJyb3JzOiBhbnkgZmFpbHVyZSBpcyBjYXVnaHQgYW5kIHJlcG9y
dGVkIGluIGZ1bGwgLSBIVFRQIHN0YXR1cywgdGhlDQogICAgICBHcmFwaCByZXNwb25zZSBib2R5ICh0aGUgSlNPTiBQb3dlclNoZWxsIG5vcm1hbGx5IGhp
ZGVzKSwgdGhlIGZhaWxpbmcgbGluZQ0KICAgICAgYW5kIGEgc3RhY2sgdHJhY2UgLSB0byB0aGUgY29uc29sZSBhbmQgJVRFTVAlXGIyYy1tb25va2FpLWRl
YnVnLmxvZy4gT24gYW4NCiAgICAgIGVycm9yIHRoZSB3aW5kb3cgc3RheXMgb3BlbjsgcGFzcyAtUGF1c2UgdG8gYWxzbyBwYXVzZSBvbiBzdWNjZXNzLCBv
cg0KICAgICAgLURlYnVnTW9kZSBmb3IgdmVyYm9zZSBzdGVwLWJ5LXN0ZXAgZGlhZ25vc3RpY3MuDQoNCi5FWEFNUExFDQogICAgcHdzaCAtRmlsZSAuXFNl
dC1CMkMtTW9ub2thaS5wczEgLUNvbXBhbnlOYW1lICJDb250b3NvIiAtVGVuYW50SWQgPGIyYy10ZW5hbnQtZ3VpZD4NCg0KLkVYQU1QTEUNCiAgICBwd3No
IC1GaWxlIC5cU2V0LUIyQy1Nb25va2FpLnBzMSAtQ29tcGFueU5hbWUgIkNvbnRvc28iIC1EcnlSdW4NCiM+DQoNCltDbWRsZXRCaW5kaW5nKCldDQpwYXJh
bSgNCiAgICBbc3RyaW5nXSAkQ29tcGFueU5hbWUgICAgICAgID0gJ1RyaWxnYXJkJywNCiAgICBbVmFsaWRhdGVTZXQoJ1ZpdmlkJywnVHdpbGlnaHQnLCdG
cm9zdCcsJ0xhZ29vbicpXQ0KICAgIFtzdHJpbmddICRQYWxldHRlICAgICAgICAgICAgPSAnVml2aWQnLA0KICAgIFtzdHJpbmddICRUZW5hbnRJZCwNCiAg
ICBbc3RyaW5nXSAkVGVuYW50RG9tYWluLA0KICAgIFtzdHJpbmddICRTdWJzY3JpcHRpb25JZCwNCiAgICBbc3RyaW5nXSAkUmVzb3VyY2VHcm91cCAgICAg
ID0gJ3JnLWIyYy1tb25va2FpJywNCiAgICBbc3RyaW5nXSAkTG9jYXRpb24gICAgICAgICAgID0gJ3dlc3RldXJvcGUnLA0KICAgIFtzdHJpbmddICRTdG9y
YWdlQWNjb3VudE5hbWUsDQogICAgW3N0cmluZ10gJEFzc2V0QmFzZVVybCwNCiAgICBbc3RyaW5nXSAkRGVwbG95ZXJBcHBOYW1lICAgID0gJ0IyQy1Qb2xp
Y3ktRGVwbG95ZXInLA0KICAgIFtzdHJpbmddICRFeHRlbnNpb25zUG9saWN5SWQgPSAnQjJDXzFBX1RydXN0RnJhbWV3b3JrRXh0ZW5zaW9ucycsDQogICAg
W3N0cmluZ10gJEJhc2VQb2xpY3lJZCAgICAgICA9ICdCMkNfMUFfVHJ1c3RGcmFtZXdvcmtCYXNlJywNCiAgICBbc3RyaW5nXSAkT3V0cHV0RGlyLA0KICAg
IFtzd2l0Y2hdICRTa2lwQnJhbmRpbmcsDQogICAgW3N3aXRjaF0gJFNraXBVc2VyRmxvd3MsDQogICAgW3N3aXRjaF0gJFNraXBDdXN0b21Qb2xpY2llcywN
CiAgICBbc3dpdGNoXSAkQ2xlYW51cE9sZFN0b3JhZ2UsDQogICAgW3N3aXRjaF0gJERyeVJ1bkNsZWFudXAsDQogICAgW3N3aXRjaF0gJERyeVJ1biwNCiAg
ICBbc3dpdGNoXSAkUGF1c2UsDQogICAgW3N3aXRjaF0gJERlYnVnTW9kZSwNCiAgICBbc3RyaW5nXSAkQ3R4RmlsZQ0KKQ0KDQokRXJyb3JBY3Rpb25QcmVm
ZXJlbmNlID0gJ1N0b3AnDQokc2NyaXB0OkRlYnVnTW9kZSA9IFtib29sXSREZWJ1Z01vZGUNCiRHcmFwaEJhc2UgPSAnaHR0cHM6Ly9ncmFwaC5taWNyb3Nv
ZnQuY29tJw0KDQojIC0tLS0tLS0tLS0gRGVidWcgbG9nIC0tLS0tLS0tLS0NCiRzY3JpcHQ6RGVidWdMb2cgPSBKb2luLVBhdGggJGVudjpURU1QICdiMmMt
bW9ub2thaS1kZWJ1Zy5sb2cnDQp0cnkgeyAiPT09PSBCMkMgTW9ub2thaSBzdGFydCAkKEdldC1EYXRlIC1Gb3JtYXQgbykgPT09PSIgfCBPdXQtRmlsZSAt
RmlsZVBhdGggJHNjcmlwdDpEZWJ1Z0xvZyAtRW5jb2RpbmcgdXRmOCAtQXBwZW5kIH0gY2F0Y2gge30NCmZ1bmN0aW9uIERiZygkbSl7IHRyeSB7IEFkZC1D
b250ZW50IC1QYXRoICRzY3JpcHQ6RGVidWdMb2cgLVZhbHVlICgiezB9ICB7MX0iIC1mIChHZXQtRGF0ZSAtRm9ybWF0IEhIOm1tOnNzKSwgJG0pIH0gY2F0
Y2gge307IGlmICgkc2NyaXB0OkRlYnVnTW9kZSkgeyBXcml0ZS1Ib3N0ICIgIChkZWJ1ZykgJG0iIC1Gb3JlZ3JvdW5kQ29sb3IgRGFya0dyYXkgfSB9DQoN
CiMgUmVzb2x2ZSBvdXIgb3duIGZvbGRlciAoZm9yIHRoZSBidW5kbGVkIGxvY2F0aW9uIC8gb3V0cHV0IGRlZmF1bHQpLg0KJHNjcmlwdDpTY3JpcHREaXIg
PSAkUFNTY3JpcHRSb290DQppZiAoLW5vdCAkc2NyaXB0OlNjcmlwdERpciAtYW5kICRQU0NvbW1hbmRQYXRoKSB7ICRzY3JpcHQ6U2NyaXB0RGlyID0gU3Bs
aXQtUGF0aCAtUGFyZW50ICRQU0NvbW1hbmRQYXRoIH0NCmlmICgtbm90ICRzY3JpcHQ6U2NyaXB0RGlyKSB7ICRzY3JpcHQ6U2NyaXB0RGlyID0gKEdldC1M
b2NhdGlvbikuUGF0aCB9DQoNCiNyZWdpb24gLS0tLS0tLS0tLSBDb25zb2xlIGxvZ2dpbmcgLS0tLS0tLS0tLQ0KZnVuY3Rpb24gV3JpdGUtU2VjdGlvbigk
dCl7IFdyaXRlLUhvc3QgJyc7IFdyaXRlLUhvc3QgIj09ICR0ICIgLUZvcmVncm91bmRDb2xvciBCbGFjayAtQmFja2dyb3VuZENvbG9yIEdyZWVuIH0NCmZ1
bmN0aW9uIFdyaXRlLU9rKCR0KXsgICAgV3JpdGUtSG9zdCAiICBbb2tdICAkdCIgIC1Gb3JlZ3JvdW5kQ29sb3IgR3JlZW4gfQ0KZnVuY3Rpb24gV3JpdGUt
SW5mbygkdCl7ICBXcml0ZS1Ib3N0ICIgIFsuLl0gICR0IiAgLUZvcmVncm91bmRDb2xvciBDeWFuIH0NCmZ1bmN0aW9uIFdyaXRlLVdhcm4yKCR0KXsgV3Jp
dGUtSG9zdCAiICBbISFdICAkdCIgIC1Gb3JlZ3JvdW5kQ29sb3IgWWVsbG93IH0NCmZ1bmN0aW9uIFdyaXRlLUVycjIoJHQpeyAgJHNjcmlwdDpTYXdFcnJv
ciA9ICR0cnVlOyBXcml0ZS1Ib3N0ICIgIFt4eF0gICR0IiAgLUZvcmVncm91bmRDb2xvciBSZWQgfQ0KZnVuY3Rpb24gUHVtcC1TbGVlcChbaW50XSRzZWNv
bmRzKXsgaWYgKCRzZWNvbmRzIC1ndCAwKSB7IFN0YXJ0LVNsZWVwIC1TZWNvbmRzICRzZWNvbmRzIH0gfQ0KZnVuY3Rpb24gU2VsZWN0LUZyb21MaXN0KCRp
dGVtcywkcmVuZGVyLCRwcm9tcHQpew0KICAgIGlmICgtbm90ICRpdGVtcyAtb3IgQCgkaXRlbXMpLkNvdW50IC1lcSAwKSB7IHJldHVybiAkbnVsbCB9DQog
ICAgJGFyciA9IEAoJGl0ZW1zKQ0KICAgIGlmICgkYXJyLkNvdW50IC1lcSAxKSB7IHJldHVybiAkYXJyWzBdIH0NCiAgICBmb3IgKCRpPTA7ICRpIC1sdCAk
YXJyLkNvdW50OyAkaSsrKSB7IFdyaXRlLUhvc3QgKCIgICB7MH0pIHsxfSIgLWYgKCRpKzEpLCAoJiAkcmVuZGVyICRhcnJbJGldKSkgfQ0KICAgIHdoaWxl
ICgkdHJ1ZSkgew0KICAgICAgICAkc2VsID0gUmVhZC1Ib3N0ICRwcm9tcHQNCiAgICAgICAgaWYgKCRzZWwgLW1hdGNoICdeXGQrJCcgLWFuZCBbaW50XSRz
ZWwgLWdlIDEgLWFuZCBbaW50XSRzZWwgLWxlICRhcnIuQ291bnQpIHsgcmV0dXJuICRhcnJbW2ludF0kc2VsLTFdIH0NCiAgICAgICAgV3JpdGUtV2FybjIg
IkVudGVyIGEgbnVtYmVyIGJldHdlZW4gMSBhbmQgJCgkYXJyLkNvdW50KS4iDQogICAgfQ0KfQ0KI2VuZHJlZ2lvbg0KDQojcmVnaW9uIC0tLS0tLS0tLS0g
RXJyb3IgaGFuZGxpbmcgLS0tLS0tLS0tLQ0KJHNjcmlwdDpTYXdFcnJvciA9ICRmYWxzZQ0KDQpmdW5jdGlvbiBHZXQtSHR0cEVycm9yRGV0YWlsIHsNCiAg
ICAjIFB1bGwgdGhlICp1c2VmdWwqIHBhcnQgb3V0IG9mIGEgZmFpbGVkIHdlYi9HcmFwaCBjYWxsOiB0aGUgSFRUUCBzdGF0dXMgYW5kDQogICAgIyB0aGUg
cmVzcG9uc2UgYm9keS4gSW52b2tlLVJlc3RNZXRob2QgLyBJbnZva2UtTWdHcmFwaFJlcXVlc3QgaGlkZSB0aGF0IGJvZHkNCiAgICAjIChpbiBXaW5kb3dz
IFBvd2VyU2hlbGwgNS4xIHlvdSBvbmx5IGdldCAiKDQwMCkgQmFkIFJlcXVlc3QiKSwgeWV0IHRoZSBib2R5IGlzDQogICAgIyBleGFjdGx5IHRoZSBKU09O
IHRoYXQgc2F5cyBXSFkgYSBCMkMvR3JhcGggY2FsbCBmYWlsZWQuIE5ldmVyIHRocm93cy4NCiAgICBwYXJhbSgkRXJyb3JSZWNvcmQpDQogICAgJHBhcnRz
ID0gQCgpDQogICAgdHJ5IHsNCiAgICAgICAgJGV4ID0gJEVycm9yUmVjb3JkLkV4Y2VwdGlvbg0KDQogICAgICAgICRzdGF0dXMgPSAkbnVsbA0KICAgICAg
ICB0cnkgeyBpZiAoJGV4IC1hbmQgJGV4LlJlc3BvbnNlIC1hbmQgJGV4LlJlc3BvbnNlLlN0YXR1c0NvZGUpIHsgJHN0YXR1cyA9IFtpbnRdJGV4LlJlc3Bv
bnNlLlN0YXR1c0NvZGUgfSB9IGNhdGNoIHt9DQogICAgICAgIGlmICgkc3RhdHVzKSB7ICRwYXJ0cyArPSAiSFRUUCAkc3RhdHVzIiB9DQoNCiAgICAgICAg
IyBQUzcgc3VyZmFjZXMgdGhlIGJvZHkgaGVyZTsgUFM1LjEgbmVlZHMgdGhlIHJlc3BvbnNlIHN0cmVhbSByZWFkIGRpcmVjdGx5Lg0KICAgICAgICAkYm9k
eSA9ICRudWxsDQogICAgICAgIGlmICgkRXJyb3JSZWNvcmQuRXJyb3JEZXRhaWxzIC1hbmQgJEVycm9yUmVjb3JkLkVycm9yRGV0YWlscy5NZXNzYWdlKSB7
ICRib2R5ID0gW3N0cmluZ10kRXJyb3JSZWNvcmQuRXJyb3JEZXRhaWxzLk1lc3NhZ2UgfQ0KICAgICAgICBpZiAoLW5vdCAkYm9keSAtYW5kICRleCAtYW5k
ICgkZXguUFNPYmplY3QuUHJvcGVydGllcy5OYW1lIC1jb250YWlucyAnUmVzcG9uc2UnKSAtYW5kICRleC5SZXNwb25zZSkgew0KICAgICAgICAgICAgdHJ5
IHsNCiAgICAgICAgICAgICAgICAkc3RyZWFtID0gJGV4LlJlc3BvbnNlLkdldFJlc3BvbnNlU3RyZWFtKCkNCiAgICAgICAgICAgICAgICBpZiAoJHN0cmVh
bSkgew0KICAgICAgICAgICAgICAgICAgICAkcmVhZGVyID0gTmV3LU9iamVjdCBTeXN0ZW0uSU8uU3RyZWFtUmVhZGVyKCRzdHJlYW0pDQogICAgICAgICAg
ICAgICAgICAgICRib2R5ID0gJHJlYWRlci5SZWFkVG9FbmQoKQ0KICAgICAgICAgICAgICAgICAgICAkcmVhZGVyLkRpc3Bvc2UoKQ0KICAgICAgICAgICAg
ICAgIH0NCiAgICAgICAgICAgIH0gY2F0Y2gge30NCiAgICAgICAgfQ0KICAgICAgICBpZiAoJGJvZHkpIHsNCiAgICAgICAgICAgICRtc2cgPSAkbnVsbA0K
ICAgICAgICAgICAgdHJ5IHsgJGogPSAkYm9keSB8IENvbnZlcnRGcm9tLUpzb247IGlmICgkai5lcnJvcikgeyAkbXNnID0gIiQoJGouZXJyb3IuY29kZSk6
ICQoJGouZXJyb3IubWVzc2FnZSkiIH0gfSBjYXRjaCB7fQ0KICAgICAgICAgICAgaWYgKCRtc2cpIHsgJHBhcnRzICs9ICRtc2cgfSBlbHNlIHsgJHBhcnRz
ICs9ICgoJGJvZHkgLXJlcGxhY2UgJ1xzKycsICcgJykuVHJpbSgpKSB9DQogICAgICAgIH0NCiAgICAgICAgaWYgKCRleCAtYW5kICRleC5NZXNzYWdlKSB7
ICRwYXJ0cyArPSAkZXguTWVzc2FnZSB9DQogICAgfSBjYXRjaCB7fQ0KICAgICRwYXJ0cyA9ICRwYXJ0cyB8IFdoZXJlLU9iamVjdCB7ICRfIH0NCiAgICBp
ZiAoLW5vdCAkcGFydHMgLW9yIEAoJHBhcnRzKS5Db3VudCAtZXEgMCkgeyByZXR1cm4gW3N0cmluZ10kRXJyb3JSZWNvcmQgfQ0KICAgIHJldHVybiAoJHBh
cnRzIC1qb2luICcgfCAnKQ0KfQ0KDQpmdW5jdGlvbiBXcml0ZS1FcnJvckRldGFpbCB7DQogICAgIyBBbHdheXMtb24gZGlhZ25vc3RpYyBkdW1wOiBjb25z
b2xlIChyZWQpIEFORCB0aGUgJVRFTVAlIGxvZyBmaWxlLiBVc2UgdGhpcw0KICAgICMgYW55d2hlcmUgYW4gZXJyb3Igc2hvdWxkIGJlIGV4cGxhaW5lZCBp
bnN0ZWFkIG9mIHN3YWxsb3dlZC4NCiAgICBwYXJhbSgkRXJyb3JSZWNvcmQsIFtzdHJpbmddJENvbnRleHQgPSAnRXJyb3InKQ0KICAgICRzY3JpcHQ6U2F3
RXJyb3IgPSAkdHJ1ZQ0KICAgICRodHRwID0gR2V0LUh0dHBFcnJvckRldGFpbCAkRXJyb3JSZWNvcmQNCiAgICAkbGluZSA9ICcnOyAkY21kID0gJyc7ICR0
eXBlID0gJyc7ICRzdGFjayA9ICcnDQogICAgdHJ5IHsgJGxpbmUgID0gJEVycm9yUmVjb3JkLkludm9jYXRpb25JbmZvLlNjcmlwdExpbmVOdW1iZXIgfSBj
YXRjaCB7fQ0KICAgIHRyeSB7ICRjbWQgICA9IChbc3RyaW5nXSRFcnJvclJlY29yZC5JbnZvY2F0aW9uSW5mby5MaW5lKS5UcmltKCkgfSBjYXRjaCB7fQ0K
ICAgIHRyeSB7ICR0eXBlICA9ICRFcnJvclJlY29yZC5FeGNlcHRpb24uR2V0VHlwZSgpLkZ1bGxOYW1lIH0gY2F0Y2gge30NCiAgICB0cnkgeyAkc3RhY2sg
PSBbc3RyaW5nXSRFcnJvclJlY29yZC5TY3JpcHRTdGFja1RyYWNlIH0gY2F0Y2gge30NCg0KICAgIFdyaXRlLUhvc3QgJycNCiAgICBXcml0ZS1FcnIyICIk
Q29udGV4dCA6OiAkaHR0cCINCiAgICBpZiAoJHR5cGUpIHsgV3JpdGUtSG9zdCAiICAgICAgIHR5cGUgOiAkdHlwZSIgLUZvcmVncm91bmRDb2xvciBEYXJr
R3JheSB9DQogICAgaWYgKCRsaW5lKSB7IFdyaXRlLUhvc3QgIiAgICAgICBhdCAgIDogbGluZSAkbGluZSAgJGNtZCIgLUZvcmVncm91bmRDb2xvciBEYXJr
R3JheSB9DQoNCiAgICBEYmcgIkVSUk9SIFskQ29udGV4dF06ICRodHRwIg0KICAgIGlmICgkdHlwZSkgIHsgRGJnICIgIHR5cGUgOiAkdHlwZSIgfQ0KICAg
IGlmICgkbGluZSkgIHsgRGJnICIgIGF0ICAgOiBsaW5lICRsaW5lICAkY21kIiB9DQogICAgaWYgKCRzdGFjaykgeyBEYmcgIiAgc3RhY2s6YHJgbiRzdGFj
ayIgfQ0KfQ0KDQojIEdsb2JhbCBzYWZldHkgbmV0OiBhbnkgdGVybWluYXRpbmcgZXJyb3Igbm90IGhhbmRsZWQgYnkgYSBuZWFyZXIgdHJ5L2NhdGNoIGlz
DQojIHJlcG9ydGVkIGhlcmUgaW4gZnVsbCAoY29uc29sZSArIGxvZykgc28gaXQgY2FuIG5ldmVyIHNjcm9sbCBvZmYgLyB2YW5pc2ggd2l0aCBhDQojIGNs
b3Npbmcgd2luZG93Lg0KdHJhcCB7DQogICAgdHJ5IHsgV3JpdGUtRXJyb3JEZXRhaWwgJF8gJ1VuaGFuZGxlZCBlcnJvcicgfSBjYXRjaCB7IHRyeSB7IFdy
aXRlLUhvc3QgJF8uRXhjZXB0aW9uLk1lc3NhZ2UgLUZvcmVncm91bmRDb2xvciBSZWQgfSBjYXRjaCB7fSB9DQogICAgdHJ5IHsgV3JpdGUtSG9zdCAiICBG
dWxsIGRlYnVnIGxvZzogJHNjcmlwdDpEZWJ1Z0xvZyIgLUZvcmVncm91bmRDb2xvciBSZWQgfSBjYXRjaCB7fQ0KICAgIGJyZWFrDQp9DQojZW5kcmVnaW9u
DQoNCiNyZWdpb24gLS0tLS0tLS0tLSBDb2xvciBwYWxldHRlcyAtLS0tLS0tLS0tDQojIEV2ZXJ5IHBhbGV0dGUgZGVmaW5lcyB0aGUgc2FtZSByb2xlIGtl
eXMuIFRoZSAnVml2aWQnIHZhbHVlcyBkb3VibGUgYXMgdGhlDQojIFJFRkVSRU5DRSBoZXhlczogdGhlIHR3byBDU1MgYnVpbGRlcnMgZW1pdCB0aG9zZSBo
ZXggbGl0ZXJhbHMsIHRoZW4NCiMgQ29udmVydC1QYWxldHRlSGV4KCkgc3dhcHMgdGhlbSB0byB0aGUgc2VsZWN0ZWQgcGFsZXR0ZSBpbiBvbmUgcGFzcy4g
VGhlIFBORw0KIyBnZW5lcmF0b3JzIHJlYWQgJE1LIGRpcmVjdGx5LCBzbyB0aGV5IGZvbGxvdyB0aGUgc2VsZWN0aW9uIGF1dG9tYXRpY2FsbHkuDQokUGFs
ZXR0ZXMgPSBAew0KICAgIFZpdmlkID0gQHsNCiAgICAgICAgQmc9JyMyNzI4MjInOyBCZ0RlZXA9JyMxRTFGMUMnOyBQYW5lbD0nIzIyMjMxOSc7IFBhbmVs
QWx0PScjMkQyRTI3Jw0KICAgICAgICBUZXh0PScjRjhGOEYyJzsgTXV0ZWQ9JyM3NTcxNUUnOyBMaW5lPScjM0EzQjMyJw0KICAgICAgICBQaW5rPScjRjky
NjcyJzsgT3JhbmdlPScjRkQ5NzFGJzsgWWVsbG93PScjRTZEQjc0JzsgR3JlZW49JyNBNkUyMkUnOyBDeWFuPScjNjZEOUVGJzsgUHVycGxlPScjQUU4MUZG
Jw0KICAgICAgICBHcmVlbkhpPScjQjdFRjQ1JzsgR3JlZW5Mbz0nIzhGRDExRicNCiAgICB9DQogICAgVHdpbGlnaHQgPSBAew0KICAgICAgICBCZz0nIzI4
MkEzNic7IEJnRGVlcD0nIzFFMUYyOSc7IFBhbmVsPScjMjEyMjJDJzsgUGFuZWxBbHQ9JyMzNDM3NDYnDQogICAgICAgIFRleHQ9JyNGOEY4RjInOyBNdXRl
ZD0nIzYyNzJBNCc7IExpbmU9JyM0NDQ3NUEnDQogICAgICAgIFBpbms9JyNGRjc5QzYnOyBPcmFuZ2U9JyNGRkI4NkMnOyBZZWxsb3c9JyNGMUZBOEMnOyBH
cmVlbj0nIzUwRkE3Qic7IEN5YW49JyM4QkU5RkQnOyBQdXJwbGU9JyNCRDkzRjknDQogICAgICAgIEdyZWVuSGk9JyM2OUZGOTQnOyBHcmVlbkxvPScjM0FF
MDY2Jw0KICAgIH0NCiAgICBGcm9zdCA9IEB7DQogICAgICAgIEJnPScjMkUzNDQwJzsgQmdEZWVwPScjMjQyOTMzJzsgUGFuZWw9JyMzQjQyNTInOyBQYW5l
bEFsdD0nIzQzNEM1RScNCiAgICAgICAgVGV4dD0nI0VDRUZGNCc7IE11dGVkPScjN0I4OEExJzsgTGluZT0nIzRDNTY2QScNCiAgICAgICAgUGluaz0nI0I0
OEVBRCc7IE9yYW5nZT0nI0QwODc3MCc7IFllbGxvdz0nI0VCQ0I4Qic7IEdyZWVuPScjQTNCRThDJzsgQ3lhbj0nIzg4QzBEMCc7IFB1cnBsZT0nI0I0OEVB
RCcNCiAgICAgICAgR3JlZW5IaT0nI0I1Q0U5RSc7IEdyZWVuTG89JyM4RkFBNzcnDQogICAgfQ0KICAgIExhZ29vbiA9IEB7DQogICAgICAgIEJnPScjMDAy
QjM2JzsgQmdEZWVwPScjMDAyMTJCJzsgUGFuZWw9JyMwNzM2NDInOyBQYW5lbEFsdD0nIzBBNDI1MCcNCiAgICAgICAgVGV4dD0nIzkzQTFBMSc7IE11dGVk
PScjNTg2RTc1JzsgTGluZT0nIzBGNEI1QScNCiAgICAgICAgUGluaz0nI0QzMzY4Mic7IE9yYW5nZT0nI0NCNEIxNic7IFllbGxvdz0nI0I1ODkwMCc7IEdy
ZWVuPScjODU5OTAwJzsgQ3lhbj0nIzJBQTE5OCc7IFB1cnBsZT0nIzZDNzFDNCcNCiAgICAgICAgR3JlZW5IaT0nIzlCQjMwMCc7IEdyZWVuTG89JyM2Rjgy
MDAnDQogICAgfQ0KfQ0KaWYgKC1ub3QgJFBhbGV0dGVzLkNvbnRhaW5zS2V5KCRQYWxldHRlKSkgeyAkUGFsZXR0ZSA9ICdWaXZpZCcgfQ0KJE1LICA9ICRQ
YWxldHRlc1skUGFsZXR0ZV0NCiRNS1IgPSAkUGFsZXR0ZXNbJ1ZpdmlkJ10gICAjIHJlZmVyZW5jZSBoZXhlcyB0aGUgQ1NTIHRlbXBsYXRlcyBhcmUgd3Jp
dHRlbiBpbg0KDQojIFJlcGxhY2UgZXZlcnkgcmVmZXJlbmNlIGhleCBpbiBhIENTUyBzdHJpbmcgd2l0aCB0aGUgc2VsZWN0ZWQgcGFsZXR0ZSdzDQojIGNv
cnJlc3BvbmRpbmcgaGV4LCBpbiBhIHNpbmdsZSBwYXNzIChzbyBhIHN3YXAgY2FuJ3QgYmUgcmUtcmVwbGFjZWQpLg0KZnVuY3Rpb24gQ29udmVydC1QYWxl
dHRlSGV4KFtzdHJpbmddJGNzcyl7DQogICAgaWYgKCRQYWxldHRlIC1lcSAnVml2aWQnKSB7IHJldHVybiAkY3NzIH0NCiAgICAkbWFwID0gQHt9DQogICAg
Zm9yZWFjaCAoJGsgaW4gJE1LUi5LZXlzKSB7ICRtYXBbKCRNS1JbJGtdLlRvTG93ZXIoKSldID0gJE1LWyRrXSB9DQogICAgcmV0dXJuIFtyZWdleF06OlJl
cGxhY2UoJGNzcywnI1swLTlhLWZBLUZdezZ9Jyx7DQogICAgICAgIHBhcmFtKCRtKQ0KICAgICAgICAkaGV4ID0gJG0uVmFsdWUuVG9Mb3dlcigpDQogICAg
ICAgIGlmICgkbWFwLkNvbnRhaW5zS2V5KCRoZXgpKSB7IHJldHVybiAkbWFwWyRoZXhdIH0gZWxzZSB7IHJldHVybiAkbS5WYWx1ZSB9DQogICAgfSkNCn0N
Cg0KZnVuY3Rpb24gSGV4Q29sb3IoW3N0cmluZ10kaGV4KXsNCiAgICAkaGV4ID0gJGhleC5UcmltU3RhcnQoJyMnKQ0KICAgIHJldHVybiBbU3lzdGVtLkRy
YXdpbmcuQ29sb3JdOjpGcm9tQXJnYigNCiAgICAgICAgW0NvbnZlcnRdOjpUb0ludDMyKCRoZXguU3Vic3RyaW5nKDAsMiksMTYpLA0KICAgICAgICBbQ29u
dmVydF06OlRvSW50MzIoJGhleC5TdWJzdHJpbmcoMiwyKSwxNiksDQogICAgICAgIFtDb252ZXJ0XTo6VG9JbnQzMigkaGV4LlN1YnN0cmluZyg0LDIpLDE2
KSkNCn0NCiNlbmRyZWdpb24NCg0KI3JlZ2lvbiAtLS0tLS0tLS0tIEFzc2V0IGdlbmVyYXRpb24gLS0tLS0tLS0tLQ0KZnVuY3Rpb24gTmV3LU1vbm9rYWlD
c3Mgew0KICAgICMgS2VlcCB0aGlzIDwgMjUgS0I6IHRoYXQgaXMgdGhlIGhhcmQgbGltaXQgZm9yIGNvbXBhbnktYnJhbmRpbmcgY3VzdG9tQ1NTLg0KICAg
ICMgVGhlIHNlbGVjdG9ycyB0YXJnZXQgQjJDJ3MgKmRlZmF1bHQqIHRlbXBsYXRlIERPTSAoT2NlYW4gQmx1ZSAvIFNsYXRlIEdyYXkpLA0KICAgICMgc28g
dGhlIHZlcnkgc2FtZSBmaWxlIHN0eWxlcyBuYXRpdmUgcGFnZXMsIHVzZXIgZmxvd3MgQU5EIGN1c3RvbSBwb2xpY2llcy4NCiAgICAkY3NzID0gQCcNCi8q
IEN1c3RvbSBhZXN0aGV0aWMgdGhlbWUgZm9yIEF6dXJlIEFEIEIyQyAtIGdlbmVyYXRlZCBieSBTZXQtQjJDLU1vbm9rYWkucHMxICovDQo6cm9vdHsNCiAg
LS1tay1iZzojMjcyODIyOyAtLW1rLWRlZXA6IzFlMWYxYzsgLS1tay1wYW5lbDojMjIyMzE5OyAtLW1rLXBhbmVsMjojMmQyZTI3Ow0KICAtLW1rLXRleHQ6
I2Y4ZjhmMjsgLS1tay1tdXRlZDojNzU3MTVlOyAtLW1rLWxpbmU6IzNhM2IzMjsNCiAgLS1tay1waW5rOiNmOTI2NzI7IC0tbWstb3JhbmdlOiNmZDk3MWY7
IC0tbWsteWVsbG93OiNlNmRiNzQ7DQogIC0tbWstZ3JlZW46I2E2ZTIyZTsgLS1tay1jeWFuOiM2NmQ5ZWY7IC0tbWstcHVycGxlOiNhZTgxZmY7DQogIC0t
bWstbW9ubzonQ2FzY2FkaWEgQ29kZScsJ0pldEJyYWlucyBNb25vJywnRmlyYSBDb2RlJywnU0ZNb25vLVJlZ3VsYXInLENvbnNvbGFzLCdMaWJlcmF0aW9u
IE1vbm8nLG1vbm9zcGFjZTsNCn0NCip7Ym94LXNpemluZzpib3JkZXItYm94fQ0KaHRtbCxib2R5e2hlaWdodDoxMDAlO21heC13aWR0aDoxMDAlO292ZXJm
bG93LXg6aGlkZGVufQ0KYm9keSwud2ViLCNyb290ew0KICBiYWNrZ3JvdW5kOnZhcigtLW1rLWJnKSAhaW1wb3J0YW50Ow0KICBjb2xvcjp2YXIoLS1tay10
ZXh0KSAhaW1wb3J0YW50Ow0KICBmb250LWZhbWlseTp2YXIoLS1tay1tb25vKSAhaW1wb3J0YW50Ow0KICAtd2Via2l0LWZvbnQtc21vb3RoaW5nOmFudGlh
bGlhc2VkOw0KfQ0KYSxhOnZpc2l0ZWR7Y29sb3I6dmFyKC0tbWstY3lhbikgIWltcG9ydGFudDt0ZXh0LWRlY29yYXRpb246bm9uZX0NCmE6aG92ZXJ7Y29s
b3I6dmFyKC0tbWstZ3JlZW4pICFpbXBvcnRhbnQ7dGV4dC1kZWNvcmF0aW9uOnVuZGVybGluZX0NCg0KLyogVGhlIGNhcmQgLyBwYW5lbCBCMkMgcmVuZGVy
cyBpdHMgY29udGVudCBpbnRvICovDQouY29udGFpbmVyLC5wYW5lbCwjYXBpLC5hcGlfY29udGFpbmVyLC5jb250ZW50ew0KICBiYWNrZ3JvdW5kOnRyYW5z
cGFyZW50ICFpbXBvcnRhbnQ7DQogIGNvbG9yOnZhcigtLW1rLXRleHQpICFpbXBvcnRhbnQ7DQp9DQojYXBpew0KICBtYXgtd2lkdGg6NDMwcHg7d2lkdGg6
MTAwJTttYXJnaW46MCBhdXRvO3BhZGRpbmc6MjZweCAyOHB4Ow0KICBiYWNrZ3JvdW5kOnZhcigtLW1rLXBhbmVsKSAhaW1wb3J0YW50Ow0KICBib3JkZXI6
MXB4IHNvbGlkIHZhcigtLW1rLWxpbmUpOw0KICBib3JkZXItcmFkaXVzOjEycHg7DQogIGJveC1zaGFkb3c6MCAxOHB4IDUwcHggcmdiYSgwLDAsMCwuNTUp
Ow0KfQ0KLnBhbmVse2JveC1zaGFkb3c6bm9uZSAhaW1wb3J0YW50O2JvcmRlcjowICFpbXBvcnRhbnR9DQoNCi8qIEIyQyByZW5kZXJzIHRoZSBhdHRyaWJ1
dGUgbGlzdCBhcyA8dWw+PGxpPiAoYW5kIGEgZmV3IG90aGVyIGxpc3RzKSwgc28gdGhlDQogICBicm93c2VyJ3MgZGVmYXVsdCBkaXNjIGJ1bGxldHMgc2hv
dyB1cCBiZXNpZGUgZXZlcnkgZmllbGQuIFJlbW92ZSB0aGVtLiAqLw0KI2FwaSB1bCwjYXBpIG9sLCNhcGkgbGksLmF0dHIgdWwsLmF0dHIgb2wsLmF0dHIg
bGksLmVudHJ5IHVsLC5lbnRyeSBsaSwub3B0aW9ucyB1bCwub3B0aW9ucyBsaXsNCiAgbGlzdC1zdHlsZTpub25lICFpbXBvcnRhbnQ7bWFyZ2luOjA7cGFk
ZGluZzowOw0KfQ0KDQovKiBIZWFkaW5ncyArIGludHJvICovDQpoMSxoMixoMywuaW50cm8gaDIsLmhlYWRpbmcsLmNvbXBhbnlMb2dvICsgaDF7DQogIGNv
bG9yOnZhcigtLW1rLWdyZWVuKSAhaW1wb3J0YW50O2ZvbnQtd2VpZ2h0OjYwMDtsZXR0ZXItc3BhY2luZzouMnB4Ow0KICBvdmVyZmxvdy13cmFwOmJyZWFr
LXdvcmQ7d29yZC1icmVhazpicmVhay13b3JkOw0KfQ0KLmludHJvIGgyLC5oZWFkaW5nIGgxe2ZvbnQtc2l6ZToxLjI1cmVtO2xpbmUtaGVpZ2h0OjEuMztt
YXJnaW46MCAwIDE0cHh9DQouaW50cm8sLmludHJvIHAsLmhlYWRpbmcgaDF7Y29sb3I6dmFyKC0tbWstbXV0ZWQpICFpbXBvcnRhbnR9DQouaW50cm8gaDJ7
Y29sb3I6dmFyKC0tbWstZ3JlZW4pICFpbXBvcnRhbnR9DQouaW50cm8gaDI6YmVmb3Jle2NvbnRlbnQ6Jz4gJztjb2xvcjp2YXIoLS1tay1waW5rKX0NCg0K
LyogRmllbGQgbGF5b3V0OiBCMkMgcmVuZGVycyA8bGFiZWw+LCB0aGUgI2ZvcmdvdFBhc3N3b3JkIGxpbmsgYW5kIHRoZSA8aW5wdXQ+IGFzDQogICBzaWJs
aW5nIGVsZW1lbnRzIGluc2lkZSBvbmUgLmVudHJ5LWl0ZW0uIFdpdGhvdXQgYW4gZXhwbGljaXQgbGF5b3V0IHRoZXkgY29sbGFwc2UNCiAgIG9udG8gYSBz
aW5nbGUgbGluZSAobGFiZWwgYmVzaWRlIGlucHV0OyAiUGFzc3dvcmQiIGJlc2lkZSAiRm9yZ290IHlvdXIgcGFzc3dvcmQ/IikuDQogICBNYWtlIGVhY2gg
ZmllbGQgYSB2ZXJ0aWNhbCBzdGFjayBhbmQgb3JkZXIgdGhlIGNoaWxkcmVuOiBsYWJlbCwgaW5wdXQsIGVycm9yLA0KICAgdGhlbiB0aGUgZm9yZ290LXBh
c3N3b3JkIGxpbmsgcmlnaHQtYWxpZ25lZCBiZW5lYXRoLiAqLw0KLmVudHJ5LWl0ZW0sLmF0dHJFbnRyeSwubG9jYWxBY2NvdW50IC5lbnRyeS1pdGVtew0K
ICBkaXNwbGF5OmZsZXg7ZmxleC1kaXJlY3Rpb246Y29sdW1uO2FsaWduLWl0ZW1zOnN0cmV0Y2g7bWFyZ2luLWJvdHRvbToxNnB4Ow0KfQ0KLmVudHJ5LWl0
ZW0+bGFiZWwsLmF0dHJFbnRyeT5sYWJlbHtvcmRlcjowfQ0KLmVudHJ5LWl0ZW0+aW5wdXQsLmVudHJ5LWl0ZW0+c2VsZWN0LC5lbnRyeS1pdGVtPi50ZXh0
SW5wdXQsDQouYXR0ckVudHJ5PmlucHV0LC5hdHRyRW50cnk+c2VsZWN0LC5hdHRyRW50cnk+LnRleHRJbnB1dHtvcmRlcjoxfQ0KLmVudHJ5LWl0ZW0+LmVy
cm9yLC5hdHRyRW50cnk+LmVycm9yLA0KLmVudHJ5LWl0ZW0+W3JvbGU9YWxlcnRdLC5hdHRyRW50cnk+W3JvbGU9YWxlcnRde29yZGVyOjJ9DQojZm9yZ290
UGFzc3dvcmR7b3JkZXI6MzthbGlnbi1zZWxmOmZsZXgtZW5kO21hcmdpbi10b3A6OHB4O2ZvbnQtc2l6ZTouODJyZW19DQoNCi8qIExhYmVscyArIGhlbHAg
dGV4dCAqLw0KbGFiZWwsLmVudHJ5LWl0ZW0gbGFiZWwsLmF0dHJFbnRyeSBsYWJlbCwuYXR0ciBsYWJlbHsNCiAgZGlzcGxheTpibG9jaztjb2xvcjp2YXIo
LS1tay1jeWFuKSAhaW1wb3J0YW50O2ZvbnQtc2l6ZTouODZyZW07Zm9udC13ZWlnaHQ6NjAwO21hcmdpbi1ib3R0b206NnB4Ow0KfQ0KLmhlbHBUZXh0LC5h
dHRyRW50cnkgLmhlbHBUZXh0LC5lcnJvci5pdGVtTGV2ZWwgKyAuaGVscFRleHQsLmRpYnsNCiAgY29sb3I6dmFyKC0tbWstbXV0ZWQpICFpbXBvcnRhbnQ7
Zm9udC1zaXplOi43MnJlbTtvcGFjaXR5Oi42NTttYXJnaW46LTJweCAwIDZweDsNCn0NCg0KLyogSW5wdXRzICovDQppbnB1dCxzZWxlY3QsdGV4dGFyZWEs
LnRleHRJbnB1dCwuZW50cnktaXRlbSBpbnB1dCwucGhvbmVFbnRyeSAuY291bnRyeUxpc3R7DQogIGRpc3BsYXk6YmxvY2s7d2lkdGg6MTAwJTttaW4td2lk
dGg6MDttYXgtd2lkdGg6MTAwJTsNCiAgYmFja2dyb3VuZDp2YXIoLS1tay1kZWVwKSAhaW1wb3J0YW50Ow0KICBjb2xvcjp2YXIoLS1tay10ZXh0KSAhaW1w
b3J0YW50Ow0KICBib3JkZXI6MXB4IHNvbGlkIHZhcigtLW1rLWxpbmUpICFpbXBvcnRhbnQ7DQogIGJvcmRlci1yYWRpdXM6OHB4ICFpbXBvcnRhbnQ7DQog
IHBhZGRpbmc6MTBweCAxMnB4ICFpbXBvcnRhbnQ7DQogIGNhcmV0LWNvbG9yOnZhcigtLW1rLWdyZWVuKTsNCiAgb3V0bGluZTpub25lICFpbXBvcnRhbnQ7
DQp9DQppbnB1dDo6cGxhY2Vob2xkZXJ7Y29sb3I6dmFyKC0tbWstbXV0ZWQpICFpbXBvcnRhbnR9DQppbnB1dDpmb2N1cyxzZWxlY3Q6Zm9jdXMsdGV4dGFy
ZWE6Zm9jdXMsLnRleHRJbnB1dDpmb2N1c3sNCiAgYm9yZGVyLWNvbG9yOnZhcigtLW1rLWdyZWVuKSAhaW1wb3J0YW50Ow0KICBib3gtc2hhZG93OjAgMCAw
IDJweCByZ2JhKDE2NiwyMjYsNDYsLjI1KSAhaW1wb3J0YW50Ow0KfQ0KaW5wdXRbdHlwZT1jaGVja2JveF0saW5wdXRbdHlwZT1yYWRpb117d2lkdGg6YXV0
byAhaW1wb3J0YW50O2Rpc3BsYXk6aW5saW5lLWJsb2NrO2FjY2VudC1jb2xvcjp2YXIoLS1tay1ncmVlbil9DQoNCi8qIEJ1dHRvbnM6IHByaW1hcnkgPSBn
cmVlbiwgc2Vjb25kYXJ5ID0gZ2hvc3QgKi8NCi8qIEJ1dHRvbiBjb250YWluZXJzOiBzdGFjayBidXR0b25zIGZ1bGwtd2lkdGggd2l0aCBjb25zaXN0ZW50
IHNwYWNpbmcuICovDQouYnV0dG9ucywuYnV0dG9ucy52ZXJpZnksLnZlcmlmaWNhdGlvbkNvbnRyb2xDb250ZW50IC5idXR0b25zew0KICBkaXNwbGF5OmZs
ZXg7ZmxleC1kaXJlY3Rpb246Y29sdW1uO2FsaWduLWl0ZW1zOnN0cmV0Y2g7Z2FwOjEwcHg7bWFyZ2luLXRvcDo2cHg7DQp9DQoNCi8qIEJhc2UgYnV0dG9u
ICovDQpidXR0b24sLmJ1dHRvbnMgYnV0dG9uLCNjb250aW51ZSwjbmV4dCwjc3VibWl0LC5zZW5kQnV0dG9uew0KICBkaXNwbGF5OmJsb2NrO3dpZHRoOjEw
MCU7DQogIGJvcmRlcjowO2JvcmRlci1yYWRpdXM6OHB4ICFpbXBvcnRhbnQ7DQogIGZvbnQtZmFtaWx5OnZhcigtLW1rLW1vbm8pICFpbXBvcnRhbnQ7Zm9u
dC13ZWlnaHQ6NzAwICFpbXBvcnRhbnQ7DQogIHBhZGRpbmc6MTFweCAxNnB4ICFpbXBvcnRhbnQ7Y3Vyc29yOnBvaW50ZXI7bGV0dGVyLXNwYWNpbmc6LjNw
eDsNCiAgdHJhbnNpdGlvbjpmaWx0ZXIgLjE1cyBlYXNlLHRyYW5zZm9ybSAuMDVzIGVhc2UsYm9yZGVyLWNvbG9yIC4xNXMgZWFzZTsNCn0NCg0KLyogUHJp
bWFyeSAoZ3JlZW4pIC0gdGhlIG1haW4gYWN0aW9uIG9uIGVhY2ggcGFnZS9jb250cm9sICovDQpidXR0b24sLmJ1dHRvbnMgYnV0dG9uLCNjb250aW51ZSwj
bmV4dCwjc3VibWl0LC5zZW5kQnV0dG9uLA0KI2VtYWlsVmVyaWZpY2F0aW9uQ29udHJvbF9idXRfc2VuZF9jb2RlLCNlbWFpbFZlcmlmaWNhdGlvbkNvbnRy
b2xfYnV0X3ZlcmlmeV9jb2RlLA0KI3JlYWRPbmx5RW1haWxfdmVyX2J1dF9zZW5kLCNyZWFkT25seUVtYWlsX3Zlcl9idXRfdmVyaWZ5LCNtZmFWZXJpZnlD
b250cm9sIGJ1dHRvbnsNCiAgYmFja2dyb3VuZDp2YXIoLS1tay1ncmVlbikgIWltcG9ydGFudDsNCiAgY29sb3I6IzFlMWYxYyAhaW1wb3J0YW50Ow0KfQ0K
YnV0dG9uOmhvdmVyLC5idXR0b25zIGJ1dHRvbjpob3ZlciwjY29udGludWU6aG92ZXIsI25leHQ6aG92ZXJ7ZmlsdGVyOmJyaWdodG5lc3MoMS4wOCl9DQpi
dXR0b246YWN0aXZle3RyYW5zZm9ybTp0cmFuc2xhdGVZKDFweCl9DQoNCi8qIFNlY29uZGFyeSAoZ2hvc3QpIC0gY2FuY2VsIC8gcmVzZW5kIC8gY2hhbmdl
LWVtYWlsIC8gc2VuZC1uZXctY29kZSAqLw0KI2NhbmNlbCwuY2FuY2VsLCNyZXN0YXJ0LC5zZWNvbmRhcnlCdXR0b24sYnV0dG9uLnNlY29uZGFyeSwNCiNl
bWFpbFZlcmlmaWNhdGlvbkNvbnRyb2xfYnV0X3NlbmRfbmV3X2NvZGUsI2VtYWlsVmVyaWZpY2F0aW9uQ29udHJvbF9idXRfY2hhbmdlX2NsYWltcywNCiNy
ZWFkT25seUVtYWlsX3Zlcl9idXRfcmVzZW5kLCNyZWFkT25seUVtYWlsX3Zlcl9idXRfZWRpdHsNCiAgYmFja2dyb3VuZDp0cmFuc3BhcmVudCAhaW1wb3J0
YW50Ow0KICBjb2xvcjp2YXIoLS1tay1jeWFuKSAhaW1wb3J0YW50Ow0KICBib3JkZXI6MXB4IHNvbGlkIHZhcigtLW1rLWxpbmUpICFpbXBvcnRhbnQ7DQp9
DQojY2FuY2VsOmhvdmVyLC5jYW5jZWw6aG92ZXIsI3Jlc3RhcnQ6aG92ZXIsDQojZW1haWxWZXJpZmljYXRpb25Db250cm9sX2J1dF9zZW5kX25ld19jb2Rl
OmhvdmVyLA0KI2VtYWlsVmVyaWZpY2F0aW9uQ29udHJvbF9idXRfY2hhbmdlX2NsYWltczpob3ZlciwNCiNyZWFkT25seUVtYWlsX3Zlcl9idXRfcmVzZW5k
OmhvdmVyLCNyZWFkT25seUVtYWlsX3Zlcl9idXRfZWRpdDpob3ZlcnsNCiAgYm9yZGVyLWNvbG9yOnZhcigtLW1rLWN5YW4pICFpbXBvcnRhbnQ7Y29sb3I6
dmFyKC0tbWstY3lhbikgIWltcG9ydGFudDtmaWx0ZXI6bm9uZTsNCn0NCg0KLyogTGlua3MgaW5zaWRlIGZvcm1zIChjcmVhdGVBY2NvdW50L2ZvcmdvdFBh
c3N3b3JkIGFyZSA8YT4sIG5vdCBidXR0b25zKSAqLw0KI2ZvcmdvdFBhc3N3b3JkLCNjcmVhdGVBY2NvdW50LC5jaGFuZ2VDbGFpbXMsLnRpbnkgYSwjbW9y
ZUluZm97DQogIGNvbG9yOnZhcigtLW1rLWN5YW4pICFpbXBvcnRhbnQ7YmFja2dyb3VuZDp0cmFuc3BhcmVudCAhaW1wb3J0YW50O2ZvbnQtd2VpZ2h0OjYw
MDsNCn0NCiNmb3Jnb3RQYXNzd29yZDpob3ZlciwjY3JlYXRlQWNjb3VudDpob3ZlciwjbW9yZUluZm86aG92ZXJ7Y29sb3I6dmFyKC0tbWstZ3JlZW4pICFp
bXBvcnRhbnR9DQoNCi8qIFNvY2lhbCAvIGlkZW50aXR5IHByb3ZpZGVyIGJ1dHRvbnMgKi8NCi5vcHRpb25zIGJ1dHRvbiwuYWNjb3VudEJ1dHRvbiwuY2xh
aW1zLXByb3ZpZGVyLXNlbGVjdGlvbiBidXR0b24sLm9wdGlvbnMgbGkgYnV0dG9uLA0KLmRpdmlkZXIgKyAub3B0aW9ucyBidXR0b257DQogIGRpc3BsYXk6
YmxvY2s7d2lkdGg6MTAwJTttYXJnaW4tYm90dG9tOjhweDsNCiAgYmFja2dyb3VuZDp2YXIoLS1tay1wYW5lbDIpICFpbXBvcnRhbnQ7DQogIGNvbG9yOnZh
cigtLW1rLXRleHQpICFpbXBvcnRhbnQ7DQogIGJvcmRlcjoxcHggc29saWQgdmFyKC0tbWstbGluZSkgIWltcG9ydGFudDtib3JkZXItcmFkaXVzOjhweCAh
aW1wb3J0YW50Ow0KICBmb250LXdlaWdodDo2MDAgIWltcG9ydGFudDtwYWRkaW5nOjExcHggMTZweCAhaW1wb3J0YW50Ow0KfQ0KLm9wdGlvbnMgYnV0dG9u
OmhvdmVyLC5hY2NvdW50QnV0dG9uOmhvdmVye2JvcmRlci1jb2xvcjp2YXIoLS1tay1wdXJwbGUpICFpbXBvcnRhbnR9DQoNCi8qIERpdmlkZXIgKCJvciIp
ICovDQouZGl2aWRlcntkaXNwbGF5OmZsZXg7YWxpZ24taXRlbXM6Y2VudGVyO2NvbG9yOnZhcigtLW1rLW11dGVkKTttYXJnaW46MThweCAwfQ0KLmRpdmlk
ZXIgaDJ7Y29sb3I6dmFyKC0tbWstbXV0ZWQpICFpbXBvcnRhbnQ7Zm9udC1zaXplOi43OHJlbTtmb250LXdlaWdodDo2MDA7dGV4dC10cmFuc2Zvcm06bG93
ZXJjYXNlfQ0KLmRpdmlkZXI6YmVmb3JlLC5kaXZpZGVyOmFmdGVye2NvbnRlbnQ6Jyc7ZmxleDoxO2JvcmRlci10b3A6MXB4IHNvbGlkIHZhcigtLW1rLWxp
bmUpO21hcmdpbjowIDEwcHh9DQoNCi8qIFZlcmlmaWNhdGlvbiBjb250cm9scyAoZW1haWwvcGhvbmUgY29kZSBlbnRyeSkgKi8NCi52ZXJpZmljYXRpb25D
b250cm9sQ29udGVudHtkaXNwbGF5OmZsZXg7ZmxleC1kaXJlY3Rpb246Y29sdW1uO2dhcDoxMHB4fQ0KLnZlcmlmaWNhdGlvbkNvbnRyb2xDb250ZW50IGlu
cHV0e21hcmdpbjowfQ0KLnZlcmlmaWNhdGlvbkluZm9UZXh0e2NvbG9yOnZhcigtLW1rLW11dGVkKSAhaW1wb3J0YW50O2ZvbnQtc2l6ZTouODJyZW07bGlu
ZS1oZWlnaHQ6MS40NX0NCi5WZXJpZmljYXRpb25Db2Rle2NvbG9yOnZhcigtLW1rLXRleHQpICFpbXBvcnRhbnR9DQoudmVyaWZpY2F0aW9uU3VjY2Vzc1Rl
eHQsLnN1Y2Nlc3N7Y29sb3I6dmFyKC0tbWstZ3JlZW4pICFpbXBvcnRhbnR9DQoNCi8qIEVycm9yIG1vZGVsIC0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0t
LS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0tLS0NCiAgIEIyQyByZXVzZXMgdGhlIHNhbWUgLmVycm9yIC8gW3JvbGU9YWxlcnRdIC8gLml0ZW1M
ZXZlbCBjbGFzc2VzIGZvciBCT1RIIHJlYWwNCiAgIHZhbGlkYXRpb24gZmFpbHVyZXMgQU5EIHBsYWluIGluc3RydWN0aW9ucyAoZS5nLiB0aGUgZW1haWwg
Y29udHJvbCBhbHdheXMgc2hvd3MNCiAgICJWZXJpZmljYXRpb24gaXMgbmVjZXNzYXJ5LiBQbGVhc2UgY2xpY2sgU2VuZCBidXR0b24uIiBvbiBmaXJzdCBs
b2FkKS4gQ29sb3JpbmcNCiAgIHRob3NlIGFsYXJtaW5nIHBpbmsgbWFkZSBzaWdudXAgbG9vayBwZXJtYW5lbnRseSBicm9rZW4uIFNvOg0KICAgICAtIElO
TElORSBmaWVsZCAvIHZlcmlmaWNhdGlvbiBtZXNzYWdlcyAtPiBzdWJ0bGUgQU1CRVIgd2FybmluZyAoIj4gIiBtYXJrZXIpDQogICAgIC0gUEFHRS1MRVZF
TCBzdWJtaXQgZmFpbHVyZXMgICAgICAgICAgICAtPiBwcm9taW5lbnQgUElOSyBhbGVydCBib3gNCiAgIFRoaXMgcmVhZHMgYXMgYSBjYWxtIGhpbnQgZm9y
IGluc3RydWN0aW9ucyB3aGlsZSBzdGlsbCBzdXJmYWNpbmcgZ2VudWluZSBlcnJvcnMsDQogICBhbmQgaXQgaXMgcm9idXN0IHRvIGhvd2V2ZXIgQjJDIG5l
c3RzIHRoZSB2ZXJpZmljYXRpb24gbWVzc2FnZS4gKi8NCi5lcnJvci5pdGVtTGV2ZWwsLml0ZW1MZXZlbCwuZW50cnktaXRlbSBbcm9sZT1hbGVydF0sLmF0
dHJFbnRyeSBbcm9sZT1hbGVydF0sDQoudmVyaWZpY2F0aW9uQ29udHJvbENvbnRlbnQgLmVycm9yLC52ZXJpZmljYXRpb25FcnJvclRleHQsLnZlcmlmaWNh
dGlvbkluZm9UZXh0ew0KICBjb2xvcjp2YXIoLS1tay15ZWxsb3cpICFpbXBvcnRhbnQ7DQogIGJhY2tncm91bmQ6dHJhbnNwYXJlbnQgIWltcG9ydGFudDti
b3JkZXI6MCAhaW1wb3J0YW50O3BhZGRpbmc6MCAhaW1wb3J0YW50O21hcmdpbjoycHggMCAwICFpbXBvcnRhbnQ7DQogIGZvbnQtd2VpZ2h0OjUwMCAhaW1w
b3J0YW50O2ZvbnQtc2l6ZTouOHJlbSAhaW1wb3J0YW50O2xpbmUtaGVpZ2h0OjEuNDsNCn0NCi5lcnJvci5pdGVtTGV2ZWwgcCwuaXRlbUxldmVsIHAsLmVu
dHJ5LWl0ZW0gW3JvbGU9YWxlcnRdIHAsLmF0dHJFbnRyeSBbcm9sZT1hbGVydF0gcCwNCi52ZXJpZmljYXRpb25Db250cm9sQ29udGVudCAuZXJyb3IgcHsN
CiAgY29sb3I6dmFyKC0tbWsteWVsbG93KSAhaW1wb3J0YW50O2ZvbnQtd2VpZ2h0OjUwMCAhaW1wb3J0YW50O2ZvbnQtc2l6ZTouOHJlbSAhaW1wb3J0YW50
O21hcmdpbjowICFpbXBvcnRhbnQ7DQp9DQouZW50cnktaXRlbSBbcm9sZT1hbGVydF0gcDpiZWZvcmUsLmF0dHJFbnRyeSBbcm9sZT1hbGVydF0gcDpiZWZv
cmUsDQouZXJyb3IuaXRlbUxldmVsIHA6YmVmb3Jle2NvbnRlbnQ6Jz4gJztjb2xvcjp2YXIoLS1tay1vcmFuZ2UpfQ0KDQovKiBQYWdlLWxldmVsIHN1Ym1p
dCBlcnJvcnM6IHByb21pbmVudCBwaW5rIGFsZXJ0IGJveC4gKi8NCi5wYWdlTGV2ZWwsLmVycm9yLnBhZ2VMZXZlbHsNCiAgY29sb3I6dmFyKC0tbWstcGlu
aykgIWltcG9ydGFudDsNCiAgYmFja2dyb3VuZDpyZ2JhKDI0OSwzOCwxMTQsLjEwKSAhaW1wb3J0YW50Ow0KICBib3JkZXI6MXB4IHNvbGlkIHJnYmEoMjQ5
LDM4LDExNCwuNDUpICFpbXBvcnRhbnQ7DQogIGJvcmRlci1sZWZ0OjNweCBzb2xpZCB2YXIoLS1tay1waW5rKSAhaW1wb3J0YW50Ow0KICBib3JkZXItcmFk
aXVzOjhweDtwYWRkaW5nOjEycHggMTRweDttYXJnaW46MCAwIDE0cHg7Zm9udC13ZWlnaHQ6NjAwO2ZvbnQtc2l6ZTouODRyZW07DQp9DQoucGFnZUxldmVs
IHAsLmVycm9yLnBhZ2VMZXZlbCBwe2NvbG9yOnZhcigtLW1rLXRleHQpICFpbXBvcnRhbnQ7Zm9udC13ZWlnaHQ6NDAwO2ZvbnQtc2l6ZTouODRyZW07bWFy
Z2luOjZweCAwIDB9DQoNCi8qIEV4Y2VwdGlvbiAvIGdsb2JhbCBlcnJvciBwYWdlOiBhIGRpc3RpbmN0LCBsZWdpYmxlIHRyZWF0bWVudCAodGhlIGhlYWRp
bmcgaXMgdGhlDQogICBlcnJvciBzdW1tYXJ5LCBkZXRhaWxzIGFyZSBtdXRlZCwgdGhlIHJldHJ5IGFjdGlvbiBzdGF5cyBwcmltYXJ5IGdyZWVuKS4gKi8N
Ci5lcnJvciBoMiwucGFnZUxldmVsIGgyLCNhcGkgLmVycm9yIGgxew0KICBjb2xvcjp2YXIoLS1tay1waW5rKSAhaW1wb3J0YW50O2ZvbnQtc2l6ZToxLjFy
ZW07bWFyZ2luOjAgMCA0cHg7ZGlzcGxheTpmbGV4O2FsaWduLWl0ZW1zOmNlbnRlcjtnYXA6OHB4Ow0KfQ0KLmVycm9yIGgyOmJlZm9yZSwucGFnZUxldmVs
IGgyOmJlZm9yZXtjb250ZW50OichJzsNCiAgZGlzcGxheTppbmxpbmUtZmxleDthbGlnbi1pdGVtczpjZW50ZXI7anVzdGlmeS1jb250ZW50OmNlbnRlcjsN
CiAgd2lkdGg6MjJweDtoZWlnaHQ6MjJweDtmbGV4OjAgMCAyMnB4O2JvcmRlci1yYWRpdXM6NnB4Ow0KICBiYWNrZ3JvdW5kOnZhcigtLW1rLXBpbmspO2Nv
bG9yOnZhcigtLW1rLWJnKTtmb250LXdlaWdodDo4MDA7DQp9DQoNCi8qIENoZWNrYm94ZXMgLyBjb25zZW50IC8gcmFkaW8gcm93cyAoVGVybXMgb2YgVXNl
LCBvcHQtaW5zLCBjbGFpbSBzZWxlY3Rpb24pICovDQouYXR0ciBsYWJlbC5jaGVja2JveCwuY2hlY2tib3gtZ3JvdXAgbGFiZWwsLmNvbnNlbnQgbGFiZWws
bGFiZWwuY2hlY2tib3gsDQouZW50cnktaXRlbSAuY2hlY2tib3h7ZGlzcGxheTpmbGV4O2FsaWduLWl0ZW1zOmZsZXgtc3RhcnQ7Z2FwOjhweDtjb2xvcjp2
YXIoLS1tay10ZXh0KSAhaW1wb3J0YW50O2ZvbnQtd2VpZ2h0OjQwMH0NCi5jaGVja2JveC1ncm91cCwuY29uc2VudHttYXJnaW46NHB4IDAgMTRweH0NCg0K
LyogRm9vdGVyIC8gbWlzYyBjaHJvbWUgQjJDIG1heSByZW5kZXIgKi8NCi5jb21wYW55TG9nb3tmaWx0ZXI6ZHJvcC1zaGFkb3coMCAycHggOHB4IHJnYmEo
MCwwLDAsLjUpKTttYXgtd2lkdGg6MTAwJX0NCi5mb290ZXIsI2Zvb3Rlcl9saW5rcywudGlueXtjb2xvcjp2YXIoLS1tay1tdXRlZCkgIWltcG9ydGFudH0N
Cjo6c2VsZWN0aW9ue2JhY2tncm91bmQ6cmdiYSgxNjYsMjI2LDQ2LC4zMCl9DQoNCi8qIExvYWRpbmcgc3Bpbm5lciB0aW50ICovDQouc3Bpbm5lciwud29y
a2luZywuc2ltcGxlU3Bpbm5lcntmaWx0ZXI6aHVlLXJvdGF0ZSgzNWRlZykgc2F0dXJhdGUoMS4zKX0NCg0KLyogLS0tLS0gRWRpdG9yLWNocm9tZSBiaXRz
IHVzZWQgb25seSBieSB0aGUgaG9zdGVkIHRlbXBsYXRlcyAtLS0tLSAqLw0KLm1rLXNoZWxse21pbi1oZWlnaHQ6MTAwdmg7ZGlzcGxheTpmbGV4O2FsaWdu
LWl0ZW1zOmNlbnRlcjtqdXN0aWZ5LWNvbnRlbnQ6Y2VudGVyO3BhZGRpbmc6MzJweCAxNnB4fQ0KLm1rLXdpbmRvd3t3aWR0aDoxMDAlO21heC13aWR0aDo1
MjBweDttaW4td2lkdGg6MDtiYWNrZ3JvdW5kOnZhcigtLW1rLWRlZXApO2JvcmRlcjoxcHggc29saWQgdmFyKC0tbWstbGluZSk7DQogIGJvcmRlci1yYWRp
dXM6MTRweDtvdmVyZmxvdzpoaWRkZW47Ym94LXNoYWRvdzowIDI0cHggNzBweCByZ2JhKDAsMCwwLC42KX0NCi5tay10aXRsZWJhcntkaXNwbGF5OmZsZXg7
YWxpZ24taXRlbXM6Y2VudGVyO2dhcDo4cHg7cGFkZGluZzoxMXB4IDE0cHg7YmFja2dyb3VuZDojMWExYjE2O2JvcmRlci1ib3R0b206MXB4IHNvbGlkIHZh
cigtLW1rLWxpbmUpfQ0KLm1rLWRvdHt3aWR0aDoxMnB4O2hlaWdodDoxMnB4O2JvcmRlci1yYWRpdXM6NTAlO2ZsZXg6MCAwIGF1dG99DQoubWstZG90LnJ7
YmFja2dyb3VuZDojZjkyNjcyfS5tay1kb3QueXtiYWNrZ3JvdW5kOiNmZDk3MWZ9Lm1rLWRvdC5ne2JhY2tncm91bmQ6I2E2ZTIyZX0NCi5tay10YWJ7bWFy
Z2luLWxlZnQ6MTBweDttaW4td2lkdGg6MDtmb250LWZhbWlseTp2YXIoLS1tay1tb25vKTtmb250LXNpemU6LjhyZW07Y29sb3I6dmFyKC0tbWstbXV0ZWQp
Ow0KICB3aGl0ZS1zcGFjZTpub3dyYXA7b3ZlcmZsb3c6aGlkZGVuO3RleHQtb3ZlcmZsb3c6ZWxsaXBzaXN9DQoubWstdGFiIGJ7Y29sb3I6dmFyKC0tbWst
dGV4dCk7Zm9udC13ZWlnaHQ6NjAwfQ0KLm1rLWJvZHl7cGFkZGluZzo4cHggOHB4IDE4cHh9DQoubWstZm9vdHtwYWRkaW5nOjEycHggMThweCAxOHB4O3Rl
eHQtYWxpZ246Y2VudGVyO2NvbG9yOnZhcigtLW1rLW11dGVkKTtmb250LWZhbWlseTp2YXIoLS1tay1tb25vKTtmb250LXNpemU6Ljc0cmVtO292ZXJmbG93
LXdyYXA6YnJlYWstd29yZH0NCi5tay1mb290IGJ7Y29sb3I6dmFyKC0tbWstZ3JlZW4pfQ0KDQovKiBCb3R0b20tcmlnaHQgbWFrZXIgY3JlZGl0IC0gYXBw
ZWFycyBvbiBldmVyeSBnZW5lcmF0ZWQgcGFnZS4gKi8NCi5tay1jcmVkaXR7cG9zaXRpb246Zml4ZWQ7cmlnaHQ6MTRweDtib3R0b206MTJweDt6LWluZGV4
Ojk5OTk7DQogIGZvbnQtZmFtaWx5OnZhcigtLW1rLW1vbm8pO2ZvbnQtc2l6ZTouNzJyZW07bGV0dGVyLXNwYWNpbmc6LjJweDsNCiAgY29sb3I6dmFyKC0t
bWstbXV0ZWQpICFpbXBvcnRhbnQ7dGV4dC1kZWNvcmF0aW9uOm5vbmU7DQogIGJhY2tncm91bmQ6cmdiYSgzMCwzMSwyOCwuNzIpO2JvcmRlcjoxcHggc29s
aWQgdmFyKC0tbWstbGluZSk7DQogIGJvcmRlci1yYWRpdXM6OHB4O3BhZGRpbmc6NXB4IDEwcHg7YmFja2Ryb3AtZmlsdGVyOmJsdXIoNHB4KTsNCiAgdHJh
bnNpdGlvbjpjb2xvciAuMTVzIGVhc2UsYm9yZGVyLWNvbG9yIC4xNXMgZWFzZSxvcGFjaXR5IC4xNXMgZWFzZTtvcGFjaXR5Oi44NX0NCi5tay1jcmVkaXQ6
aG92ZXJ7Y29sb3I6dmFyKC0tbWstZ3JlZW4pICFpbXBvcnRhbnQ7Ym9yZGVyLWNvbG9yOnZhcigtLW1rLWdyZWVuKTt0ZXh0LWRlY29yYXRpb246bm9uZTtv
cGFjaXR5OjF9DQoNCi8qIFJlc3BvbnNpdmU6IGtlZXAgZXZlcnl0aGluZyBpbnNpZGUgbmFycm93IHZpZXdwb3J0cyBhbmQgdGlnaHRlbiBzcGFjaW5nLiAq
Lw0KQG1lZGlhIChtYXgtd2lkdGg6NjAwcHgpew0KICAubWstc2hlbGx7cGFkZGluZzoxNHB4IDEwcHg7YWxpZ24taXRlbXM6ZmxleC1zdGFydH0NCiAgLm1r
LXdpbmRvd3tib3JkZXItcmFkaXVzOjEwcHh9DQogIC5tay1ib2R5e3BhZGRpbmc6NHB4IDJweCAxMnB4fQ0KICAjYXBpe3BhZGRpbmc6MjBweCAxNnB4O2Jv
cmRlci1yYWRpdXM6MTBweH0NCiAgLmludHJvIGgyLC5oZWFkaW5nIGgxe2ZvbnQtc2l6ZToxLjEycmVtfQ0KICAubWstZm9vdHtmb250LXNpemU6LjY4cmVt
O3BhZGRpbmc6MTBweCAxMnB4IDE0cHh9DQogIC5tay1jcmVkaXR7cmlnaHQ6OHB4O2JvdHRvbTo4cHg7Zm9udC1zaXplOi42NnJlbTtwYWRkaW5nOjRweCA4
cHh9DQp9DQpAbWVkaWEgKG1heC13aWR0aDozNjBweCl7DQogICNhcGl7cGFkZGluZzoxNnB4IDEycHh9DQogIC5pbnRybyBoMiwuaGVhZGluZyBoMXtmb250
LXNpemU6MXJlbX0NCn0NCidADQogICAgcmV0dXJuIChDb252ZXJ0LVBhbGV0dGVIZXggJGNzcykNCn0NCg0KZnVuY3Rpb24gTmV3LUJyYW5kaW5nQ3NzIHsN
CiAgICBwYXJhbShbc3dpdGNoXSRXaXRoQ3JlZGl0KQ0KICAgICMgQ29tcGFueS1icmFuZGluZyBjdXN0b21DU1MgaXMgdmFsaWRhdGVkIGFnYWluc3QgYSBG
SVhFRCBhbGxvd2xpc3Qgb2YgTWljcm9zb2Z0DQogICAgIyBFbnRyYSBzZWxlY3RvcnMgKGJvZHksIGEsIGFuZCAuZXh0LSogY2xhc3NlcykuIEFyYml0cmFy
eSBET00gc2VsZWN0b3JzIGxpa2UNCiAgICAjICcjYXBpJywgJ2J1dHRvbicgb3IgJy50ZXh0LXNlY29uZGFyeScgYXJlIHJlamVjdGVkICgiQWxsIHNlbGVj
dG9ycw0KICAgICMgZGlzYWxsb3dlZCIpLiBDcnVjaWFsbHksIHRoZSBwbGF0Zm9ybSByZW5kZXJzIGEgbG90IG9mIHNlY29uZGFyeSB0ZXh0DQogICAgIyAo
ZGVzY3JpcHRpb25zLCBhY2NvdW50LXRpbGUgZW1haWxzKSB3aXRoIC50ZXh0LXNlY29uZGFyeSB7Y29sb3I6cmdiYSgwLDAsMCwuNyl9DQogICAgIyB3aGlj
aCBpcyBOT1QgYWxsb3dsaXN0ZWQgYW5kIHRoZXJlZm9yZSBjYW5ub3QgYmUgcmVjb2xvdXJlZC4gQSBkYXJrIHNpZ24taW4gYm94DQogICAgIyB3b3VsZCBs
ZWF2ZSB0aGF0IHRleHQgdW5yZWFkYWJsZSwgc28gd2UgZGVsaWJlcmF0ZWx5IHVzZSBhIExJR0hUICJwYXBlciIgY2FyZCBvbg0KICAgICMgdGhlIGRhcmsg
TW9ub2thaSBwYWdlOiBldmVyeSBwbGF0Zm9ybS1kZWZhdWx0IGRhcmsgdGV4dCBzdGF5cyByZWFkYWJsZSBvbiB0aGUNCiAgICAjIGxpZ2h0IGNhcmQsIGFu
ZCB3ZSBhcHBseSBNb25va2FpIGNvbG91ciBvbmx5IGFzIGFjY2VudHMgKHRpdGxlLCBidXR0b25zLCBsaW5rcywNCiAgICAjIGZvY3VzKSBwbHVzIHRoZSBk
YXJrIGNvZGUtcmFpbiBiYWNrZ3JvdW5kIGltYWdlIGFuZCB0aGUgdGVybWluYWwgd29yZG1hcmsuDQogICAgJGNzcyA9IEAnDQovKiBDb21wYW55LWJyYW5k
aW5nIHRoZW1lIC0gbGlnaHQgInBhcGVyIiBjYXJkIG9uIGEgZGFyayBNb25va2FpIHBhZ2UgKGFsbG93ZWQgRW50cmEgc2VsZWN0b3JzIG9ubHkpIC0gU2V0
LUIyQy1Nb25va2FpLnBzMSAqLw0KYm9keXsNCiAgYmFja2dyb3VuZC1jb2xvcjojMjcyODIyOw0KICBjb2xvcjojZThlOGRmOw0KICBmb250LWZhbWlseTon
U2Vnb2UgVUknLCdDYXNjYWRpYSBDb2RlJyxDb25zb2xhcyxtb25vc3BhY2U7DQp9DQphLGE6bGlua3tjb2xvcjojMTQ2Yjg2O30NCmE6aG92ZXIsYTpmb2N1
czpob3Zlcntjb2xvcjojNGQ3YTEwO30NCmE6Zm9jdXN7Y29sb3I6IzRkN2ExMDt9DQphOmFjdGl2ZXtjb2xvcjojYjA0MTFhO30NCg0KLmV4dC1iYWNrZ3Jv
dW5kLWltYWdle2JhY2tncm91bmQtY29sb3I6IzI3MjgyMjt9DQouZXh0LWhlYWRlcntiYWNrZ3JvdW5kLWNvbG9yOnRyYW5zcGFyZW50O30NCi5leHQtbWlk
ZGxle2JhY2tncm91bmQtY29sb3I6dHJhbnNwYXJlbnQ7fQ0KDQovKiBUaGUgY2FyZCBpcyBpbnRlbnRpb25hbGx5IExJR0hULiBNaWNyb3NvZnQgc3R5bGVz
IGEgbG90IG9mIHRleHQgdGhlIGN1c3RvbUNTUw0KICAgYWxsb3dsaXN0IGNhbid0IHJlYWNoICgudGV4dC1zZWNvbmRhcnkgYWNjb3VudCBlbWFpbHMgLyBw
YWdlIGRlc2NyaXB0aW9ucykgaW4gYQ0KICAgZml4ZWQgZGFyayBjb2xvdXIgLSBvbiBhIGxpZ2h0IGNhcmQgdGhhdCB0ZXh0IGlzIHJlYWRhYmxlIGluc3Rl
YWQgb2YgZGFyay1vbi1kYXJrLiAqLw0KLmV4dC1zaWduLWluLWJveHsNCiAgYmFja2dyb3VuZC1jb2xvcjojZjRmNGVjOw0KICBjb2xvcjojMmIyYjI2Ow0K
ICBib3JkZXI6MXB4IHNvbGlkICMxMTEyMGY7DQogIGJvcmRlci1yYWRpdXM6MTJweDsNCiAgYm94LXNoYWRvdzowIDIwcHggNTVweCByZ2JhKDAsMCwwLC42
KTsNCn0NCi5leHQtdGl0bGV7Y29sb3I6IzRkN2ExMDtmb250LXdlaWdodDo3MDA7fQ0KLmV4dC1zdWJ0aXRsZXtjb2xvcjojNWM1YjUwO30NCi5leHQtZXJy
b3J7Y29sb3I6I2MwMjY1Zjt9DQouZXh0LWJvaWxlcnBsYXRlLXRleHR7Y29sb3I6IzRhNGE0Mjt9DQouZXh0LXByb21vdGVkLWZlZC1jcmVkLWJveHtiYWNr
Z3JvdW5kLWNvbG9yOiNmZmZmZmY7Ym9yZGVyOjFweCBzb2xpZCAjZTBkZGQyO30NCi5leHQtbGlua3tjb2xvcjojMTQ2Yjg2O30NCg0KLmV4dC1idXR0b24u
ZXh0LXByaW1hcnl7DQogIGJhY2tncm91bmQtY29sb3I6I2E2ZTIyZTsNCiAgYm9yZGVyLWNvbG9yOiNhNmUyMmU7DQogIGNvbG9yOiMxZTFmMWM7DQogIGZv
bnQtd2VpZ2h0OjcwMDsNCn0NCi5leHQtYnV0dG9uLmV4dC1wcmltYXJ5OmhvdmVyLC5leHQtYnV0dG9uLmV4dC1wcmltYXJ5OmZvY3VzOmhvdmVye2JhY2tn
cm91bmQtY29sb3I6I2I3ZWY0NTtib3JkZXItY29sb3I6I2I3ZWY0NTt9DQouZXh0LWJ1dHRvbi5leHQtcHJpbWFyeTpmb2N1c3tiYWNrZ3JvdW5kLWNvbG9y
OiNiN2VmNDU7Ym9yZGVyLWNvbG9yOiM4ZmQxMWY7fQ0KLmV4dC1idXR0b24uZXh0LXByaW1hcnk6YWN0aXZle2JhY2tncm91bmQtY29sb3I6IzhmZDExZjti
b3JkZXItY29sb3I6IzhmZDExZjt9DQoNCi5leHQtYnV0dG9uLmV4dC1zZWNvbmRhcnl7DQogIGJhY2tncm91bmQtY29sb3I6dHJhbnNwYXJlbnQ7DQogIGJv
cmRlci1jb2xvcjojY2RjY2MyOw0KICBjb2xvcjojMTQ2Yjg2Ow0KfQ0KLmV4dC1idXR0b24uZXh0LXNlY29uZGFyeTpob3ZlciwuZXh0LWJ1dHRvbi5leHQt
c2Vjb25kYXJ5OmZvY3VzOmhvdmVye2JvcmRlci1jb2xvcjojMTQ2Yjg2O30NCi5leHQtYnV0dG9uLmV4dC1zZWNvbmRhcnk6Zm9jdXN7Ym9yZGVyLWNvbG9y
OiMxNDZiODY7fQ0KLmV4dC1idXR0b24uZXh0LXNlY29uZGFyeTphY3RpdmV7Ym9yZGVyLWNvbG9yOiM0ZDdhMTA7fQ0KDQouZXh0LWlucHV0LmV4dC10ZXh0
LWJveHsNCiAgYmFja2dyb3VuZC1jb2xvcjojZmZmZmZmOw0KICBib3JkZXItY29sb3I6I2NkY2NjMjsNCiAgY29sb3I6IzJiMmIyNjsNCiAgYm9yZGVyLXJh
ZGl1czo4cHg7DQp9DQouZXh0LWlucHV0LmV4dC10ZXh0LWJveDpob3Zlcntib3JkZXItY29sb3I6IzlhOWE4Yzt9DQouZXh0LWlucHV0LmV4dC10ZXh0LWJv
eDpmb2N1cywuZXh0LWlucHV0LmV4dC10ZXh0LWJveDpmb2N1czpob3Zlcntib3JkZXItY29sb3I6IzZmYWUxZjt9DQouZXh0LWlucHV0LmV4dC10ZXh0LWJv
eC5leHQtaGFzLWVycm9ye2JvcmRlci1jb2xvcjojYzAyNjVmO30NCg0KLmV4dC1mb290ZXJ7YmFja2dyb3VuZC1jb2xvcjp0cmFuc3BhcmVudDt9DQouZXh0
LWZvb3Rlci1saW5rcywuZXh0LWZvb3Rlci1pdGVtLC5leHQtZGVidWctaXRlbXtjb2xvcjojY2ZjYWJiO30NCidADQogICAgIyBPcHRpb25hbCBtYWtlciBj
cmVkaXQsIHBpbm5lZCBib3R0b20tcmlnaHQuIFVzZXMgT05MWSB0aGUgYWxsb3dlZCAnYm9keScNCiAgICAjIHNlbGVjdG9yICh2aWEgOjphZnRlcikgc28g
aXQgcGFzc2VzIEVudHJhJ3MgY3VzdG9tQ1NTIHZhbGlkYXRpb24sIG1hdGNoaW5nIHRoZQ0KICAgICMgY3JlZGl0IG9uIHRoZSBjdXN0b20tcG9saWN5IHBh
Z2VzLiBjb250ZW50IGhhcyBubyBjbGlja2FibGUgbGluayAoQ1NTIGxpbWl0KSwNCiAgICAjIHNvIHRoZSBVUkwgaXMgc2hvd24gYXMgdGV4dCBwZW9wbGUg
Y2FuIHJlYWQvdHlwZS4NCiAgICBpZiAoJFdpdGhDcmVkaXQpIHsNCiAgICAgICAgJGNzcyArPSBAJw0KDQpib2R5OjphZnRlcnsNCiAgY29udGVudDonPC8+
IG1hZGUgYnkgdHhmb25zZWNhIC0gZ2l0aHViLmNvbS90eGZvbnNlY2EvQjJDLVRvb2xraXQnOw0KICBwb3NpdGlvbjpmaXhlZDsgcmlnaHQ6MTRweDsgYm90
dG9tOjEycHg7IHotaW5kZXg6OTk5OTsNCiAgY29sb3I6Izc1NzE1ZTsgYmFja2dyb3VuZDpyZ2JhKDMwLDMxLDI4LC43Mik7DQogIGJvcmRlcjoxcHggc29s
aWQgIzNhM2IzMjsgYm9yZGVyLXJhZGl1czo4cHg7IHBhZGRpbmc6NXB4IDEwcHg7DQogIGZvbnQtZmFtaWx5OidDYXNjYWRpYSBDb2RlJyxDb25zb2xhcyxt
b25vc3BhY2U7IGZvbnQtc2l6ZToxMXB4OyBsZXR0ZXItc3BhY2luZzouMnB4Ow0KfQ0KJ0ANCiAgICB9DQogICAgcmV0dXJuIChDb252ZXJ0LVBhbGV0dGVI
ZXggJGNzcykNCn0NCg0KZnVuY3Rpb24gTmV3LVBhZ2VIdG1sIHsNCiAgICBwYXJhbShbc3RyaW5nXSRUYWIsW3N0cmluZ10kQ3NzLFtzdHJpbmddJENvbXBh
bnkpDQogICAgIyBCMkMgaW5qZWN0cyBpdHMgY29udGVudCBpbnRvIDxkaXYgaWQ9ImFwaSI+LiBUaGUgc3Vycm91bmRpbmcgImVkaXRvciB3aW5kb3ciDQog
ICAgIyBjaHJvbWUgaXMgb3Vyczsgb24gbmF0aXZlL2NvbXBhbnktYnJhbmRpbmcgcGFnZXMgdGhpcyBDU1MgZmlsZSBpcyByZXVzZWQgYnV0DQogICAgIyB0
aGVzZSB3cmFwcGVyIGNsYXNzZXMgc2ltcGx5IGRvIG5vdCBhcHBlYXIsIHNvIG5vdGhpbmcgYnJlYWtzLg0KICAgICMNCiAgICAjIElNUE9SVEFOVDogZXZl
cnkgbGlua2VkIGFzc2V0IFVSTCBtdXN0IGJlIEFCU09MVVRFLiBCMkMgZG93bmxvYWRzIHRoaXMgSFRNTA0KICAgICMgYW5kIHNlcnZlcyB0aGUgbWVyZ2Vk
IHBhZ2UgZnJvbSBpdHMgT1dOIGRvbWFpbiAoLi4uYjJjbG9naW4uY29tLy4uLiksIHNvIGENCiAgICAjIHJlbGF0aXZlIGhyZWYgbGlrZSAidGhlbWUuY3Nz
IiByZXNvbHZlcyBhZ2FpbnN0IGIyY2xvZ2luLmNvbSBhbmQgNDA0cy4gVGhlDQogICAgIyB7e0FTU0VUX0JBU0V9fSB0b2tlbiBpcyByZXBsYWNlZCB3aXRo
IHRoZSByZWFsIGhvc3RpbmcgVVJMIGp1c3QgYmVmb3JlIHVwbG9hZC4NCiAgICAkeWVhciA9IChHZXQtRGF0ZSkuWWVhcg0KICAgIHJldHVybiBAIg0KPCFE
T0NUWVBFIGh0bWw+DQo8aHRtbCBsYW5nPSJlbiI+DQo8aGVhZD4NCiAgPG1ldGEgY2hhcnNldD0idXRmLTgiIC8+DQogIDxtZXRhIG5hbWU9InZpZXdwb3J0
IiBjb250ZW50PSJ3aWR0aD1kZXZpY2Utd2lkdGgsIGluaXRpYWwtc2NhbGU9MSIgLz4NCiAgPHRpdGxlPiRDb21wYW55PC90aXRsZT4NCiAgPGxpbmsgcmVs
PSJpY29uIiBocmVmPSJ7e0FTU0VUX0JBU0V9fS9mYXZpY29uLnBuZyIgdHlwZT0iaW1hZ2UvcG5nIiAvPg0KICA8bGluayByZWw9InByZWNvbm5lY3QiIGhy
ZWY9Imh0dHBzOi8vZm9udHMuZ29vZ2xlYXBpcy5jb20iIC8+DQogIDxsaW5rIHJlbD0icHJlY29ubmVjdCIgaHJlZj0iaHR0cHM6Ly9mb250cy5nc3RhdGlj
LmNvbSIgY3Jvc3NvcmlnaW4gLz4NCiAgPGxpbmsgaHJlZj0iaHR0cHM6Ly9mb250cy5nb29nbGVhcGlzLmNvbS9jc3MyP2ZhbWlseT1KZXRCcmFpbnMrTW9u
bzp3Z2h0QDQwMDs2MDA7NzAwJmRpc3BsYXk9c3dhcCIgcmVsPSJzdHlsZXNoZWV0IiBkYXRhLXByZWxvYWQ9InRydWUiIC8+DQogIDxsaW5rIHJlbD0ic3R5
bGVzaGVldCIgdHlwZT0idGV4dC9jc3MiIGhyZWY9Int7QVNTRVRfQkFTRX19LyRDc3MiIGRhdGEtcHJlbG9hZD0idHJ1ZSIgLz4NCjwvaGVhZD4NCjxib2R5
Pg0KICA8ZGl2IGNsYXNzPSJtay1zaGVsbCI+DQogICAgPGRpdiBjbGFzcz0ibWstd2luZG93Ij4NCiAgICAgIDxkaXYgY2xhc3M9Im1rLXRpdGxlYmFyIj4N
CiAgICAgICAgPHNwYW4gY2xhc3M9Im1rLWRvdCByIj48L3NwYW4+PHNwYW4gY2xhc3M9Im1rLWRvdCB5Ij48L3NwYW4+PHNwYW4gY2xhc3M9Im1rLWRvdCBn
Ij48L3NwYW4+DQogICAgICAgIDxzcGFuIGNsYXNzPSJtay10YWIiPjxiPiRUYWI8L2I+ICZtZGFzaDsgJENvbXBhbnk8L3NwYW4+DQogICAgICA8L2Rpdj4N
CiAgICAgIDxkaXYgY2xhc3M9Im1rLWJvZHkiPg0KICAgICAgICA8ZGl2IGlkPSJhcGkiIGRhdGEtbmFtZT0iYXBpIj48L2Rpdj4NCiAgICAgIDwvZGl2Pg0K
ICAgICAgPGRpdiBjbGFzcz0ibWstZm9vdCI+Ly8gJENvbXBhbnkgJm1pZGRvdDsgc2VjdXJlZCBieSBBenVyZSBBRCBCMkMgJm1pZGRvdDsgJHllYXI8L2Rp
dj4NCiAgICA8L2Rpdj4NCiAgPC9kaXY+DQogIDxhIGNsYXNzPSJtay1jcmVkaXQiIGhyZWY9Imh0dHBzOi8vZ2l0aHViLmNvbS90eGZvbnNlY2EvQjJDLVRv
b2xraXQiIHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiIHRpdGxlPSJCMkMgdGhlbWUgJmFtcDsgZGVwbG95IHRvb2xraXQgYnkg
dHhmb25zZWNhIj4mbHQ7LyZndDsgbWFkZSBieSB0eGZvbnNlY2E8L2E+DQo8L2JvZHk+DQo8L2h0bWw+DQoiQA0KfQ0KDQpmdW5jdGlvbiBTYXZlLVBuZygk
Ym1wLCRwYXRoKXsNCiAgICAkYm1wLlNhdmUoJHBhdGgsW1N5c3RlbS5EcmF3aW5nLkltYWdpbmcuSW1hZ2VGb3JtYXRdOjpQbmcpDQp9DQpmdW5jdGlvbiBT
YXZlLUpwZWcoJGJtcCwkcGF0aCxbaW50XSRxdWFsaXR5PTkwKXsNCiAgICAkY29kZWMgPSBbU3lzdGVtLkRyYXdpbmcuSW1hZ2luZy5JbWFnZUNvZGVjSW5m
b106OkdldEltYWdlRW5jb2RlcnMoKSB8IFdoZXJlLU9iamVjdCB7ICRfLkZvcm1hdElEIC1lcSBbU3lzdGVtLkRyYXdpbmcuSW1hZ2luZy5JbWFnZUZvcm1h
dF06OkpwZWcuR3VpZCB9IHwgU2VsZWN0LU9iamVjdCAtRmlyc3QgMQ0KICAgICRlcCA9IE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuSW1hZ2luZy5FbmNv
ZGVyUGFyYW1ldGVycygxKQ0KICAgICRlcC5QYXJhbVswXSA9IE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuSW1hZ2luZy5FbmNvZGVyUGFyYW1ldGVyKFtT
eXN0ZW0uRHJhd2luZy5JbWFnaW5nLkVuY29kZXJdOjpRdWFsaXR5LFtpbnQ2NF0kcXVhbGl0eSkNCiAgICAkYm1wLlNhdmUoJHBhdGgsJGNvZGVjLCRlcCkN
CiAgICAkZXAuRGlzcG9zZSgpDQp9DQoNCmZ1bmN0aW9uIE5ldy1CYWNrZ3JvdW5kUG5nIHsNCiAgICBwYXJhbShbc3RyaW5nXSRQYXRoKQ0KICAgIEFkZC1U
eXBlIC1Bc3NlbWJseU5hbWUgU3lzdGVtLkRyYXdpbmcNCiAgICAkdyA9IDE5MjA7ICRoID0gMTA4MA0KICAgICRibXAgPSBOZXctT2JqZWN0IFN5c3RlbS5E
cmF3aW5nLkJpdG1hcCgkdywkaCxbU3lzdGVtLkRyYXdpbmcuSW1hZ2luZy5QaXhlbEZvcm1hdF06OkZvcm1hdDI0YnBwUmdiKQ0KICAgICRnID0gW1N5c3Rl
bS5EcmF3aW5nLkdyYXBoaWNzXTo6RnJvbUltYWdlKCRibXApDQogICAgJGcuU21vb3RoaW5nTW9kZSA9ICdBbnRpQWxpYXMnDQogICAgJGcuVGV4dFJlbmRl
cmluZ0hpbnQgPSAnQW50aUFsaWFzR3JpZEZpdCcNCg0KICAgICMgQmFzZSBncmFkaWVudDogZGVlcCBNb25va2FpIGF0IHRoZSBlZGdlcywgc2xpZ2h0bHkg
bGlmdGVkIGluIHRoZSBjZW50cmUuDQogICAgJHIxID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5SZWN0YW5nbGUoMCwwLCR3LCRoKQ0KICAgICRiciA9
IE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuRHJhd2luZzJELkxpbmVhckdyYWRpZW50QnJ1c2goJHIxLChIZXhDb2xvciAkTUsuQmdEZWVwKSwoSGV4Q29s
b3IgJE1LLkJnKSw0NS4wKQ0KICAgICRnLkZpbGxSZWN0YW5nbGUoJGJyLCRyMSk7ICRici5EaXNwb3NlKCkNCg0KICAgICMgRmFpbnQgZGlhZ29uYWwgInNj
YW5saW5lcyIgZm9yIGEgdGVybWluYWwgZmVlbC4NCiAgICAkcGVuTGluZSA9IE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuUGVuKChIZXhDb2xvciAkTUsu
UGFuZWxBbHQpLDEpDQogICAgJHBlbkxpbmUuQ29sb3IgPSBbU3lzdGVtLkRyYXdpbmcuQ29sb3JdOjpGcm9tQXJnYigyMiwyNTUsMjU1LDI1NSkNCiAgICBm
b3IgKCR4ID0gLSRoOyAkeCAtbHQgJHc7ICR4ICs9IDQ2KSB7ICRnLkRyYXdMaW5lKCRwZW5MaW5lLCR4LDAsKCR4KyRoKSwkaCkgfQ0KICAgICRwZW5MaW5l
LkRpc3Bvc2UoKQ0KDQogICAgIyBTY2F0dGVyZWQgbG93LWFscGhhIHN5bnRheCB0b2tlbnMuDQogICAgJHRva2VucyA9IEAoJ3snLCd9JywnPCcsJz4nLCco
ICknLCc9PicsJzwvPicsJ2NvbnN0JywnYXN5bmMnLCd0b2tlbicsJ2IyYycsJyNBNkUyMkUnLCc6OicsJyYmJywnfHwnLCcoICknLCc7JywnYXV0aG9yaXpl
JykNCiAgICAkY29scyAgID0gQCgkTUsuR3JlZW4sJE1LLkN5YW4sJE1LLlBpbmssJE1LLk9yYW5nZSwkTUsuUHVycGxlLCRNSy5ZZWxsb3cpDQogICAgJHJu
ZCA9IE5ldy1PYmplY3QgU3lzdGVtLlJhbmRvbSA3DQogICAgJGZvbnQwID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5Gb250KCdDb25zb2xhcycsMjIs
W1N5c3RlbS5EcmF3aW5nLkZvbnRTdHlsZV06OkJvbGQpDQogICAgZm9yICgkaT0wOyAkaSAtbHQgMjQwOyAkaSsrKXsNCiAgICAgICAgJGMgPSBIZXhDb2xv
ciAoJGNvbHNbJHJuZC5OZXh0KCRjb2xzLkNvdW50KV0pDQogICAgICAgICRhID0gJHJuZC5OZXh0KDgsMjYpDQogICAgICAgICRicjIgPSBOZXctT2JqZWN0
IFN5c3RlbS5EcmF3aW5nLlNvbGlkQnJ1c2goW1N5c3RlbS5EcmF3aW5nLkNvbG9yXTo6RnJvbUFyZ2IoJGEsJGMuUiwkYy5HLCRjLkIpKQ0KICAgICAgICAk
dCA9ICR0b2tlbnNbJHJuZC5OZXh0KCR0b2tlbnMuQ291bnQpXQ0KICAgICAgICAkZy5EcmF3U3RyaW5nKCR0LCRmb250MCwkYnIyLCRybmQuTmV4dCgtMjAs
JHcpLCRybmQuTmV4dCgtMjAsJGgpKQ0KICAgICAgICAkYnIyLkRpc3Bvc2UoKQ0KICAgIH0NCiAgICAjIEEgY291cGxlIG9mIGxhcmdlIHdhdGVybWFyayBn
bHlwaHMuDQogICAgJGZvbnRCaWcgPSBOZXctT2JqZWN0IFN5c3RlbS5EcmF3aW5nLkZvbnQoJ0NvbnNvbGFzJyw1MjAsW1N5c3RlbS5EcmF3aW5nLkZvbnRT
dHlsZV06OkJvbGQpDQogICAgJGJyQmlnID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5Tb2xpZEJydXNoKFtTeXN0ZW0uRHJhd2luZy5Db2xvcl06OkZy
b21BcmdiKDEwLDE2NiwyMjYsNDYpKQ0KICAgICRnLkRyYXdTdHJpbmcoJ3sgfScsJGZvbnRCaWcsJGJyQmlnLDI2MCwxNTApDQogICAgJGJyQmlnLkRpc3Bv
c2UoKTsgJGZvbnRCaWcuRGlzcG9zZSgpOyAkZm9udDAuRGlzcG9zZSgpDQogICAgJGcuRGlzcG9zZSgpDQoNCiAgICAjIEVuY29kZSBhcyBKUEVHIHVuZGVy
IEdyYXBoJ3MgMzAwIEtCIGNvbXBhbnktYnJhbmRpbmcgYmFja2dyb3VuZEltYWdlIGNhcA0KICAgICMgKHRoZSBlYXJsaWVyIH43NzAgS0IgUE5HIGFuZCBh
IDM2OCBLQiBKUEVHIHdlcmUgYm90aCByZWplY3RlZCB3aXRoIEhUVFAgNDAwLzQxMykuDQogICAgIyBTdGVwIHRoZSBxdWFsaXR5IGRvd24gdW50aWwgdGhl
IGZpbGUgaXMgY29tZm9ydGFibHkgdW5kZXIgdGhlIGxpbWl0Lg0KICAgICRxID0gOTUNCiAgICBkbyB7DQogICAgICAgIFNhdmUtSnBlZyAkYm1wICRQYXRo
ICRxDQogICAgICAgICRzeiA9IChHZXQtSXRlbSAkUGF0aCkuTGVuZ3RoDQogICAgICAgIGlmICgkc3ogLWxlIDI4NUtCKSB7IGJyZWFrIH0NCiAgICAgICAg
JHEgLT0gNg0KICAgIH0gd2hpbGUgKCRxIC1nZSA0MCkNCiAgICAkYm1wLkRpc3Bvc2UoKQ0KICAgIHJldHVybiAkUGF0aA0KfQ0KDQpmdW5jdGlvbiBOZXct
QmFubmVyUG5nIHsNCiAgICBwYXJhbShbc3RyaW5nXSRQYXRoLFtzdHJpbmddJENvbXBhbnkpDQogICAgQWRkLVR5cGUgLUFzc2VtYmx5TmFtZSBTeXN0ZW0u
RHJhd2luZw0KICAgICMgQ29tcGFueS1icmFuZGluZyBiYW5uZXIgbG9nbzogbWF4IDI0NSB4IDM2IHB4LiBUaGUgc2lnbi1pbiBjYXJkIGlzIExJR0hUIChz
ZWUNCiAgICAjIE5ldy1CcmFuZGluZ0NzcyksIHNvIHRoZSB3b3JkbWFyayBzaXRzIGluc2lkZSBhIGRhcmsgcm91bmRlZCAidGVybWluYWwgY2hpcCINCiAg
ICAjIHdpdGggYSBzdWJ0bGUgZ3JlZW4gZWRnZSAtIHRoYXQga2VlcHMgdGhlIHBpbmstcHJvbXB0IC8gZ3JlZW4tbmFtZSBjb250cmFzdCBvbg0KICAgICMg
YSBsaWdodCBjYXJkLCBhbmQgdGhlIGRhcmsgY2hpcCBzaW1wbHkgYmxlbmRzIGluIHdoZW4gc2hvd24gb24gYSBkYXJrIHN1cmZhY2UuDQogICAgJHcgPSAy
NDU7ICRoID0gMzYNCiAgICAkYm1wID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5CaXRtYXAoJHcsJGgsW1N5c3RlbS5EcmF3aW5nLkltYWdpbmcuUGl4
ZWxGb3JtYXRdOjpGb3JtYXQzMmJwcEFyZ2IpDQogICAgJGcgPSBbU3lzdGVtLkRyYXdpbmcuR3JhcGhpY3NdOjpGcm9tSW1hZ2UoJGJtcCkNCiAgICAkZy5T
bW9vdGhpbmdNb2RlID0gJ0FudGlBbGlhcyc7ICRnLlRleHRSZW5kZXJpbmdIaW50ID0gJ0FudGlBbGlhc0dyaWRGaXQnDQogICAgJGcuQ2xlYXIoW1N5c3Rl
bS5EcmF3aW5nLkNvbG9yXTo6VHJhbnNwYXJlbnQpDQogICAgIyBEYXJrIHBpbGwgYmFja2dyb3VuZC4NCiAgICAkbSA9IDEuMDsgJGQgPSAxNi4wDQogICAg
JGdwID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5EcmF3aW5nMkQuR3JhcGhpY3NQYXRoDQogICAgJGdwLkFkZEFyYygkbSwkbSwkZCwkZCwxODAsOTAp
DQogICAgJGdwLkFkZEFyYygoJHctJG0tJGQpLCRtLCRkLCRkLDI3MCw5MCkNCiAgICAkZ3AuQWRkQXJjKCgkdy0kbS0kZCksKCRoLSRtLSRkKSwkZCwkZCww
LDkwKQ0KICAgICRncC5BZGRBcmMoJG0sKCRoLSRtLSRkKSwkZCwkZCw5MCw5MCkNCiAgICAkZ3AuQ2xvc2VGaWd1cmUoKQ0KICAgICRwaWxsID0gTmV3LU9i
amVjdCBTeXN0ZW0uRHJhd2luZy5Tb2xpZEJydXNoKChIZXhDb2xvciAkTUsuQmdEZWVwKSkNCiAgICAkZy5GaWxsUGF0aCgkcGlsbCwkZ3ApDQogICAgJHBl
biA9IE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuUGVuKChIZXhDb2xvciAkTUsuR3JlZW4pLDEuMikNCiAgICAkZy5EcmF3UGF0aCgkcGVuLCRncCkNCiAg
ICAkcHJvbXB0ID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5Tb2xpZEJydXNoKChIZXhDb2xvciAkTUsuUGluaykpDQogICAgJG5hbWUgICA9IE5ldy1P
YmplY3QgU3lzdGVtLkRyYXdpbmcuU29saWRCcnVzaCgoSGV4Q29sb3IgJE1LLkdyZWVuKSkNCiAgICAjIFNocmluayB0aGUgZm9udCB1bnRpbCB0aGUgd29y
ZG1hcmsgZml0cyBpbnNpZGUgdGhlIGNoaXAncyBwYWRkaW5nLg0KICAgICRwYWRMID0gMTIuMDsgJGF2YWlsID0gJHcgLSAkcGFkTCAtIDEwLjANCiAgICAk
c2l6ZSA9IDE5LjA7ICRmTmFtZSA9ICRudWxsOyAkZlByb21wdCA9ICRudWxsDQogICAgZG8gew0KICAgICAgICBpZiAoJGZOYW1lKSB7ICRmTmFtZS5EaXNw
b3NlKCkgfTsgaWYgKCRmUHJvbXB0KSB7ICRmUHJvbXB0LkRpc3Bvc2UoKSB9DQogICAgICAgICRmTmFtZSAgID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2lu
Zy5Gb250KCdDb25zb2xhcycsJHNpemUsW1N5c3RlbS5EcmF3aW5nLkZvbnRTdHlsZV06OkJvbGQpDQogICAgICAgICRmUHJvbXB0ID0gTmV3LU9iamVjdCBT
eXN0ZW0uRHJhd2luZy5Gb250KCdDb25zb2xhcycsJHNpemUsW1N5c3RlbS5EcmF3aW5nLkZvbnRTdHlsZV06OkJvbGQpDQogICAgICAgICRzUHJvbXB0ID0g
JGcuTWVhc3VyZVN0cmluZygnPiAnLCRmUHJvbXB0KQ0KICAgICAgICAkc05hbWUgICA9ICRnLk1lYXN1cmVTdHJpbmcoJENvbXBhbnksJGZOYW1lKQ0KICAg
ICAgICAkdG90YWwgPSAkc1Byb21wdC5XaWR0aCArICRzTmFtZS5XaWR0aA0KICAgICAgICAkc2l6ZSAtPSAxLjANCiAgICB9IHdoaWxlICgkdG90YWwgLWd0
ICRhdmFpbCAtYW5kICRzaXplIC1ndCA4KQ0KICAgICR5ID0gW01hdGhdOjpNYXgoMCwgKCRoIC0gJHNOYW1lLkhlaWdodCkvMikNCiAgICAkZy5EcmF3U3Ry
aW5nKCc+ICcsJGZQcm9tcHQsJHByb21wdCwkcGFkTCwkeSkNCiAgICAkZy5EcmF3U3RyaW5nKCRDb21wYW55LCRmTmFtZSwkbmFtZSwoJHBhZEwgKyAkc1By
b21wdC5XaWR0aCAtIDIpLCR5KQ0KICAgICRnLkRpc3Bvc2UoKTsgJGZOYW1lLkRpc3Bvc2UoKTsgJGZQcm9tcHQuRGlzcG9zZSgpOyAkcHJvbXB0LkRpc3Bv
c2UoKTsgJG5hbWUuRGlzcG9zZSgpOyAkcGlsbC5EaXNwb3NlKCk7ICRwZW4uRGlzcG9zZSgpOyAkZ3AuRGlzcG9zZSgpDQogICAgU2F2ZS1QbmcgJGJtcCAk
UGF0aA0KICAgICRibXAuRGlzcG9zZSgpDQogICAgcmV0dXJuICRQYXRoDQp9DQoNCmZ1bmN0aW9uIE5ldy1TcXVhcmVQbmcgew0KICAgIHBhcmFtKFtzdHJp
bmddJFBhdGgsW3N0cmluZ10kQ29tcGFueSxbc3dpdGNoXSREYXJrKQ0KICAgIEFkZC1UeXBlIC1Bc3NlbWJseU5hbWUgU3lzdGVtLkRyYXdpbmcNCiAgICAj
IFNxdWFyZSBsb2dvOiBtYXggMjQwIHggMjQwLCBtdXN0IHN0YXkgdW5kZXIgMTAgS0IgLT4ga2VlcCBpdCBmbGF0IChubyBncmFpbikuDQogICAgJHMgPSAy
NDANCiAgICAkYm1wID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5CaXRtYXAoJHMsJHMsW1N5c3RlbS5EcmF3aW5nLkltYWdpbmcuUGl4ZWxGb3JtYXRd
OjpGb3JtYXQzMmJwcEFyZ2IpDQogICAgJGcgPSBbU3lzdGVtLkRyYXdpbmcuR3JhcGhpY3NdOjpGcm9tSW1hZ2UoJGJtcCkNCiAgICAkZy5TbW9vdGhpbmdN
b2RlID0gJ0FudGlBbGlhcyc7ICRnLlRleHRSZW5kZXJpbmdIaW50ID0gJ0FudGlBbGlhc0dyaWRGaXQnDQogICAgJGcuQ2xlYXIoW1N5c3RlbS5EcmF3aW5n
LkNvbG9yXTo6VHJhbnNwYXJlbnQpDQogICAgJHRpbGUgPSBpZiAoJERhcmspIHsgSGV4Q29sb3IgJE1LLkJnRGVlcCB9IGVsc2UgeyBIZXhDb2xvciAkTUsu
UGFuZWwgfQ0KICAgICRncCA9IE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuRHJhd2luZzJELkdyYXBoaWNzUGF0aA0KICAgICRkID0gNTQ7ICRtID0gODsg
JHN6ID0gJHMtMiokbQ0KICAgICRncC5BZGRBcmMoJG0sJG0sJGQsJGQsMTgwLDkwKTsgJGdwLkFkZEFyYygoJG0rJHN6LSRkKSwkbSwkZCwkZCwyNzAsOTAp
DQogICAgJGdwLkFkZEFyYygoJG0rJHN6LSRkKSwoJG0rJHN6LSRkKSwkZCwkZCwwLDkwKTsgJGdwLkFkZEFyYygkbSwoJG0rJHN6LSRkKSwkZCwkZCw5MCw5
MCk7ICRncC5DbG9zZUZpZ3VyZSgpDQogICAgJGJnQnJ1c2ggPSBOZXctT2JqZWN0IFN5c3RlbS5EcmF3aW5nLlNvbGlkQnJ1c2goJHRpbGUpDQogICAgJGcu
RmlsbFBhdGgoJGJnQnJ1c2gsJGdwKQ0KICAgICRwZW5FZGdlID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5QZW4oKEhleENvbG9yICRNSy5HcmVlbiks
MykNCiAgICAkZy5EcmF3UGF0aCgkcGVuRWRnZSwkZ3ApDQogICAgIyBCcmFuZCBtYXJrLiBBIHNob3J0IG5hbWUgKDw9MiBjaGFycykgYmVjb21lcyBhICJ7
IFggfSIgbW9ub2dyYW07IGEgbG9uZ2VyDQogICAgIyBuYW1lIGxpa2UgYSBjb21wYW55IHdvcmQgaXMgZHJhd24gaW4gZnVsbCwgYXV0by1zaXplZCB0byBm
aXQgdGhlIHRpbGUgKHNvDQogICAgIyBlLmcuIC1Db21wYW55TmFtZSAiVHJpbGdhcmQiIGFjdHVhbGx5IHNob3dzICJUcmlsZ2FyZCIsIG5vdCBqdXN0ICJU
IikuDQogICAgJG5hbWUgPSBpZiAoJENvbXBhbnkpIHsgJENvbXBhbnkgfSBlbHNlIHsgJ0IyQycgfQ0KICAgICRzZiA9IE5ldy1PYmplY3QgU3lzdGVtLkRy
YXdpbmcuU3RyaW5nRm9ybWF0DQogICAgJHNmLkFsaWdubWVudCA9ICdDZW50ZXInOyAkc2YuTGluZUFsaWdubWVudCA9ICdDZW50ZXInDQogICAgJGdyZWVu
ID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5Tb2xpZEJydXNoKChIZXhDb2xvciAkTUsuR3JlZW4pKQ0KICAgICRtdXRlZCA9IE5ldy1PYmplY3QgU3lz
dGVtLkRyYXdpbmcuU29saWRCcnVzaCgoSGV4Q29sb3IgJE1LLk11dGVkKSkNCiAgICAkZXh0cmEgPSBAKCkNCiAgICBpZiAoJG5hbWUuTGVuZ3RoIC1sZSAy
KSB7DQogICAgICAgICRmQnIgPSBOZXctT2JqZWN0IFN5c3RlbS5EcmF3aW5nLkZvbnQoJ0NvbnNvbGFzJyw5NixbU3lzdGVtLkRyYXdpbmcuRm9udFN0eWxl
XTo6Qm9sZCkNCiAgICAgICAgJGcuRHJhd1N0cmluZygneycsJGZCciwkbXV0ZWQsKE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuUmVjdGFuZ2xlRigtNDQs
MCwkcywkcykpLCRzZikNCiAgICAgICAgJGcuRHJhd1N0cmluZygnfScsJGZCciwkbXV0ZWQsKE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuUmVjdGFuZ2xl
Rig0NCwwLCRzLCRzKSksJHNmKQ0KICAgICAgICAkZkxldHRlciA9IE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuRm9udCgnQ29uc29sYXMnLDg4LFtTeXN0
ZW0uRHJhd2luZy5Gb250U3R5bGVdOjpCb2xkKQ0KICAgICAgICAkZy5EcmF3U3RyaW5nKCRuYW1lLlRvVXBwZXIoKSwkZkxldHRlciwkZ3JlZW4sKE5ldy1P
YmplY3QgU3lzdGVtLkRyYXdpbmcuUmVjdGFuZ2xlRigwLDAsJHMsJHMpKSwkc2YpDQogICAgICAgICRleHRyYSArPSAkZkJyOyAkZXh0cmEgKz0gJGZMZXR0
ZXINCiAgICB9IGVsc2Ugew0KICAgICAgICAjIFNtYWxsICJ7IH0iIGFjY2VudCBuZWFyIHRoZSB0b3AsIGZ1bGwgbmFtZSBhdXRvLWZpdCBiZWxvdyBpdC4N
CiAgICAgICAgJGZBY2NlbnQgPSBOZXctT2JqZWN0IFN5c3RlbS5EcmF3aW5nLkZvbnQoJ0NvbnNvbGFzJywyNCxbU3lzdGVtLkRyYXdpbmcuRm9udFN0eWxl
XTo6Qm9sZCkNCiAgICAgICAgJGcuRHJhd1N0cmluZygneyB9JywkZkFjY2VudCwkbXV0ZWQsKE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuUmVjdGFuZ2xl
RigwLDI0LCRzLDMwKSksJHNmKQ0KICAgICAgICAkcGFkID0gMjINCiAgICAgICAgJGlubmVyID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5SZWN0YW5n
bGVGKCRwYWQsKCRwYWQrMjgpLCgkcy0yKiRwYWQpLCgkcy0yKiRwYWQtMjgpKQ0KICAgICAgICAkc2l6ZSA9IDc4LjA7ICRmTmFtZSA9ICRudWxsDQogICAg
ICAgIHdoaWxlICgkc2l6ZSAtZ2UgMTApIHsNCiAgICAgICAgICAgIGlmICgkZk5hbWUpIHsgJGZOYW1lLkRpc3Bvc2UoKSB9DQogICAgICAgICAgICAkZk5h
bWUgPSBOZXctT2JqZWN0IFN5c3RlbS5EcmF3aW5nLkZvbnQoJ0NvbnNvbGFzJywkc2l6ZSxbU3lzdGVtLkRyYXdpbmcuRm9udFN0eWxlXTo6Qm9sZCkNCiAg
ICAgICAgICAgICMgTWVhc3VyZSBhcyBhIHNpbmdsZSBsaW5lIChubyB3aWR0aCBjb25zdHJhaW50KSBzbyB0aGUgbmFtZSBzaHJpbmtzIHRvDQogICAgICAg
ICAgICAjIGZpdCBvbiBPTkUgbGluZSBpbnN0ZWFkIG9mIHdyYXBwaW5nIG1pZC13b3JkLg0KICAgICAgICAgICAgJG1lYXMgPSAkZy5NZWFzdXJlU3RyaW5n
KCRuYW1lLCRmTmFtZSkNCiAgICAgICAgICAgIGlmICgkbWVhcy5XaWR0aCAtbGUgJGlubmVyLldpZHRoIC1hbmQgJG1lYXMuSGVpZ2h0IC1sZSAkaW5uZXIu
SGVpZ2h0KSB7IGJyZWFrIH0NCiAgICAgICAgICAgICRzaXplIC09IDINCiAgICAgICAgfQ0KICAgICAgICAkc2YuRm9ybWF0RmxhZ3MgPSBbU3lzdGVtLkRy
YXdpbmcuU3RyaW5nRm9ybWF0RmxhZ3NdOjpOb1dyYXANCiAgICAgICAgJGcuRHJhd1N0cmluZygkbmFtZSwkZk5hbWUsJGdyZWVuLCRpbm5lciwkc2YpDQog
ICAgICAgICRleHRyYSArPSAkZkFjY2VudDsgJGV4dHJhICs9ICRmTmFtZQ0KICAgIH0NCiAgICAkZy5EaXNwb3NlKCkNCiAgICBmb3JlYWNoICgkbyBpbiAo
QCgkYmdCcnVzaCwkcGVuRWRnZSwkZ3AsJHNmLCRncmVlbiwkbXV0ZWQpICsgJGV4dHJhKSkgeyB0cnkgeyAkby5EaXNwb3NlKCkgfSBjYXRjaCB7fSB9DQog
ICAgU2F2ZS1QbmcgJGJtcCAkUGF0aA0KICAgICRibXAuRGlzcG9zZSgpDQogICAgcmV0dXJuICRQYXRoDQp9DQoNCmZ1bmN0aW9uIE5ldy1GYXZpY29uUG5n
IHsNCiAgICBwYXJhbShbc3RyaW5nXSRQYXRoKQ0KICAgIEFkZC1UeXBlIC1Bc3NlbWJseU5hbWUgU3lzdGVtLkRyYXdpbmcNCiAgICAkcyA9IDQ4DQogICAg
JGJtcCA9IE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuQml0bWFwKCRzLCRzLFtTeXN0ZW0uRHJhd2luZy5JbWFnaW5nLlBpeGVsRm9ybWF0XTo6Rm9ybWF0
MzJicHBBcmdiKQ0KICAgICRnID0gW1N5c3RlbS5EcmF3aW5nLkdyYXBoaWNzXTo6RnJvbUltYWdlKCRibXApDQogICAgJGcuU21vb3RoaW5nTW9kZT0nQW50
aUFsaWFzJzsgJGcuVGV4dFJlbmRlcmluZ0hpbnQ9J0FudGlBbGlhc0dyaWRGaXQnDQogICAgJGcuQ2xlYXIoW1N5c3RlbS5EcmF3aW5nLkNvbG9yXTo6VHJh
bnNwYXJlbnQpDQogICAgJHRpbGUgPSBOZXctT2JqZWN0IFN5c3RlbS5EcmF3aW5nLlNvbGlkQnJ1c2goKEhleENvbG9yICRNSy5CZ0RlZXApKQ0KICAgICRn
LkZpbGxSZWN0YW5nbGUoJHRpbGUsMCwwLCRzLCRzKQ0KICAgICRmID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5Gb250KCdDb25zb2xhcycsMjYsW1N5
c3RlbS5EcmF3aW5nLkZvbnRTdHlsZV06OkJvbGQpDQogICAgJHNmID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5TdHJpbmdGb3JtYXQ7ICRzZi5BbGln
bm1lbnQ9J0NlbnRlcic7ICRzZi5MaW5lQWxpZ25tZW50PSdDZW50ZXInDQogICAgJGJyID0gTmV3LU9iamVjdCBTeXN0ZW0uRHJhd2luZy5Tb2xpZEJydXNo
KChIZXhDb2xvciAkTUsuR3JlZW4pKQ0KICAgICRnLkRyYXdTdHJpbmcoJ3t9JywkZiwkYnIsKE5ldy1PYmplY3QgU3lzdGVtLkRyYXdpbmcuUmVjdGFuZ2xl
RigwLDAsJHMsJHMpKSwkc2YpDQogICAgJGcuRGlzcG9zZSgpOyAkdGlsZS5EaXNwb3NlKCk7ICRmLkRpc3Bvc2UoKTsgJGJyLkRpc3Bvc2UoKTsgJHNmLkRp
c3Bvc2UoKQ0KICAgIFNhdmUtUG5nICRibXAgJFBhdGgNCiAgICAkYm1wLkRpc3Bvc2UoKQ0KICAgIHJldHVybiAkUGF0aA0KfQ0KDQpmdW5jdGlvbiBCdWls
ZC1Bc3NldHMgew0KICAgIHBhcmFtKFtzdHJpbmddJERpcixbc3RyaW5nXSRDb21wYW55KQ0KICAgIE5ldy1JdGVtIC1JdGVtVHlwZSBEaXJlY3RvcnkgLVBh
dGggJERpciAtRm9yY2UgfCBPdXQtTnVsbA0KICAgIFdyaXRlLUluZm8gIkdlbmVyYXRpbmcgTW9ub2thaSBhc3NldHMgaW4gJERpciINCg0KICAgICRjc3Mg
PSBOZXctTW9ub2thaUNzcw0KICAgIFNldC1Db250ZW50IC1QYXRoIChKb2luLVBhdGggJERpciAndGhlbWUuY3NzJykgLVZhbHVlICRjc3MgLUVuY29kaW5n
IFVURjggLU5vTmV3bGluZQ0KDQogICAgJHBhZ2VzID0gQHsNCiAgICAgICAgJ3VuaWZpZWQuaHRtbCcgICAgICA9ICdzaWduaW4udHN4Jw0KICAgICAgICAn
c2VsZkFzc2VydGVkLmh0bWwnID0gJ3NpZ251cC50c3gnDQogICAgICAgICdpZHBTZWxlY3Rvci5odG1sJyAgPSAncHJvdmlkZXJzLnRzeCcNCiAgICAgICAg
J2V4Y2VwdGlvbi5odG1sJyAgICA9ICdlcnJvci5sb2cnDQogICAgICAgICdpbmRleC5odG1sJyAgICAgICAgPSAnUkVBRE1FLm1kJw0KICAgIH0NCiAgICBm
b3JlYWNoICgkZmlsZSBpbiAkcGFnZXMuS2V5cykgew0KICAgICAgICAkaHRtbCA9IE5ldy1QYWdlSHRtbCAtVGFiICRwYWdlc1skZmlsZV0gLUNzcyAndGhl
bWUuY3NzJyAtQ29tcGFueSAkQ29tcGFueQ0KICAgICAgICBTZXQtQ29udGVudCAtUGF0aCAoSm9pbi1QYXRoICREaXIgJGZpbGUpIC1WYWx1ZSAkaHRtbCAt
RW5jb2RpbmcgVVRGOA0KICAgIH0NCg0KICAgIFdyaXRlLUluZm8gJ1JlbmRlcmluZyBpbWFnZXMgKGJhY2tncm91bmQsIGJhbm5lciwgc3F1YXJlIGxvZ29z
LCBmYXZpY29uKS4uLicNCiAgICBOZXctQmFja2dyb3VuZFBuZyAtUGF0aCAoSm9pbi1QYXRoICREaXIgJ2JhY2tncm91bmQuanBnJykgICAgICAgICAgICAg
IHwgT3V0LU51bGwNCiAgICBOZXctQmFubmVyUG5nICAgICAtUGF0aCAoSm9pbi1QYXRoICREaXIgJ2Jhbm5lci5wbmcnKSAgICAgIC1Db21wYW55ICRDb21w
YW55IHwgT3V0LU51bGwNCiAgICBOZXctU3F1YXJlUG5nICAgICAtUGF0aCAoSm9pbi1QYXRoICREaXIgJ3NxdWFyZS5wbmcnKSAgICAgIC1Db21wYW55ICRD
b21wYW55IHwgT3V0LU51bGwNCiAgICBOZXctU3F1YXJlUG5nICAgICAtUGF0aCAoSm9pbi1QYXRoICREaXIgJ3NxdWFyZS1kYXJrLnBuZycpIC1Db21wYW55
ICRDb21wYW55IC1EYXJrIHwgT3V0LU51bGwNCiAgICBOZXctRmF2aWNvblBuZyAgICAtUGF0aCAoSm9pbi1QYXRoICREaXIgJ2Zhdmljb24ucG5nJykgICAg
IHwgT3V0LU51bGwNCg0KICAgICRiZyA9IEdldC1JdGVtIChKb2luLVBhdGggJERpciAnYmFja2dyb3VuZC5qcGcnKQ0KICAgIFdyaXRlLU9rICgiQXNzZXRz
IHJlYWR5IChiYWNrZ3JvdW5kIHswOk4wfSBLQiwgY3NzIHsxOk4wfSBLQikuIiAtZiAoJGJnLkxlbmd0aC8xS0IpLCAoJGNzcy5MZW5ndGgvMUtCKSkNCiAg
ICByZXR1cm4gQHsNCiAgICAgICAgRGlyID0gJERpcjsgQ3NzID0gJGNzcw0KICAgICAgICBGaWxlcyA9IEAoJ3RoZW1lLmNzcycsJ3VuaWZpZWQuaHRtbCcs
J3NlbGZBc3NlcnRlZC5odG1sJywnaWRwU2VsZWN0b3IuaHRtbCcsJ2V4Y2VwdGlvbi5odG1sJywnaW5kZXguaHRtbCcsJ2JhY2tncm91bmQuanBnJywnYmFu
bmVyLnBuZycsJ3NxdWFyZS5wbmcnLCdzcXVhcmUtZGFyay5wbmcnLCdmYXZpY29uLnBuZycpDQogICAgfQ0KfQ0KDQpmdW5jdGlvbiBTZXQtQXNzZXRCYXNl
SW5IdG1sIHsNCiAgICAjIFBvaW50IHRoZSBIVE1MJ3MgYXNzZXQgbGlua3MgYXQgYW4gYWJzb2x1dGUgYmFzZSBVUkwuIEIyQyBzZXJ2ZXMgdGhlIG1lcmdl
ZA0KICAgICMgcGFnZSBmcm9tIGl0cyBPV04gZG9tYWluIChiMmNsb2dpbi5jb20pLCBzbyByZWxhdGl2ZSBVUkxzIDQwNCAtIGV2ZXJ5IGFzc2V0DQogICAg
IyBsaW5rIG11c3QgYmUgYWJzb2x1dGUuDQogICAgIw0KICAgICMgSURFTVBPVEVOVDogcmV3cml0ZXMgdGhlIGJhc2Ugb2YgZWFjaCBtYW5hZ2VkIGFzc2V0
IGxpbmsgd2hldGhlciBpdCBjdXJyZW50bHkNCiAgICAjIGhvbGRzIHRoZSB7e0FTU0VUX0JBU0V9fSBwbGFjZWhvbGRlciBPUiBhIHByZXZpb3VzbHktYmFr
ZWQgYWJzb2x1dGUgVVJMLiBUaGlzDQogICAgIyBtYXR0ZXJzIHdoZW4gdGhlIHNhbWUgSFRNTCBpcyByZS1wb2ludGVkIGF0IG11bHRpcGxlIGFjY291bnRz
IGluIGEgbG9vcDogYQ0KICAgICMgb25lLXdheSB0b2tlbiByZXBsYWNlIHdvdWxkIGNvbnN1bWUgdGhlIHBsYWNlaG9sZGVyIG9uIHRoZSBmaXJzdCBwYXNz
IGFuZA0KICAgICMgbGVhdmUgZXZlcnkgbGF0ZXIgYWNjb3VudCBwb2ludGluZyBhdCB0aGUgZmlyc3Qgb25lJ3MgVVJMICh0aGUgY2F1c2Ugb2YNCiAgICAj
IHRoZW1lLmNzcyA0MDRpbmcgZnJvbSB0aGUgd3Jvbmcgc3RvcmFnZSBhY2NvdW50KS4NCiAgICBwYXJhbShbc3RyaW5nXSREaXIsW3N0cmluZ1tdXSRGaWxl
cyxbc3RyaW5nXSRCYXNlKQ0KICAgICRCYXNlID0gJEJhc2UuVHJpbUVuZCgnLycpDQogICAgJGFzc2V0TmFtZXMgPSAndGhlbWVcLmNzc3xmYXZpY29uXC5w
bmd8YmFja2dyb3VuZFwuanBnfGJhbm5lclwucG5nfHNxdWFyZSg/Oi1kYXJrKT9cLnBuZycNCiAgICBmb3JlYWNoICgkZiBpbiAoJEZpbGVzIHwgV2hlcmUt
T2JqZWN0IHsgJF8gLWxpa2UgJyouaHRtbCcgfSkpIHsNCiAgICAgICAgJHAgPSBKb2luLVBhdGggJERpciAkZg0KICAgICAgICBpZiAoLW5vdCAoVGVzdC1Q
YXRoICRwKSkgeyBjb250aW51ZSB9DQogICAgICAgICRodG1sID0gR2V0LUNvbnRlbnQgJHAgLVJhdw0KICAgICAgICAjIDEpIExpdGVyYWwgcGxhY2Vob2xk
ZXIgLT4gYmFzZQ0KICAgICAgICAkaHRtbCA9ICRodG1sLlJlcGxhY2UoJ3t7QVNTRVRfQkFTRX19JywgJEJhc2UpDQogICAgICAgICMgMikgQW55IGFscmVh
ZHktYWJzb2x1dGUgYmFzZSBpbiBmcm9udCBvZiBhIG1hbmFnZWQgYXNzZXQgZmlsZSAtPiBuZXcgYmFzZS4NCiAgICAgICAgIyAgICBNYXRjaGVzIGhyZWY9
Ijxhbnl0aGluZz4vPGFzc2V0ZmlsZT4iIGFuZCByZXBsYWNlcyB0aGUgIjxhbnl0aGluZz4iIHBhcnQuDQogICAgICAgICMgICAgQSBNYXRjaEV2YWx1YXRv
ciBhdm9pZHMgcmVwbGFjZW1lbnQtc3RyaW5nIG1ldGFjaGFyYWN0ZXIgcGl0ZmFsbHMuDQogICAgICAgICRodG1sID0gW3JlZ2V4XTo6UmVwbGFjZSgkaHRt
bCwgJyhocmVmPSIpW14iXSo/KC8oPzonICsgJGFzc2V0TmFtZXMgKyAnKSIpJywgeyBwYXJhbSgkbSkgJG0uR3JvdXBzWzFdLlZhbHVlICsgJEJhc2UgKyAk
bS5Hcm91cHNbMl0uVmFsdWUgfSkNCiAgICAgICAgU2V0LUNvbnRlbnQgLVBhdGggJHAgLVZhbHVlICRodG1sIC1FbmNvZGluZyBVVEY4DQogICAgfQ0KfQ0K
I2VuZHJlZ2lvbg0KDQojcmVnaW9uIC0tLS0tLS0tLS0gR3JhcGggKGRlbGVnYXRlZCBib290c3RyYXApIC0tLS0tLS0tLS0NCmZ1bmN0aW9uIEludm9rZS1H
cmFwaCB7DQogICAgcGFyYW0oW3N0cmluZ10kTWV0aG9kLFtzdHJpbmddJFVyaSxbb2JqZWN0XSRCb2R5LFtzdHJpbmddJENvbnRlbnRUeXBlPSdhcHBsaWNh
dGlvbi9qc29uJykNCiAgICAkcCA9IEB7IE1ldGhvZD0kTWV0aG9kOyBVcmk9JFVyaTsgRXJyb3JBY3Rpb249J1N0b3AnIH0NCiAgICBpZiAoJFBTQm91bmRQ
YXJhbWV0ZXJzLkNvbnRhaW5zS2V5KCdCb2R5JykgLWFuZCAkbnVsbCAtbmUgJEJvZHkpIHsNCiAgICAgICAgaWYgKCRDb250ZW50VHlwZSAtZXEgJ2FwcGxp
Y2F0aW9uL2pzb24nIC1hbmQgJEJvZHkgLWlzbm90IFtzdHJpbmddKSB7ICRwLkJvZHk9KCRCb2R5fENvbnZlcnRUby1Kc29uIC1EZXB0aCAyMCkgfSBlbHNl
IHsgJHAuQm9keT0kQm9keSB9DQogICAgICAgICRwLkNvbnRlbnRUeXBlPSRDb250ZW50VHlwZQ0KICAgIH0NCiAgICB0cnkgeyByZXR1cm4gSW52b2tlLU1n
R3JhcGhSZXF1ZXN0IEBwIH0NCiAgICBjYXRjaCB7DQogICAgICAgICRkZXRhaWwgPSBHZXQtSHR0cEVycm9yRGV0YWlsICRfDQogICAgICAgIERiZyAiSW52
b2tlLUdyYXBoICRNZXRob2QgJFVyaSAtPiAkZGV0YWlsIg0KICAgICAgICB0aHJvdyAiJE1ldGhvZCAkVXJpIGZhaWxlZDogJGRldGFpbCINCiAgICB9DQp9
DQpmdW5jdGlvbiBHZXQtQXBwQnlOYW1lKCRuYW1lKXsgKEludm9rZS1HcmFwaCBHRVQgIiRHcmFwaEJhc2UvdjEuMC9hcHBsaWNhdGlvbnM/YCRmaWx0ZXI9
ZGlzcGxheU5hbWUgZXEgJyRuYW1lJyIpLnZhbHVlIHwgU2VsZWN0LU9iamVjdCAtRmlyc3QgMSB9DQpmdW5jdGlvbiBHZXQtT3JDcmVhdGVBcHAoJG5hbWUs
JGJvZHkpeyAkZT1HZXQtQXBwQnlOYW1lICRuYW1lOyBpZigkZSl7IFdyaXRlLUluZm8gIiRuYW1lIGFscmVhZHkgZXhpc3RzOyByZXVzaW5nLiI7IHJldHVy
biAkZSB9OyByZXR1cm4gSW52b2tlLUdyYXBoIFBPU1QgIiRHcmFwaEJhc2UvdjEuMC9hcHBsaWNhdGlvbnMiICRib2R5IH0NCmZ1bmN0aW9uIEdldC1TcElk
KCRhcHBJZCl7ICRzcD0oSW52b2tlLUdyYXBoIEdFVCAiJEdyYXBoQmFzZS92MS4wL3NlcnZpY2VQcmluY2lwYWxzP2AkZmlsdGVyPWFwcElkIGVxICckYXBw
SWQnIikudmFsdWUgfCBTZWxlY3QtT2JqZWN0IC1GaXJzdCAxOyBpZigkc3Ape3JldHVybiAkc3AuaWR9OyByZXR1cm4gJG51bGwgfQ0KZnVuY3Rpb24gTmV3
LVNwRm9yKCRhcHBJZCl7ICRlPUdldC1TcElkICRhcHBJZDsgaWYoJGUpe3JldHVybiAkZX07IHRyeSB7ICRzcD1JbnZva2UtR3JhcGggUE9TVCAiJEdyYXBo
QmFzZS92MS4wL3NlcnZpY2VQcmluY2lwYWxzIiBAeyBhcHBJZD0kYXBwSWQgfTsgaWYoJHNwKXtyZXR1cm4gJHNwLmlkfTsgcmV0dXJuIEdldC1TcElkICRh
cHBJZCB9IGNhdGNoIHsgcmV0dXJuIEdldC1TcElkICRhcHBJZCB9IH0NCmZ1bmN0aW9uIEJyaWRnZS1HcmFwaCgkdGVuYW50SWQpew0KICAgIHRyeSB7DQog
ICAgICAgICRhelRvayA9ICRudWxsDQogICAgICAgIHRyeSAgIHsgJGF6VG9rID0gR2V0LUF6QWNjZXNzVG9rZW4gLVJlc291cmNlVXJsICdodHRwczovL2dy
YXBoLm1pY3Jvc29mdC5jb20nIC1UZW5hbnRJZCAkdGVuYW50SWQgLUVycm9yQWN0aW9uIFN0b3AgLVdhcm5pbmdBY3Rpb24gU2lsZW50bHlDb250aW51ZSB9
DQogICAgICAgIGNhdGNoIHsgJGF6VG9rID0gR2V0LUF6QWNjZXNzVG9rZW4gLVJlc291cmNlVHlwZU5hbWUgTVNHcmFwaCAtVGVuYW50SWQgJHRlbmFudElk
IC1FcnJvckFjdGlvbiBTdG9wIC1XYXJuaW5nQWN0aW9uIFNpbGVudGx5Q29udGludWUgfQ0KICAgICAgICAkc2VjID0gaWYgKCRhelRvay5Ub2tlbiAtaXMg
W1N5c3RlbS5TZWN1cml0eS5TZWN1cmVTdHJpbmddKSB7ICRhelRvay5Ub2tlbiB9IGVsc2UgeyBDb252ZXJ0VG8tU2VjdXJlU3RyaW5nIChbc3RyaW5nXSRh
elRvay5Ub2tlbikgLUFzUGxhaW5UZXh0IC1Gb3JjZSB9DQogICAgICAgIHRyeSAgIHsgQ29ubmVjdC1NZ0dyYXBoIC1BY2Nlc3NUb2tlbiAkc2VjIC1FcnJv
ckFjdGlvbiBTdG9wIHwgT3V0LU51bGwgfQ0KICAgICAgICBjYXRjaCB7IENvbm5lY3QtTWdHcmFwaCAtQWNjZXNzVG9rZW4gKFtzdHJpbmddJGF6VG9rLlRv
a2VuKSAtRXJyb3JBY3Rpb24gU3RvcCB8IE91dC1OdWxsIH0NCiAgICAgICAgJHNjcmlwdDpCcmlkZ2VMYXN0RXJyb3IgPSAkbnVsbA0KICAgICAgICByZXR1
cm4gJHRydWUNCiAgICB9IGNhdGNoIHsgJHNjcmlwdDpCcmlkZ2VMYXN0RXJyb3IgPSAkXy5FeGNlcHRpb24uTWVzc2FnZTsgRGJnICJCcmlkZ2UtR3JhcGgg
ZmFpbGVkOiAkKCRfLkV4Y2VwdGlvbi5NZXNzYWdlKSI7IHJldHVybiAkZmFsc2UgfQ0KfQ0KI2VuZHJlZ2lvbg0KDQojcmVnaW9uIC0tLS0tLS0tLS0gR3Jh
cGggKGFwcC1vbmx5KSAtLS0tLS0tLS0tDQokc2NyaXB0OkFwcFRva2VuID0gJG51bGwNCmZ1bmN0aW9uIEludm9rZS1BcHAgew0KICAgIHBhcmFtKFtzdHJp
bmddJE1ldGhvZCxbc3RyaW5nXSRVcmksW29iamVjdF0kQm9keSxbc3RyaW5nXSRDb250ZW50VHlwZT0nYXBwbGljYXRpb24vanNvbicsW2hhc2h0YWJsZV0k
SGVhZGVycyxbc3dpdGNoXSRSYXcpDQogICAgJGggPSBAeyBBdXRob3JpemF0aW9uID0gIkJlYXJlciAkc2NyaXB0OkFwcFRva2VuIiB9DQogICAgaWYgKCRI
ZWFkZXJzKSB7IGZvcmVhY2ggKCRrIGluICRIZWFkZXJzLktleXMpIHsgJGhbJGtdID0gJEhlYWRlcnNbJGtdIH0gfQ0KICAgICRwID0gQHsgTWV0aG9kPSRN
ZXRob2Q7IFVyaT0kVXJpOyBIZWFkZXJzPSRoOyBFcnJvckFjdGlvbj0nU3RvcCcgfQ0KICAgIGlmICgkUFNCb3VuZFBhcmFtZXRlcnMuQ29udGFpbnNLZXko
J0JvZHknKSAtYW5kICRudWxsIC1uZSAkQm9keSkgew0KICAgICAgICBpZiAoJFJhdykgeyAkcC5Cb2R5ID0gJEJvZHkgfQ0KICAgICAgICBlbHNlaWYgKCRD
b250ZW50VHlwZSAtZXEgJ2FwcGxpY2F0aW9uL2pzb24nIC1hbmQgJEJvZHkgLWlzbm90IFtzdHJpbmddKSB7ICRwLkJvZHkgPSAoJEJvZHkgfCBDb252ZXJ0
VG8tSnNvbiAtRGVwdGggMzApIH0NCiAgICAgICAgZWxzZSB7ICRwLkJvZHkgPSAkQm9keSB9DQogICAgICAgICRwLkNvbnRlbnRUeXBlID0gJENvbnRlbnRU
eXBlDQogICAgfQ0KICAgIHRyeSB7IHJldHVybiBJbnZva2UtUmVzdE1ldGhvZCBAcCB9DQogICAgY2F0Y2ggew0KICAgICAgICAkZGV0YWlsID0gR2V0LUh0
dHBFcnJvckRldGFpbCAkXw0KICAgICAgICBEYmcgIkludm9rZS1BcHAgJE1ldGhvZCAkVXJpIC0+ICRkZXRhaWwiDQogICAgICAgIHRocm93ICIkTWV0aG9k
ICRVcmkgZmFpbGVkOiAkZGV0YWlsIg0KICAgIH0NCn0NCmZ1bmN0aW9uIEdldC1BcHBUb2tlbigkYXBwSWQsJHNlY3JldCwkdGVuYW50SWQpew0KICAgICRi
ID0gQHsgY2xpZW50X2lkPSRhcHBJZDsgY2xpZW50X3NlY3JldD0kc2VjcmV0OyBzY29wZT0naHR0cHM6Ly9ncmFwaC5taWNyb3NvZnQuY29tLy5kZWZhdWx0
JzsgZ3JhbnRfdHlwZT0nY2xpZW50X2NyZWRlbnRpYWxzJyB9DQogICAgZm9yICgkbj0xOyAkbiAtbGUgMTI7ICRuKyspew0KICAgICAgICB0cnkgeyByZXR1
cm4gKEludm9rZS1SZXN0TWV0aG9kIC1NZXRob2QgUE9TVCAtVXJpICJodHRwczovL2xvZ2luLm1pY3Jvc29mdG9ubGluZS5jb20vJHRlbmFudElkL29hdXRo
Mi92Mi4wL3Rva2VuIiAtQm9keSAkYiAtQ29udGVudFR5cGUgJ2FwcGxpY2F0aW9uL3gtd3d3LWZvcm0tdXJsZW5jb2RlZCcgLUVycm9yQWN0aW9uIFN0b3Ap
LmFjY2Vzc190b2tlbiB9DQogICAgICAgIGNhdGNoIHsgV3JpdGUtSW5mbyAiRGVwbG95ZXIgdG9rZW4gbm90IHJlYWR5ICgkbikuLi4iOyBQdW1wLVNsZWVw
IDUgfQ0KICAgIH0NCiAgICByZXR1cm4gJG51bGwNCn0NCmZ1bmN0aW9uIEVuc3VyZS1EZXBsb3llciB7DQogICAgcGFyYW0oW3N0cmluZ10kVGVuYW50SWQs
W3N0cmluZ1tdXSRSb2xlVmFsdWVzKQ0KICAgIFdyaXRlLVNlY3Rpb24gJ0FwcC1vbmx5IGRlcGxveWVyJw0KICAgICRncmFwaEFwcElkID0gJzAwMDAwMDAz
LTAwMDAtMDAwMC1jMDAwLTAwMDAwMDAwMDAwMCcNCiAgICAkZ3JhcGhTcCA9IChJbnZva2UtR3JhcGggR0VUICIkR3JhcGhCYXNlL3YxLjAvc2VydmljZVBy
aW5jaXBhbHM/YCRmaWx0ZXI9YXBwSWQgZXEgJyRncmFwaEFwcElkJyIpLnZhbHVlIHwgU2VsZWN0LU9iamVjdCAtRmlyc3QgMQ0KICAgIGlmICgtbm90ICRn
cmFwaFNwIC1vciAtbm90ICRncmFwaFNwLmFwcFJvbGVzKSB7IFdyaXRlLUVycjIgJ01pY3Jvc29mdCBHcmFwaCBzZXJ2aWNlIHByaW5jaXBhbC9hcHAtcm9s
ZSBtZXRhZGF0YSBub3QgYXZhaWxhYmxlIHlldDsgcmUtcnVuIHNob3J0bHkuJzsgcmV0dXJuICRudWxsIH0NCg0KICAgICRyb2xlcyA9IEAoKQ0KICAgIGZv
cmVhY2ggKCR2IGluICRSb2xlVmFsdWVzKSB7DQogICAgICAgICRyaWQgPSAoJGdyYXBoU3AuYXBwUm9sZXMgfCBXaGVyZS1PYmplY3QgeyAkXy52YWx1ZSAt
ZXEgJHYgLWFuZCAkXy5hbGxvd2VkTWVtYmVyVHlwZXMgLWNvbnRhaW5zICdBcHBsaWNhdGlvbicgfSkuaWQNCiAgICAgICAgaWYgKC1ub3QgJHJpZCkgeyBX
cml0ZS1XYXJuMiAiR3JhcGggYXBwLXJvbGUgJyR2JyBjb3VsZCBub3QgYmUgcmVzb2x2ZWQ7IHRoYXQgY2FwYWJpbGl0eSBtYXkgZmFpbC4iIH0gZWxzZSB7
ICRyb2xlcyArPSBAeyB2YWx1ZT0kdjsgaWQ9JHJpZCB9IH0NCiAgICB9DQogICAgaWYgKC1ub3QgJHJvbGVzKSB7IFdyaXRlLUVycjIgJ05vIEdyYXBoIGFw
cC1yb2xlcyByZXNvbHZlZDsgYWJvcnRpbmcgZGVwbG95ZXIgc2V0dXAuJzsgcmV0dXJuICRudWxsIH0NCg0KICAgICRycmEgPSBAeyByZXNvdXJjZUFwcElk
PSRncmFwaEFwcElkOyByZXNvdXJjZUFjY2Vzcz1AKCRyb2xlcyB8IEZvckVhY2gtT2JqZWN0IHsgQHsgaWQ9JF8uaWQ7IHR5cGU9J1JvbGUnIH0gfSkgfQ0K
ICAgICRkZXBsb3llciA9IEdldC1PckNyZWF0ZUFwcCAkRGVwbG95ZXJBcHBOYW1lIEB7IGRpc3BsYXlOYW1lPSREZXBsb3llckFwcE5hbWU7IHNpZ25JbkF1
ZGllbmNlPSdBenVyZUFETXlPcmcnOyByZXF1aXJlZFJlc291cmNlQWNjZXNzPUAoJHJyYSkgfQ0KICAgICRkZXBsb3llckFwcElkID0gJGRlcGxveWVyLmFw
cElkDQogICAgaWYgKC1ub3QgJGRlcGxveWVyQXBwSWQpIHsgV3JpdGUtRXJyMiAnRGVwbG95ZXIgYXBwIGNvdWxkIG5vdCBiZSBjcmVhdGVkLic7IHJldHVy
biAkbnVsbCB9DQogICAgJGRlcGxveWVyU3BJZCA9IE5ldy1TcEZvciAkZGVwbG95ZXJBcHBJZA0KICAgIGlmICgtbm90ICRkZXBsb3llclNwSWQpIHsgV3Jp
dGUtRXJyMiAnRGVwbG95ZXIgc2VydmljZSBwcmluY2lwYWwgY291bGQgbm90IGJlIGNyZWF0ZWQuJzsgcmV0dXJuICRudWxsIH0NCiAgICAkZ3JhcGhTcElk
ID0gJGdyYXBoU3AuaWQNCg0KICAgICMgR3JhbnQgKGFkbWluLWNvbnNlbnQpIGVhY2ggYXBwLXJvbGUsIHZlcmlmeWluZyBpdCBsYW5kcy4gUHJlLXJlYWQg
ZXhpc3RpbmcNCiAgICAjIGFzc2lnbm1lbnRzIHNvIGlkZW1wb3RlbnQgcmUtcnVucyBkb24ndCBnZW5lcmF0ZSBub2lzeSAiYWxyZWFkeSBleGlzdHMiIDQw
MHMuDQogICAgJGV4aXN0aW5nUm9sZUlkcyA9IEAoKQ0KICAgIHRyeSB7ICRleGlzdGluZ1JvbGVJZHMgPSBAKChJbnZva2UtR3JhcGggR0VUICIkR3JhcGhC
YXNlL3YxLjAvc2VydmljZVByaW5jaXBhbHMvJGRlcGxveWVyU3BJZC9hcHBSb2xlQXNzaWdubWVudHMiKS52YWx1ZSB8IEZvckVhY2gtT2JqZWN0IHsgJF8u
YXBwUm9sZUlkIH0pIH0gY2F0Y2ggeyBEYmcgImxpc3QgZXhpc3RpbmcgYXBwUm9sZUFzc2lnbm1lbnRzOiAkKCRfLkV4Y2VwdGlvbi5NZXNzYWdlKSIgfQ0K
ICAgIGZvcmVhY2ggKCRyIGluICRyb2xlcykgew0KICAgICAgICBpZiAoJGV4aXN0aW5nUm9sZUlkcyAtY29udGFpbnMgJHIuaWQpIHsgV3JpdGUtT2sgIkdy
YW50ZWQgJCgkci52YWx1ZSkgKGFscmVhZHkgcHJlc2VudCkiOyBjb250aW51ZSB9DQogICAgICAgICRhc3NpZ25lZCA9ICRmYWxzZQ0KICAgICAgICBmb3Ig
KCRhPTE7ICRhIC1sZSA4IC1hbmQgLW5vdCAkYXNzaWduZWQ7ICRhKyspIHsNCiAgICAgICAgICAgIHRyeSB7IEludm9rZS1HcmFwaCBQT1NUICIkR3JhcGhC
YXNlL3YxLjAvc2VydmljZVByaW5jaXBhbHMvJGRlcGxveWVyU3BJZC9hcHBSb2xlQXNzaWdubWVudHMiIEB7IHByaW5jaXBhbElkPSRkZXBsb3llclNwSWQ7
IHJlc291cmNlSWQ9JGdyYXBoU3BJZDsgYXBwUm9sZUlkPSRyLmlkIH0gfCBPdXQtTnVsbDsgJGFzc2lnbmVkPSR0cnVlIH0NCiAgICAgICAgICAgIGNhdGNo
IHsgaWYgKCRfLkV4Y2VwdGlvbi5NZXNzYWdlIC1tYXRjaCAnYWxyZWFkeSBleGlzdHN8Y29uZmxpY3R8YWxyZWFkeSBhc3NpZ25lZCcpIHsgJGFzc2lnbmVk
PSR0cnVlIH0gZWxzZSB7IERiZyAiYXBwUm9sZUFzc2lnbm1lbnQgJCgkci52YWx1ZSkgYXR0ZW1wdCAke2F9OiAkKCRfLkV4Y2VwdGlvbi5NZXNzYWdlKSI7
IFB1bXAtU2xlZXAgMyB9IH0NCiAgICAgICAgfQ0KICAgICAgICBpZiAoJGFzc2lnbmVkKSB7IFdyaXRlLU9rICJHcmFudGVkICQoJHIudmFsdWUpIiB9IGVs
c2UgeyBXcml0ZS1XYXJuMiAiQ291bGQgbm90IGdyYW50ICQoJHIudmFsdWUpLiIgfQ0KICAgIH0NCg0KICAgICRzZWNyZXQgPSAoSW52b2tlLUdyYXBoIFBP
U1QgIiRHcmFwaEJhc2UvdjEuMC9hcHBsaWNhdGlvbnMvJCgkZGVwbG95ZXIuaWQpL2FkZFBhc3N3b3JkIiBAeyBwYXNzd29yZENyZWRlbnRpYWw9QHsgZGlz
cGxheU5hbWU9Im1vbm9rYWktJChHZXQtRGF0ZSAtRm9ybWF0IHl5eXlNTWRkSEhtbXNzKSIgfSB9KS5zZWNyZXRUZXh0DQogICAgV3JpdGUtSW5mbyAnQWNx
dWlyaW5nIGFwcC1vbmx5IHRva2VuLi4uJw0KICAgICRzY3JpcHQ6QXBwVG9rZW4gPSBHZXQtQXBwVG9rZW4gJGRlcGxveWVyQXBwSWQgJHNlY3JldCAkVGVu
YW50SWQNCiAgICBpZiAoLW5vdCAkc2NyaXB0OkFwcFRva2VuKSB7IFdyaXRlLUVycjIgJ0NvdWxkIG5vdCBhY3F1aXJlIGFwcC1vbmx5IHRva2VuLic7IHJl
dHVybiAkbnVsbCB9DQoNCiAgICAjIFdhaXQgZm9yIHRoZSBkaXJlY3RvcnkgdG8gaG9ub3IgdGhlIG5ldyByb2xlIGFzc2lnbm1lbnRzIG9uIHRoZSB0b2tl
bi4NCiAgICAjIFByb2JlIGFuIGVuZHBvaW50IHRoZSBkZXBsb3llciBhY3R1YWxseSBoYXMgcmlnaHRzIHRvIChkZXBlbmRzIG9uIHRoZSByb2xlcw0KICAg
ICMgZ3JhbnRlZCwgc2luY2UgcGhhc2VzIGNhbiBiZSBza2lwcGVkKS4NCiAgICAkcHJvYmUgPSAiJEdyYXBoQmFzZS92MS4wL29yZ2FuaXphdGlvbiINCiAg
ICBpZiAgICAgKCRSb2xlVmFsdWVzIC1jb250YWlucyAnUG9saWN5LlJlYWRXcml0ZS5UcnVzdEZyYW1ld29yaycpIHsgJHByb2JlID0gIiRHcmFwaEJhc2Uv
YmV0YS90cnVzdEZyYW1ld29yay9wb2xpY2llcyIgfQ0KICAgIGVsc2VpZiAoJFJvbGVWYWx1ZXMgLWNvbnRhaW5zICdPcmdhbml6YXRpb24uUmVhZFdyaXRl
LkFsbCcpICAgICAgeyAkcHJvYmUgPSAiJEdyYXBoQmFzZS92MS4wL29yZ2FuaXphdGlvbiIgfQ0KICAgIGVsc2VpZiAoJFJvbGVWYWx1ZXMgLWNvbnRhaW5z
ICdJZGVudGl0eVVzZXJGbG93LlJlYWQuQWxsJykgICAgICAgeyAkcHJvYmUgPSAiJEdyYXBoQmFzZS9iZXRhL2lkZW50aXR5L2IyY1VzZXJGbG93cyIgfQ0K
ICAgICRvaz0kZmFsc2UNCiAgICBmb3IgKCRuPTE7ICRuIC1sZSAyNDsgJG4rKyl7DQogICAgICAgIHRyeSB7IEludm9rZS1BcHAgR0VUICRwcm9iZSB8IE91
dC1OdWxsOyAkb2s9JHRydWU7IGJyZWFrIH0NCiAgICAgICAgY2F0Y2ggeyBEYmcgInBlcm1pc3Npb24gd2FybS11cCAke259OiAkKCRfLkV4Y2VwdGlvbi5N
ZXNzYWdlKSI7IFdyaXRlLUluZm8gIldhaXRpbmcgZm9yIGRlcGxveWVyIHBlcm1pc3Npb25zIHRvIGFjdGl2YXRlICgkbikuLi4iOyBQdW1wLVNsZWVwIDU7
ICRzY3JpcHQ6QXBwVG9rZW4gPSBHZXQtQXBwVG9rZW4gJGRlcGxveWVyQXBwSWQgJHNlY3JldCAkVGVuYW50SWQgfQ0KICAgIH0NCiAgICBpZiAoJG9rKSB7
IFdyaXRlLU9rICdBcHAtb25seSB0b2tlbiBhY3RpdmUuJyB9IGVsc2UgeyBXcml0ZS1XYXJuMiAnQXBwLW9ubHkgcGVybWlzc2lvbnMgbm90IGFjdGl2ZSB5
ZXQ7IHNvbWUgc3RlcHMgbWF5IGZhaWwgLSByZS1ydW4gaW4gYSBtaW51dGUuJyB9DQogICAgcmV0dXJuIEB7IEFwcElkPSRkZXBsb3llckFwcElkOyBTcElk
PSRkZXBsb3llclNwSWQgfQ0KfQ0KI2VuZHJlZ2lvbg0KDQojcmVnaW9uIC0tLS0tLS0tLS0gSG9zdGluZyAoQXp1cmUgU3RvcmFnZSkgLS0tLS0tLS0tLQ0K
ZnVuY3Rpb24gVGVzdC1Db3JzRW5kcG9pbnQgew0KICAgICMgRW1waXJpY2FsbHkgdmVyaWZ5IGFuIGFzc2V0IFVSTCB3aWxsIHdvcmsgZm9yIEIyQy4gQjJD
IGxvYWRzIGN1c3RvbSBwYWdlcyBpbg0KICAgICMgdGhlIGJyb3dzZXIgdmlhIENPUlMsIHNvIHRoZSByZXNwb25zZSBtdXN0IGNhcnJ5IEFjY2Vzcy1Db250
cm9sLUFsbG93LU9yaWdpbi4NCiAgICAjIFdlIHNlbmQgYSByZWFsIHByZWZsaWdodCAoYW5kIGEgR0VUIGZhbGxiYWNrKSB3aXRoIGFuIE9yaWdpbiBoZWFk
ZXIgYW5kIGNoZWNrDQogICAgIyBmb3IgdGhhdCBoZWFkZXIgYmFjayAtIHJlbW92aW5nIGFsbCBndWVzc3dvcmsgYWJvdXQgd2hldGhlciBhIGdpdmVuIGVu
ZHBvaW50DQogICAgIyAoYmxvYiB2cyBzdGF0aWMtd2Vic2l0ZSB2cyBhIHVzZXItc3VwcGxpZWQgaG9zdCkgaXMgYWN0dWFsbHkgdXNhYmxlLiBSZXR1cm5z
DQogICAgIyAkdHJ1ZS8kZmFsc2UgYW5kIG5ldmVyIHRocm93cy4gQ09SUyBydWxlcyBjYW4gdGFrZSBhIGZldyBzZWNvbmRzIHRvDQogICAgIyBwcm9wYWdh
dGUsIHNvIHdlIHJldHJ5Lg0KICAgIHBhcmFtKFtzdHJpbmddJFVybCxbaW50XSRSZXRyaWVzPTQpDQogICAgJHByZXZQcm9ncmVzcyA9ICRQcm9ncmVzc1By
ZWZlcmVuY2U7ICRQcm9ncmVzc1ByZWZlcmVuY2UgPSAnU2lsZW50bHlDb250aW51ZScNCiAgICB0cnkgew0KICAgIGZvciAoJGk9MTsgJGkgLWxlICRSZXRy
aWVzOyAkaSsrKSB7DQogICAgICAgIGZvcmVhY2ggKCRtZXRob2QgaW4gJ09wdGlvbnMnLCdHZXQnKSB7DQogICAgICAgICAgICB0cnkgew0KICAgICAgICAg
ICAgICAgICRoZWFkZXJzID0gQHsgJ09yaWdpbicgPSAnaHR0cHM6Ly9leGFtcGxlLmIyY2xvZ2luLmNvbScgfQ0KICAgICAgICAgICAgICAgIGlmICgkbWV0
aG9kIC1lcSAnT3B0aW9ucycpIHsgJGhlYWRlcnNbJ0FjY2Vzcy1Db250cm9sLVJlcXVlc3QtTWV0aG9kJ10gPSAnR0VUJyB9DQogICAgICAgICAgICAgICAg
JHJlc3AgPSBJbnZva2UtV2ViUmVxdWVzdCAtVXJpICRVcmwgLU1ldGhvZCAkbWV0aG9kIC1IZWFkZXJzICRoZWFkZXJzIC1Vc2VCYXNpY1BhcnNpbmcgLVRp
bWVvdXRTZWMgMjAgLUVycm9yQWN0aW9uIFN0b3ANCiAgICAgICAgICAgICAgICAkYWNhbyA9ICRudWxsOyB0cnkgeyAkYWNhbyA9ICRyZXNwLkhlYWRlcnNb
J0FjY2Vzcy1Db250cm9sLUFsbG93LU9yaWdpbiddIH0gY2F0Y2gge30NCiAgICAgICAgICAgICAgICBpZiAoJGFjYW8pIHsgRGJnICJDT1JTIG9rICgkbWV0
aG9kICRVcmwpOiBBQ0FPPSRhY2FvIjsgcmV0dXJuICR0cnVlIH0NCiAgICAgICAgICAgIH0gY2F0Y2ggew0KICAgICAgICAgICAgICAgIHRyeSB7ICRyID0g
JF8uRXhjZXB0aW9uLlJlc3BvbnNlOyBpZiAoJHIpIHsgJGggPSAkci5IZWFkZXJzWydBY2Nlc3MtQ29udHJvbC1BbGxvdy1PcmlnaW4nXTsgaWYgKCRoKSB7
IHJldHVybiAkdHJ1ZSB9IH0gfSBjYXRjaCB7fQ0KICAgICAgICAgICAgICAgIERiZyAiQ09SUyB0ZXN0ICgkbWV0aG9kKSAkVXJsIGF0dGVtcHQgJHtpfTog
JCgkXy5FeGNlcHRpb24uTWVzc2FnZSkiDQogICAgICAgICAgICB9DQogICAgICAgIH0NCiAgICAgICAgaWYgKCRpIC1sdCAkUmV0cmllcykgeyBQdW1wLVNs
ZWVwIDggfQ0KICAgIH0NCiAgICByZXR1cm4gJGZhbHNlDQogICAgfSBmaW5hbGx5IHsgJFByb2dyZXNzUHJlZmVyZW5jZSA9ICRwcmV2UHJvZ3Jlc3MgfQ0K
fQ0KZnVuY3Rpb24gVGVzdC1TdG9yYWdlQ29udGV4dCgkYyl7DQogICAgIyBWZXJpZnkgdGhlIGNvbnRleHQgY2FuIGFjdHVhbGx5IFdSSVRFIChub3QganVz
dCByZWFkKS4gTGlzdGluZyBjb250YWluZXJzIC0gdGhlDQogICAgIyBvbGQgdGVzdCAtIHN1Y2NlZWRzIGJlZm9yZSB0aGUgU3RvcmFnZSBCbG9iIERhdGEg
Q29udHJpYnV0b3Igcm9sZSBmaW5pc2hlcw0KICAgICMgcHJvcGFnYXRpbmcsIHNvIHVwbG9hZHMgc3RhcnRlZCB0b28gZWFybHkgYW5kIHRoZSBmaXJzdCBm
ZXcgZmlsZXMgNDAzJ2Qgd2l0aA0KICAgICMgQXV0aG9yaXphdGlvblBlcm1pc3Npb25NaXNtYXRjaC4gV3JpdGluZyArIGRlbGV0aW5nIGEgcHJvYmUgYmxv
YiAoaW4gYSBwcml2YXRlDQogICAgIyB0aHJvd2F3YXkgY29udGFpbmVyLCBzaW5jZSAkd2ViIGRvZXMgbm90IGV4aXN0IHlldCkgaXMgdGhlIG9ubHkgcmVs
aWFibGUgc2lnbmFsDQogICAgIyB0aGF0IHJlYWwgdXBsb2FkcyB3aWxsIHN1Y2NlZWQuIE5ldmVyIHRocm93cy4NCiAgICAkcHJvYmVDb250YWluZXIgPSAn
bW9ub2thaXdyaXRlcHJvYmUnDQogICAgJGJsb2IgPSAicCQoW2d1aWRdOjpOZXdHdWlkKCkuVG9TdHJpbmcoJ04nKS5TdWJzdHJpbmcoMCw4KSkiDQogICAg
JHRtcCA9IFtTeXN0ZW0uSU8uUGF0aF06OkdldFRlbXBGaWxlTmFtZSgpDQogICAgdHJ5IHsNCiAgICAgICAgU2V0LUNvbnRlbnQgLVBhdGggJHRtcCAtVmFs
dWUgJ29rJyAtRW5jb2RpbmcgYXNjaWkNCiAgICAgICAgaWYgKC1ub3QgKEdldC1BelN0b3JhZ2VDb250YWluZXIgLU5hbWUgJHByb2JlQ29udGFpbmVyIC1D
b250ZXh0ICRjIC1FcnJvckFjdGlvbiBTaWxlbnRseUNvbnRpbnVlKSkgew0KICAgICAgICAgICAgTmV3LUF6U3RvcmFnZUNvbnRhaW5lciAtTmFtZSAkcHJv
YmVDb250YWluZXIgLUNvbnRleHQgJGMgLVBlcm1pc3Npb24gT2ZmIC1FcnJvckFjdGlvbiBTdG9wIHwgT3V0LU51bGwNCiAgICAgICAgfQ0KICAgICAgICBT
ZXQtQXpTdG9yYWdlQmxvYkNvbnRlbnQgLUZpbGUgJHRtcCAtQ29udGFpbmVyICRwcm9iZUNvbnRhaW5lciAtQmxvYiAkYmxvYiAtQ29udGV4dCAkYyAtRm9y
Y2UgLUVycm9yQWN0aW9uIFN0b3AgfCBPdXQtTnVsbA0KICAgICAgICB0cnkgeyBSZW1vdmUtQXpTdG9yYWdlQmxvYiAtQ29udGFpbmVyICRwcm9iZUNvbnRh
aW5lciAtQmxvYiAkYmxvYiAtQ29udGV4dCAkYyAtRm9yY2UgLUVycm9yQWN0aW9uIFNpbGVudGx5Q29udGludWUgfCBPdXQtTnVsbCB9IGNhdGNoIHt9DQog
ICAgICAgIHJldHVybiAkdHJ1ZQ0KICAgIH0gY2F0Y2ggeyBEYmcgInN0b3JhZ2Ugd3JpdGUgcHJvYmU6ICQoR2V0LUh0dHBFcnJvckRldGFpbCAkXykiOyBy
ZXR1cm4gJGZhbHNlIH0NCiAgICBmaW5hbGx5IHsgUmVtb3ZlLUl0ZW0gJHRtcCAtRm9yY2UgLUVycm9yQWN0aW9uIFNpbGVudGx5Q29udGludWUgfQ0KfQ0K
ZnVuY3Rpb24gR2V0LURldGVybWluaXN0aWNBY2NvdW50TmFtZSB7DQogICAgIyBTdG9yYWdlIGFjY291bnQgbmFtZXMgbXVzdCBiZSBnbG9iYWxseSB1bmlx
dWUsIDMtMjQgY2hhcnMsIGxvd2VyY2FzZQ0KICAgICMgYWxwaGFudW1lcmljLiBEZXJpdmUgYSBTVEFCTEUgbmFtZSBmcm9tIHRoZSB0ZW5hbnQgaWQgc28g
ZXZlcnkgcnVuIHRhcmdldHMgdGhlDQogICAgIyBTQU1FIGFjY291bnQgKG5vIG1vcmUgb3JwaGFuZWQgYjJjbW9ub2thaTxyYW5kb20+IGFjY291bnRzLCBh
bmQgdGhlIEIyQyBwb2xpY3kNCiAgICAjIExvYWRVcmkgc3RheXMgdmFsaWQgcnVuLXRvLXJ1bikuIEEgU0hBLTI1NiBvZiB0aGUgdGVuYW50IGlkIGdpdmVz
IGEgY29sbGlzaW9uLQ0KICAgICMgcmVzaXN0YW50LCBkZXRlcm1pbmlzdGljIHN1ZmZpeC4NCiAgICBwYXJhbShbc3RyaW5nXSRTZWVkKQ0KICAgIGlmICgt
bm90ICRTZWVkKSB7ICRTZWVkID0gJ2RlZmF1bHQnIH0NCiAgICAkc2hhID0gW1N5c3RlbS5TZWN1cml0eS5DcnlwdG9ncmFwaHkuU0hBMjU2XTo6Q3JlYXRl
KCkNCiAgICAkYnl0ZXMgPSAkc2hhLkNvbXB1dGVIYXNoKFtTeXN0ZW0uVGV4dC5FbmNvZGluZ106OlVURjguR2V0Qnl0ZXMoJFNlZWQuVG9Mb3dlcigpKSkN
CiAgICAkc2hhLkRpc3Bvc2UoKQ0KICAgICRoZXggPSAtam9pbiAoJGJ5dGVzIHwgRm9yRWFjaC1PYmplY3QgeyAkXy5Ub1N0cmluZygneDInKSB9KQ0KICAg
IHJldHVybiAoJ2IyY21vbm9rYWknICsgJGhleC5TdWJzdHJpbmcoMCwxNCkpICAgIyAxMCArIDE0ID0gMjQgY2hhcnMNCn0NCmZ1bmN0aW9uIFB1Ymxpc2gt
QXNzZXRzIHsNCiAgICBwYXJhbShbaGFzaHRhYmxlXSRBc3NldHMsW3N0cmluZ10kUmcsW3N0cmluZ10kTG9jLFtzdHJpbmddJEFjY291bnROYW1lLFtzdHJp
bmddJFRlbmFudFNlZWQpDQogICAgV3JpdGUtU2VjdGlvbiAnSG9zdCBhc3NldHMgKEF6dXJlIFN0b3JhZ2UpJw0KDQogICAgaWYgKC1ub3QgKEdldC1BelJl
c291cmNlR3JvdXAgLU5hbWUgJFJnIC1FcnJvckFjdGlvbiBTaWxlbnRseUNvbnRpbnVlKSkgew0KICAgICAgICBXcml0ZS1JbmZvICJDcmVhdGluZyByZXNv
dXJjZSBncm91cCAkUmcgKCRMb2MpLi4uIg0KICAgICAgICBOZXctQXpSZXNvdXJjZUdyb3VwIC1OYW1lICRSZyAtTG9jYXRpb24gJExvYyB8IE91dC1OdWxs
DQogICAgfSBlbHNlIHsgV3JpdGUtSW5mbyAiUmVzb3VyY2UgZ3JvdXAgJFJnIGV4aXN0czsgcmV1c2luZy4iIH0NCg0KICAgIGlmICgtbm90ICRBY2NvdW50
TmFtZSkgew0KICAgICAgICAjIERldGVybWluaXN0aWMgcGVyLXRlbmFudCBuYW1lIHNvIHJlLXJ1bnMgcmV1c2UgdGhlIFNBTUUgYWNjb3VudCBpbnN0ZWFk
IG9mDQogICAgICAgICMgbGl0dGVyaW5nIHRoZSByZXNvdXJjZSBncm91cCB3aXRoIGIyY21vbm9rYWk8cmFuZG9tPiBhY2NvdW50cyAod2hpY2ggbGVmdA0K
ICAgICAgICAjIHRoZSBCMkMgcG9saWN5IHBvaW50aW5nIGF0IG9uZSBVUkwgd2hpbGUgZWRpdHMgd2VudCB0byBhbm90aGVyKS4NCiAgICAgICAgJEFjY291
bnROYW1lID0gR2V0LURldGVybWluaXN0aWNBY2NvdW50TmFtZSAtU2VlZCAkVGVuYW50U2VlZA0KICAgIH0NCiAgICAkQWNjb3VudE5hbWUgPSAoJEFjY291
bnROYW1lIC1yZXBsYWNlICdbXmEtejAtOV0nLCcnKS5Ub0xvd2VyKCkNCiAgICBpZiAoJEFjY291bnROYW1lLkxlbmd0aCAtZ3QgMjQpIHsgJEFjY291bnRO
YW1lID0gJEFjY291bnROYW1lLlN1YnN0cmluZygwLDI0KSB9DQoNCiAgICAkZXhpc3RpbmcgPSBHZXQtQXpTdG9yYWdlQWNjb3VudCAtUmVzb3VyY2VHcm91
cE5hbWUgJFJnIC1OYW1lICRBY2NvdW50TmFtZSAtRXJyb3JBY3Rpb24gU2lsZW50bHlDb250aW51ZQ0KICAgIGlmICgtbm90ICRleGlzdGluZykgew0KICAg
ICAgICAjIE9ubHkgZmFsbCBiYWNrIHRvIGEgcmFuZG9tIHN1ZmZpeCBpZiB0aGUgZGV0ZXJtaW5pc3RpYyBuYW1lIGlzIHRha2VuIGJ5DQogICAgICAgICMg
U09NRU9ORSBFTFNFIChnbG9iYWwgbmFtZXNwYWNlKSAtIG5ldmVyIGp1c3QgdG8gbWFrZSBhIHNlY29uZCBjb3B5Lg0KICAgICAgICB0cnkgew0KICAgICAg
ICAgICAgJGF2YWlsID0gR2V0LUF6U3RvcmFnZUFjY291bnROYW1lQXZhaWxhYmlsaXR5IC1OYW1lICRBY2NvdW50TmFtZQ0KICAgICAgICAgICAgaWYgKC1u
b3QgJGF2YWlsLk5hbWVBdmFpbGFibGUpIHsNCiAgICAgICAgICAgICAgICBXcml0ZS1XYXJuMiAiUHJlZmVycmVkIG5hbWUgJEFjY291bnROYW1lIGlzIHVu
YXZhaWxhYmxlIGdsb2JhbGx5OyB1c2luZyBhIHJhbmRvbSBzdWZmaXggdGhpcyBydW4uIg0KICAgICAgICAgICAgICAgICRyYW5kID0gLWpvaW4gKCg0OC4u
NTcpICsgKDk3Li4xMjIpIHwgR2V0LVJhbmRvbSAtQ291bnQgNiB8IEZvckVhY2gtT2JqZWN0IHsgW2NoYXJdJF8gfSkNCiAgICAgICAgICAgICAgICAkQWNj
b3VudE5hbWUgPSAiYjJjbW9ub2thaSRyYW5kIg0KICAgICAgICAgICAgfQ0KICAgICAgICB9IGNhdGNoIHsgRGJnICJuYW1lIGF2YWlsYWJpbGl0eSBjaGVj
azogJCgkXy5FeGNlcHRpb24uTWVzc2FnZSkiIH0NCiAgICAgICAgV3JpdGUtSW5mbyAiQ3JlYXRpbmcgc3RvcmFnZSBhY2NvdW50ICRBY2NvdW50TmFtZS4u
LiINCiAgICAgICAgIyBQcmVmZXIgcHVibGljIGFjY2VzcyAoaXQgZW5hYmxlcyB0aGUgQ09SUy1jYXBhYmxlIGJsb2IgZW5kcG9pbnQpLCBidXQgbWFueQ0K
ICAgICAgICAjIHNlY3VyZSB0ZW5hbnRzIGRlbnkgaXQgdmlhIEF6dXJlIFBvbGljeSAtIGZhbGwgYmFjayB0byBhIGxvY2tlZC1kb3duIGFjY291bnQNCiAg
ICAgICAgIyBhbmQgaG9zdCBvbiB0aGUgc3RhdGljLXdlYnNpdGUgZW5kcG9pbnQgaW5zdGVhZC4NCiAgICAgICAgdHJ5IHsNCiAgICAgICAgICAgICRleGlz
dGluZyA9IE5ldy1BelN0b3JhZ2VBY2NvdW50IC1SZXNvdXJjZUdyb3VwTmFtZSAkUmcgLU5hbWUgJEFjY291bnROYW1lIC1Mb2NhdGlvbiAkTG9jIC1Ta3VO
YW1lIFN0YW5kYXJkX0xSUyAtS2luZCBTdG9yYWdlVjIgLUFsbG93QmxvYlB1YmxpY0FjY2VzcyAkdHJ1ZSAtTWluaW11bVRsc1ZlcnNpb24gVExTMV8yIC1F
cnJvckFjdGlvbiBTdG9wDQogICAgICAgIH0gY2F0Y2ggew0KICAgICAgICAgICAgRGJnICJjcmVhdGUgd2l0aCBwdWJsaWMgYWNjZXNzIGRlbmllZDogJCgk
Xy5FeGNlcHRpb24uTWVzc2FnZSk7IHJldHJ5aW5nIHdpdGhvdXQgaXQiDQogICAgICAgICAgICAkZXhpc3RpbmcgPSBOZXctQXpTdG9yYWdlQWNjb3VudCAt
UmVzb3VyY2VHcm91cE5hbWUgJFJnIC1OYW1lICRBY2NvdW50TmFtZSAtTG9jYXRpb24gJExvYyAtU2t1TmFtZSBTdGFuZGFyZF9MUlMgLUtpbmQgU3RvcmFn
ZVYyIC1NaW5pbXVtVGxzVmVyc2lvbiBUTFMxXzIgLUVycm9yQWN0aW9uIFN0b3ANCiAgICAgICAgfQ0KICAgIH0gZWxzZSB7IFdyaXRlLUluZm8gIlN0b3Jh
Z2UgYWNjb3VudCAkQWNjb3VudE5hbWUgZXhpc3RzOyByZXVzaW5nLiIgfQ0KDQogICAgIyBTZWN1cmUgc3Vic2NyaXB0aW9ucyAoZS5nLiBNQ0FQIC8gZW50
ZXJwcmlzZSBzZWN1cml0eSBiYXNlbGluZXMpIG9mdGVuIHNoaXAgYQ0KICAgICMgcG9saWN5IHRoYXQgc2V0cyBQdWJsaWNOZXR3b3JrQWNjZXNzPURpc2Fi
bGVkIG9uIG5ldyBzdG9yYWdlIGFjY291bnRzLiBUaGF0IGJsb2Nrcw0KICAgICMgQUxMIHB1YmxpYyB0cmFmZmljIC0gb3VyIHVwbG9hZHMgNDAzIHdpdGgg
IkF1dGhvcml6YXRpb25GYWlsdXJlIiAoYSBORVRXT1JLIGRlbmlhbCwNCiAgICAjIGJlZm9yZSBSQkFDIGlzIGV2ZW4gZXZhbHVhdGVkKSBBTkQgQjJDIGl0
c2VsZiBjYW4ndCBmZXRjaCB0aGUgaG9zdGVkIHBhZ2VzLiBUaGUNCiAgICAjIGFjY291bnQgT3duZXIgY2FuIGZsaXAgaXQgYmFjayB0byBFbmFibGVkICh0
aGlzIGlzIHR5cGljYWxseSBOT1QgaGFyZC1lbmZvcmNlZCwgc28NCiAgICAjIGl0IHN0aWNrcykuIERvIGl0IGJlZm9yZSBhbnkgZGF0YS1wbGFuZSBjYWxs
LiBBbGxvd0Jsb2JQdWJsaWNBY2Nlc3MgY2FuIHN0YXkgb2ZmIC0NCiAgICAjIHRoZSBzdGF0aWMtd2Vic2l0ZSAoJHdlYikgZW5kcG9pbnQgc2VydmVzIGFu
b255bW91c2x5IHJlZ2FyZGxlc3MuDQogICAgdHJ5IHsNCiAgICAgICAgJHBuYSA9ICRleGlzdGluZy5QdWJsaWNOZXR3b3JrQWNjZXNzDQogICAgICAgIGlm
ICgkcG5hIC1hbmQgIiRwbmEiIC1uZSAnRW5hYmxlZCcpIHsNCiAgICAgICAgICAgIFdyaXRlLUluZm8gJ1N0b3JhZ2UgcHVibGljIG5ldHdvcmsgYWNjZXNz
IGlzIGRpc2FibGVkOyBlbmFibGluZyBpdCBmb3IgaG9zdGluZy4uLicNCiAgICAgICAgICAgIFNldC1BelN0b3JhZ2VBY2NvdW50IC1SZXNvdXJjZUdyb3Vw
TmFtZSAkUmcgLU5hbWUgJEFjY291bnROYW1lIC1QdWJsaWNOZXR3b3JrQWNjZXNzIEVuYWJsZWQgLUVycm9yQWN0aW9uIFN0b3AgfCBPdXQtTnVsbA0KICAg
ICAgICAgICAgUHVtcC1TbGVlcCAxMA0KICAgICAgICAgICAgJGV4aXN0aW5nID0gR2V0LUF6U3RvcmFnZUFjY291bnQgLVJlc291cmNlR3JvdXBOYW1lICRS
ZyAtTmFtZSAkQWNjb3VudE5hbWUgLUVycm9yQWN0aW9uIFNpbGVudGx5Q29udGludWUNCiAgICAgICAgICAgIGlmICgiJCgkZXhpc3RpbmcuUHVibGljTmV0
d29ya0FjY2VzcykiIC1lcSAnRW5hYmxlZCcpIHsgV3JpdGUtSW5mbyAnUHVibGljIG5ldHdvcmsgYWNjZXNzIGVuYWJsZWQuJyB9DQogICAgICAgICAgICBl
bHNlIHsgV3JpdGUtV2FybjIgJ1B1YmxpYyBuZXR3b3JrIGFjY2VzcyBpcyBzdGlsbCByZXN0cmljdGVkIChsaWtlbHkgZW5mb3JjZWQgYnkgQXp1cmUgUG9s
aWN5KTsgdXBsb2FkcyBtYXkgZmFpbC4nIH0NCiAgICAgICAgfQ0KICAgIH0gY2F0Y2ggeyBEYmcgImVuc3VyZSBQdWJsaWNOZXR3b3JrQWNjZXNzOiAkKEdl
dC1IdHRwRXJyb3JEZXRhaWwgJF8pIjsgV3JpdGUtV2FybjIgJ0NvdWxkIG5vdCBlbmFibGUgcHVibGljIG5ldHdvcmsgYWNjZXNzIG9uIHRoZSBzdG9yYWdl
IGFjY291bnQ7IHVwbG9hZHMgbWF5IGZhaWwgaWYgaXQgaXMgbmV0d29yay1yZXN0cmljdGVkLicgfQ0KDQogICAgIyBCdWlsZCBhIERBVEEtUExBTkUgY29u
dGV4dCB0aGF0IGNhbiBhY3R1YWxseSB3cml0ZSBibG9icy4NCiAgICAjICAgKiBPd25lci9Db250cmlidXRvciBoYXMgTk8gZGF0YS1wbGFuZSBhY2Nlc3Ms
IHNvIHRoZSBhY2NvdW50J3MgZGVmYXVsdA0KICAgICMgICAgIGNvbnRleHQgNDAzcyB3aXRoIEF1dGhvcml6YXRpb25QZXJtaXNzaW9uTWlzbWF0Y2guDQog
ICAgIyAgICogVGhlIGFjY291bnQga2V5IHdvcmtzIC0gVU5MRVNTIHNoYXJlZC1rZXkgYXV0aCBpcyBkaXNhYmxlZCBieSBwb2xpY3ksIGluDQogICAgIyAg
ICAgd2hpY2ggY2FzZSBHZXQtQXpTdG9yYWdlQWNjb3VudEtleSBzdGlsbCByZXR1cm5zIGEga2V5IGJ1dCBldmVyeSBjYWxsIDQwM3MNCiAgICAjICAgICB3
aXRoIEtleUJhc2VkQXV0aGVudGljYXRpb25Ob3RQZXJtaXR0ZWQuDQogICAgIyBTbzogdXNlIHRoZSBrZXkgb25seSB3aGVuIHNoYXJlZC1rZXkgYWNjZXNz
IGlzIGFsbG93ZWQgQU5EIGEgdGVzdCBjYWxsDQogICAgIyBzdWNjZWVkczsgb3RoZXJ3aXNlIHVzZSBBenVyZSBBRCAoLVVzZUNvbm5lY3RlZEFjY291bnQp
IGFmdGVyIGdyYW50aW5nDQogICAgIyBvdXJzZWx2ZXMgIlN0b3JhZ2UgQmxvYiBEYXRhIENvbnRyaWJ1dG9yIi4gRWFjaCBwYXRoIGlzIHZlcmlmaWVkIGJl
Zm9yZSB1c2UuDQogICAgJGN0eCA9ICRudWxsDQogICAgJHNoYXJlZEtleUFsbG93ZWQgPSAoJGV4aXN0aW5nLkFsbG93U2hhcmVkS2V5QWNjZXNzIC1uZSAk
ZmFsc2UpDQogICAgaWYgKCRzaGFyZWRLZXlBbGxvd2VkKSB7DQogICAgICAgIHRyeSB7DQogICAgICAgICAgICAka2V5ID0gKEdldC1BelN0b3JhZ2VBY2Nv
dW50S2V5IC1SZXNvdXJjZUdyb3VwTmFtZSAkUmcgLU5hbWUgJEFjY291bnROYW1lIC1FcnJvckFjdGlvbiBTdG9wIHwgU2VsZWN0LU9iamVjdCAtRmlyc3Qg
MSkuVmFsdWUNCiAgICAgICAgICAgIGlmICgka2V5KSB7DQogICAgICAgICAgICAgICAgJHRyeUN0eCA9IE5ldy1BelN0b3JhZ2VDb250ZXh0IC1TdG9yYWdl
QWNjb3VudE5hbWUgJEFjY291bnROYW1lIC1TdG9yYWdlQWNjb3VudEtleSAka2V5DQogICAgICAgICAgICAgICAgaWYgKFRlc3QtU3RvcmFnZUNvbnRleHQg
JHRyeUN0eCkgeyAkY3R4ID0gJHRyeUN0eDsgV3JpdGUtSW5mbyAnVXNpbmcgYWNjb3VudC1rZXkgc3RvcmFnZSBjb250ZXh0LicgfQ0KICAgICAgICAgICAg
ICAgIGVsc2UgeyBEYmcgJ2FjY291bnQta2V5IGNvbnRleHQgZmFpbGVkIHZlcmlmaWNhdGlvbiAoc2hhcmVkIGtleSBsaWtlbHkgZGlzYWJsZWQpJyB9DQog
ICAgICAgICAgICB9DQogICAgICAgIH0gY2F0Y2ggeyBEYmcgImFjY291bnQga2V5IHBhdGg6ICQoR2V0LUh0dHBFcnJvckRldGFpbCAkXykiIH0NCiAgICB9
IGVsc2UgeyBEYmcgJ0FsbG93U2hhcmVkS2V5QWNjZXNzIGlzIGRpc2FibGVkOyBnb2luZyBzdHJhaWdodCB0byBBenVyZSBBRCcgfQ0KDQogICAgaWYgKC1u
b3QgJGN0eCkgew0KICAgICAgICBXcml0ZS1JbmZvICdVc2luZyBBenVyZSBBRCBmb3Igc3RvcmFnZSAoZW5zdXJpbmcgdGhlIFN0b3JhZ2UgQmxvYiBEYXRh
IENvbnRyaWJ1dG9yIHJvbGUpLi4uJw0KICAgICAgICAkc2NvcGUgPSAkZXhpc3RpbmcuSWQNCiAgICAgICAgJG1lID0gKEdldC1BekNvbnRleHQpLkFjY291
bnQuSWQNCiAgICAgICAgdHJ5IHsNCiAgICAgICAgICAgICRoYXZlID0gR2V0LUF6Um9sZUFzc2lnbm1lbnQgLVNpZ25Jbk5hbWUgJG1lIC1Sb2xlRGVmaW5p
dGlvbk5hbWUgJ1N0b3JhZ2UgQmxvYiBEYXRhIENvbnRyaWJ1dG9yJyAtU2NvcGUgJHNjb3BlIC1FcnJvckFjdGlvbiBTaWxlbnRseUNvbnRpbnVlDQogICAg
ICAgICAgICBpZiAoLW5vdCAkaGF2ZSkgew0KICAgICAgICAgICAgICAgIE5ldy1BelJvbGVBc3NpZ25tZW50IC1TaWduSW5OYW1lICRtZSAtUm9sZURlZmlu
aXRpb25OYW1lICdTdG9yYWdlIEJsb2IgRGF0YSBDb250cmlidXRvcicgLVNjb3BlICRzY29wZSAtRXJyb3JBY3Rpb24gU3RvcCB8IE91dC1OdWxsDQogICAg
ICAgICAgICAgICAgV3JpdGUtSW5mbyAnUm9sZSBhc3NpZ25lZDsgd2FpdGluZyBmb3IgaXQgdG8gcHJvcGFnYXRlLi4uJw0KICAgICAgICAgICAgfQ0KICAg
ICAgICB9IGNhdGNoIHsgRGJnICJyb2xlIGFzc2lnbm1lbnQ6ICQoR2V0LUh0dHBFcnJvckRldGFpbCAkXykiOyBXcml0ZS1XYXJuMiAnQ291bGQgbm90IHNl
bGYtYXNzaWduIFN0b3JhZ2UgQmxvYiBEYXRhIENvbnRyaWJ1dG9yIChuZWVkIE93bmVyL1VzZXIgQWNjZXNzIEFkbWluaXN0cmF0b3IpLiBXaWxsIHN0aWxs
IHRyeSBBenVyZSBBRC4nIH0NCiAgICAgICAgdHJ5IHsNCiAgICAgICAgICAgICRhYWRDdHggPSBOZXctQXpTdG9yYWdlQ29udGV4dCAtU3RvcmFnZUFjY291
bnROYW1lICRBY2NvdW50TmFtZSAtVXNlQ29ubmVjdGVkQWNjb3VudCAtRXJyb3JBY3Rpb24gU3RvcA0KICAgICAgICAgICAgZm9yICgkaz0xOyAkayAtbGUg
MTI7ICRrKyspIHsNCiAgICAgICAgICAgICAgICBpZiAoVGVzdC1TdG9yYWdlQ29udGV4dCAkYWFkQ3R4KSB7ICRjdHggPSAkYWFkQ3R4OyBicmVhayB9DQog
ICAgICAgICAgICAgICAgV3JpdGUtSW5mbyAiV2FpdGluZyBmb3Igc3RvcmFnZSBkYXRhLXBsYW5lIGFjY2VzcyB0byBhY3RpdmF0ZSAoJGsvMTIpLi4uIjsg
UHVtcC1TbGVlcCAxNQ0KICAgICAgICAgICAgfQ0KICAgICAgICB9IGNhdGNoIHsgRGJnICJhenVyZSBhZCBzdG9yYWdlIGNvbnRleHQ6ICQoR2V0LUh0dHBF
cnJvckRldGFpbCAkXykiIH0NCiAgICAgICAgaWYgKCRjdHgpIHsgV3JpdGUtSW5mbyAnVXNpbmcgQXp1cmUgQUQgc3RvcmFnZSBjb250ZXh0ICh3cml0ZSB2
ZXJpZmllZCkuJyB9DQogICAgfQ0KDQogICAgaWYgKC1ub3QgJGN0eCkgew0KICAgICAgICBXcml0ZS1FcnIyICdDb3VsZCBub3Qgb2J0YWluIGEgd29ya2lu
ZyBzdG9yYWdlIGRhdGEtcGxhbmUgY29udGV4dCAobm8gdXNhYmxlIGtleSBhbmQgQXp1cmUgQUQgYWNjZXNzIGRpZCBub3QgYWN0aXZhdGUpLicNCiAgICAg
ICAgaWYgKCRVc2VDdXJyZW50Q29udGV4dCkgew0KICAgICAgICAgICAgV3JpdGUtV2FybjIgJ1RoaXMgdXN1YWxseSBtZWFucyBhIHN0b3JhZ2Ugc2lnbi1p
biAoTUZBIC8gQ29uZGl0aW9uYWwgQWNjZXNzKSBpcyBuZWVkZWQuIFJlLXJ1biB0aGUgdGhlbWUgZnJvbSB0aGUgYXBwOyBpdCBwcmUtYXV0aG9yaXplcyBz
dG9yYWdlIHdpdGggYSBvbmUtdGltZSBkZXZpY2UgY29kZSBpbiB0aGUgY29uc29sZSBiZWZvcmUgdGhlbWluZy4nDQogICAgICAgIH0NCiAgICAgICAgV3Jp
dGUtSW5mbyAiQnJhbmRpbmcgKyB1c2VyIGZsb3dzIHN0aWxsIGFwcGx5LiBGb3IgY3VzdG9tIHBvbGljaWVzLCBob3N0IHRoZSBmaWxlcyBpbiAkKCRBc3Nl
dHMuRGlyKSBvbiBhbnkgQ09SUy1lbmFibGVkIEhUVFBTIGVuZHBvaW50IGFuZCBwYXNzIC1Bc3NldEJhc2VVcmwuIg0KICAgICAgICByZXR1cm4gJG51bGwN
CiAgICB9DQogICAgJGN0TWFwID0gQHsgJy5jc3MnPSd0ZXh0L2NzczsgY2hhcnNldD11dGYtOCc7ICcuaHRtbCc9J3RleHQvaHRtbDsgY2hhcnNldD11dGYt
OCc7ICcucG5nJz0naW1hZ2UvcG5nJzsgJy5qcGcnPSdpbWFnZS9qcGVnJzsgJy5qcGVnJz0naW1hZ2UvanBlZyc7ICcubWQnPSd0ZXh0L21hcmtkb3duJyB9
DQoNCiAgICAjIFN0YXRpYyB3ZWJzaXRlIGlzIHNlcnZlZCBhbm9ueW1vdXNseSByZWdhcmRsZXNzIG9mIHRoZSBhY2NvdW50J3MgcHVibGljLWFjY2Vzcw0K
ICAgICMgc2V0dGluZywgc28gaXQgd29ya3MgZXZlbiB3aGVuIGFub255bW91cyBibG9iIGNvbnRhaW5lcnMgYXJlIGZvcmJpZGRlbi4gSXQgaXMNCiAgICAj
IG91ciBiYXNlbGluZSBob3N0IChhbmQgYSBicm93c2FibGUgbGFuZGluZyBwYWdlKS4NCiAgICBXcml0ZS1JbmZvICdFbmFibGluZyBzdGF0aWMgd2Vic2l0
ZS4uLicNCiAgICAkd2ViT2sgPSAkZmFsc2UNCiAgICB0cnkgeyBFbmFibGUtQXpTdG9yYWdlU3RhdGljV2Vic2l0ZSAtQ29udGV4dCAkY3R4IC1JbmRleERv
Y3VtZW50ICdpbmRleC5odG1sJyAtRXJyb3JEb2N1bWVudDQwNFBhdGggJ2luZGV4Lmh0bWwnIC1FcnJvckFjdGlvbiBTdG9wIHwgT3V0LU51bGw7ICR3ZWJP
ayA9ICR0cnVlIH0NCiAgICBjYXRjaCB7IERiZyAic3RhdGljIHdlYnNpdGU6ICQoJF8uRXhjZXB0aW9uLk1lc3NhZ2UpIjsgV3JpdGUtV2FybjIgIkNvdWxk
IG5vdCBlbmFibGUgc3RhdGljIHdlYnNpdGU6ICQoR2V0LUh0dHBFcnJvckRldGFpbCAkXykiIH0NCg0KICAgICMgQmVzdC1lZmZvcnQ6IGEgcHVibGljIGJs
b2IgY29udGFpbmVyIGlzIHRoZSBkb2N1bWVudGVkLCBDT1JTLWNhcGFibGUgQjJDIGhvc3QuDQogICAgIyBJZiBvcmcgcG9saWN5IGJsb2NrcyBhbm9ueW1v
dXMgYWNjZXNzIHdlIHNraXAgaXQgYW5kIHVzZSB0aGUgc3RhdGljLXdlYnNpdGUNCiAgICAjIGVuZHBvaW50IC0gZXZlcnkgc3RlcCBoZXJlIGlzIG5vbi1m
YXRhbC4NCiAgICAkY29udGFpbmVyID0gJ21vbm9rYWknDQogICAgJGJsb2JQdWJsaWMgPSAkZmFsc2UNCiAgICB0cnkgew0KICAgICAgICB0cnkgeyBTZXQt
QXpTdG9yYWdlQWNjb3VudCAtUmVzb3VyY2VHcm91cE5hbWUgJFJnIC1OYW1lICRBY2NvdW50TmFtZSAtQWxsb3dCbG9iUHVibGljQWNjZXNzICR0cnVlIC1F
cnJvckFjdGlvbiBTdG9wIHwgT3V0LU51bGwgfSBjYXRjaCB7IERiZyAiZW5hYmxlIEFsbG93QmxvYlB1YmxpY0FjY2VzczogJCgkXy5FeGNlcHRpb24uTWVz
c2FnZSkiIH0NCiAgICAgICAgaWYgKEdldC1BelN0b3JhZ2VDb250YWluZXIgLU5hbWUgJGNvbnRhaW5lciAtQ29udGV4dCAkY3R4IC1FcnJvckFjdGlvbiBT
aWxlbnRseUNvbnRpbnVlKSB7DQogICAgICAgICAgICBTZXQtQXpTdG9yYWdlQ29udGFpbmVyQWNsIC1OYW1lICRjb250YWluZXIgLVBlcm1pc3Npb24gQmxv
YiAtQ29udGV4dCAkY3R4IC1FcnJvckFjdGlvbiBTdG9wIHwgT3V0LU51bGwNCiAgICAgICAgfSBlbHNlIHsNCiAgICAgICAgICAgIE5ldy1BelN0b3JhZ2VD
b250YWluZXIgLU5hbWUgJGNvbnRhaW5lciAtUGVybWlzc2lvbiBCbG9iIC1Db250ZXh0ICRjdHggLUVycm9yQWN0aW9uIFN0b3AgfCBPdXQtTnVsbA0KICAg
ICAgICB9DQogICAgICAgICRibG9iUHVibGljID0gJHRydWUNCiAgICAgICAgV3JpdGUtSW5mbyAnUHVibGljIGJsb2IgY29udGFpbmVyIHJlYWR5IChDT1JT
LWNhcGFibGUgZW5kcG9pbnQpLicNCiAgICB9IGNhdGNoIHsNCiAgICAgICAgV3JpdGUtSW5mbyAnQW5vbnltb3VzIHB1YmxpYyBibG9iIGFjY2VzcyBpcyBk
aXNhYmxlZCBvbiB0aGlzIGFjY291bnQgKG9yZyBwb2xpY3kpOyB1c2luZyB0aGUgc3RhdGljLXdlYnNpdGUgZW5kcG9pbnQuJw0KICAgICAgICBEYmcgInB1
YmxpYyBibG9iIGNvbnRhaW5lciB1bmF2YWlsYWJsZTogJChHZXQtSHR0cEVycm9yRGV0YWlsICRfKSINCiAgICB9DQoNCiAgICAjIENPUlMgb24gdGhlIGJs
b2Igc2VydmljZSAoYXBwbGllcyB0byB0aGUgYmxvYiBlbmRwb2ludDsgaGFybWxlc3Mgb3RoZXJ3aXNlKS4NCiAgICB0cnkgew0KICAgICAgICAkY29ycyA9
IEAoQHsgQWxsb3dlZE9yaWdpbnM9QCgnKicpOyBBbGxvd2VkTWV0aG9kcz1AKCdHRVQnLCdIRUFEJywnT1BUSU9OUycpOyBBbGxvd2VkSGVhZGVycz1AKCcq
Jyk7IEV4cG9zZWRIZWFkZXJzPUAoJyonKTsgTWF4QWdlSW5TZWNvbmRzPTM2MDAgfSkNCiAgICAgICAgU2V0LUF6U3RvcmFnZUNPUlNSdWxlIC1TZXJ2aWNl
VHlwZSBCbG9iIC1Db3JzUnVsZXMgJGNvcnMgLUNvbnRleHQgJGN0eCAtRXJyb3JBY3Rpb24gU3RvcA0KICAgIH0gY2F0Y2ggeyBEYmcgInNldCBDT1JTIHJ1
bGU6ICQoJF8uRXhjZXB0aW9uLk1lc3NhZ2UpIiB9DQoNCiAgICAjIFJlc29sdmUgdGhlIGVuZHBvaW50cyBub3cgKGJlZm9yZSB1cGxvYWQpIHNvIHdlIGNh
biBiYWtlIEFCU09MVVRFIGFzc2V0IFVSTHMNCiAgICAjIGludG8gdGhlIEhUTUwuIFRoZSBjYW5kaWRhdGUgaXMgd2hhdCBCMkMgd2lsbCBsb2FkIGN1c3Rv
bSBwYWdlcyBmcm9tLg0KICAgICRhY2N0ID0gR2V0LUF6U3RvcmFnZUFjY291bnQgLVJlc291cmNlR3JvdXBOYW1lICRSZyAtTmFtZSAkQWNjb3VudE5hbWUN
CiAgICAkd2ViQmFzZSAgPSAoW3N0cmluZ10kYWNjdC5QcmltYXJ5RW5kcG9pbnRzLldlYikuVHJpbUVuZCgnLycpDQogICAgJGJsb2JCYXNlID0gKFtzdHJp
bmddJGFjY3QuUHJpbWFyeUVuZHBvaW50cy5CbG9iKS5UcmltRW5kKCcvJykgKyAiLyRjb250YWluZXIiDQogICAgJGNhbmRpZGF0ZSA9IGlmICgkYmxvYlB1
YmxpYykgeyAkYmxvYkJhc2UgfSBlbHNlaWYgKCR3ZWJPaykgeyAkd2ViQmFzZSB9IGVsc2UgeyAkbnVsbCB9DQogICAgaWYgKC1ub3QgJGNhbmRpZGF0ZSkg
eyBXcml0ZS1XYXJuMiAnTm8gdXNhYmxlIGFzc2V0IGVuZHBvaW50IGNvdWxkIGJlIHByb3Zpc2lvbmVkLic7IHJldHVybiAkbnVsbCB9DQoNCiAgICAjIFJl
cGxhY2UgdGhlIHt7QVNTRVRfQkFTRX19IHBsYWNlaG9sZGVyIGluIGV2ZXJ5IEhUTUwgZmlsZSB3aXRoIHRoZSBhYnNvbHV0ZQ0KICAgICMgaG9zdGluZyBV
UkwuIFdpdGhvdXQgdGhpcyB0aGUgQ1NTL2Zhdmljb24gbGlua3MgYXJlIHJlbGF0aXZlIGFuZCBCMkMgKHdoaWNoDQogICAgIyBzZXJ2ZXMgdGhlIG1lcmdl
ZCBwYWdlIGZyb20gaXRzIG93biBkb21haW4pIDQwNHMgdGhlbSAtIHRoZSBwYWdlIHJlbmRlcnMNCiAgICAjIHVuc3R5bGVkLiBEb25lIGluIHRoZSBsb2Nh
bCB3b3JraW5nIGNvcHkgcmlnaHQgYmVmb3JlIHVwbG9hZC4NCiAgICBTZXQtQXNzZXRCYXNlSW5IdG1sIC1EaXIgJEFzc2V0cy5EaXIgLUZpbGVzICRBc3Nl
dHMuRmlsZXMgLUJhc2UgJGNhbmRpZGF0ZQ0KDQogICAgV3JpdGUtSW5mbyAnVXBsb2FkaW5nIGFzc2V0cy4uLicNCiAgICAjIFVwbG9hZCBvbmUgYmxvYiB3
aXRoIHJldHJ5LiBFdmVuIGFmdGVyIHRoZSB3cml0ZS1wcm9iZSBwYXNzZXMsIFJCQUMgcHJvcGFnYXRpb24NCiAgICAjIGNhbiBiZSBicmllZmx5IGluY29u
c2lzdGVudCBhY3Jvc3MgdGhlIHN0b3JhZ2UgZnJvbnQtZW5kcywgc28gYSB0cmFuc2llbnQgNDAzDQogICAgIyAoQXV0aG9yaXphdGlvblBlcm1pc3Npb25N
aXNtYXRjaCkgb24gdGhlIGZpcnN0IGZpbGUgb3IgdHdvIGlzIHBvc3NpYmxlIC0gcmV0cnkNCiAgICAjIHRob3NlIGluc3RlYWQgb2YgbGVhdmluZyB0aGVt
ZS5jc3MvdW5pZmllZC5odG1sIHVuLXVwbG9hZGVkICh0aGUgZXhhY3QgZmFpbHVyZQ0KICAgICMgdGhhdCBsZWZ0IHRoZSBwYWdlIHVuc3R5bGVkKS4NCiAg
ICBmdW5jdGlvbiBJbnZva2UtVXBsb2FkKCRzcmMsJGNvbnRhaW5lciwkYmxvYiwkY3QsJGN0eCl7DQogICAgICAgIGZvciAoJGE9MTsgJGEgLWxlIDY7ICRh
KyspIHsNCiAgICAgICAgICAgIHRyeSB7IFNldC1BelN0b3JhZ2VCbG9iQ29udGVudCAtRmlsZSAkc3JjIC1Db250YWluZXIgJGNvbnRhaW5lciAtQmxvYiAk
YmxvYiAtQ29udGV4dCAkY3R4IC1Qcm9wZXJ0aWVzIEB7IENvbnRlbnRUeXBlPSRjdCB9IC1Gb3JjZSAtRXJyb3JBY3Rpb24gU3RvcCB8IE91dC1OdWxsOyBy
ZXR1cm4gJHRydWUgfQ0KICAgICAgICAgICAgY2F0Y2ggew0KICAgICAgICAgICAgICAgICRkID0gR2V0LUh0dHBFcnJvckRldGFpbCAkXw0KICAgICAgICAg
ICAgICAgIERiZyAidXBsb2FkICRjb250YWluZXIvJGJsb2IgYXR0ZW1wdCAke2F9OiAkZCINCiAgICAgICAgICAgICAgICBpZiAoJGEgLWx0IDYgLWFuZCAo
JGQgLW1hdGNoICdBdXRob3JpemF0aW9uUGVybWlzc2lvbk1pc21hdGNofDQwM3xub3QgYXV0aG9yaXplZCcpKSB7IFB1bXAtU2xlZXAgOCB9DQogICAgICAg
ICAgICAgICAgZWxzZSB7IHJldHVybiAkZmFsc2UgfQ0KICAgICAgICAgICAgfQ0KICAgICAgICB9DQogICAgICAgIHJldHVybiAkZmFsc2UNCiAgICB9DQog
ICAgJHVwbG9hZGVkQ291bnQgPSAwDQogICAgZm9yZWFjaCAoJGYgaW4gJEFzc2V0cy5GaWxlcykgew0KICAgICAgICAkZXh0ID0gW1N5c3RlbS5JTy5QYXRo
XTo6R2V0RXh0ZW5zaW9uKCRmKS5Ub0xvd2VyKCkNCiAgICAgICAgJGN0ICA9IGlmICgkY3RNYXAuQ29udGFpbnNLZXkoJGV4dCkpIHsgJGN0TWFwWyRleHRd
IH0gZWxzZSB7ICdhcHBsaWNhdGlvbi9vY3RldC1zdHJlYW0nIH0NCiAgICAgICAgJHNyYyA9IEpvaW4tUGF0aCAkQXNzZXRzLkRpciAkZg0KICAgICAgICAk
b2tXZWIgPSAkZmFsc2U7ICRva0Jsb2IgPSAkZmFsc2UNCiAgICAgICAgaWYgKCR3ZWJPaykgICAgICB7ICRva1dlYiAgPSBJbnZva2UtVXBsb2FkICRzcmMg
JyR3ZWInICAgICAgJGYgJGN0ICRjdHggfQ0KICAgICAgICBpZiAoJGJsb2JQdWJsaWMpIHsgJG9rQmxvYiA9IEludm9rZS1VcGxvYWQgJHNyYyAkY29udGFp
bmVyICAkZiAkY3QgJGN0eCB9DQogICAgICAgIGlmICgkb2tXZWIgLW9yICRva0Jsb2IpIHsgJHVwbG9hZGVkQ291bnQrKzsgRGJnICJ1cGxvYWRlZCAkZiAo
JGN0KSIgfSBlbHNlIHsgV3JpdGUtV2FybjIgIlVwbG9hZCBmYWlsZWQgZm9yICRmIjsgRGJnICJ1cGxvYWQgRkFJTEVEIGZvciAkZiIgfQ0KICAgIH0NCiAg
ICBpZiAoJHVwbG9hZGVkQ291bnQgLWVxIDApIHsNCiAgICAgICAgV3JpdGUtRXJyMiAnTm8gYXNzZXRzIGNvdWxkIGJlIHVwbG9hZGVkIChjaGVjayB0aGUg
ZGVidWcgbG9nKS4gQ3VzdG9tLXBvbGljeSB0aGVtaW5nIG5lZWRzIHRoZXNlIGZpbGVzIGhvc3RlZC4nDQogICAgICAgIFdyaXRlLUluZm8gJ0JyYW5kaW5n
ICsgdXNlciBmbG93cyBzdGlsbCB3b3JrICh0aGV5IHVwbG9hZCBkaXJlY3RseSB0byBHcmFwaCkuJw0KICAgIH0gZWxzZSB7DQogICAgICAgIFdyaXRlLU9r
ICJVcGxvYWRlZCAkdXBsb2FkZWRDb3VudC8kKCRBc3NldHMuRmlsZXMuQ291bnQpIGFzc2V0KHMpLiINCiAgICB9DQoNCiAgICAjIFZFUklGWSBlYWNoIHBh
Z2UgaXMgYWN0dWFsbHkgcmVhY2hhYmxlIGF0IHRoZSBlbmRwb2ludCBCMkMgd2lsbCBsb2FkIGZyb20sIGFuZA0KICAgICMgcmUtdXBsb2FkIGFueSB0aGF0
IGFyZSBtaXNzaW5nLiBBIHRyYW5zaWVudCA0MDMvdGltZW91dCBvbiBhIHNpbmdsZSBmaWxlIGR1cmluZw0KICAgICMgdGhlIGxvb3AgYWJvdmUgb3RoZXJ3
aXNlIGxlYXZlcyBlLmcuIGlkcFNlbGVjdG9yLmh0bWwgcmV0dXJuaW5nIDQwNCAtIHdoaWNoIEIyQw0KICAgICMgc3VyZmFjZXMgYXMgIkFBREIyQzkwMDAy
OiBUaGUgQ09SUyByZXNvdXJjZSAnLi4uL2lkcFNlbGVjdG9yLmh0bWwnIHJldHVybmVkIDQwNCIuDQogICAgIyBUaGUgY29udGFpbmVyIHRoZSBwYWdlIG11
c3QgbGl2ZSBpbiBkZXBlbmRzIG9uIHdoaWNoIGVuZHBvaW50IGlzIHRoZSBjYW5kaWRhdGUuDQogICAgJGNhbmRDb250YWluZXIgPSBpZiAoJGNhbmRpZGF0
ZSAtZXEgJGJsb2JCYXNlKSB7ICRjb250YWluZXIgfSBlbHNlIHsgJyR3ZWInIH0NCiAgICAkcGFnZXMgPSBAKCRBc3NldHMuRmlsZXMgfCBXaGVyZS1PYmpl
Y3QgeyAkXyAtbWF0Y2ggJ1wuaHRtbCQnIH0pDQogICAgJG1pc3NpbmcgPSBAKCkNCiAgICBmb3JlYWNoICgkcGcgaW4gJHBhZ2VzKSB7DQogICAgICAgICR1
cmwgPSAiJGNhbmRpZGF0ZS8kcGciDQogICAgICAgICRyZWFjaGFibGUgPSAkZmFsc2UNCiAgICAgICAgZm9yICgkdj0xOyAkdiAtbGUgOCAtYW5kIC1ub3Qg
JHJlYWNoYWJsZTsgJHYrKykgew0KICAgICAgICAgICAgdHJ5IHsNCiAgICAgICAgICAgICAgICAkcmVzcCA9IEludm9rZS1XZWJSZXF1ZXN0IC1VcmkgJHVy
bCAtTWV0aG9kIEdFVCAtVXNlQmFzaWNQYXJzaW5nIC1UaW1lb3V0U2VjIDIwIC1FcnJvckFjdGlvbiBTdG9wDQogICAgICAgICAgICAgICAgaWYgKFtpbnRd
JHJlc3AuU3RhdHVzQ29kZSAtZXEgMjAwKSB7ICRyZWFjaGFibGUgPSAkdHJ1ZTsgYnJlYWsgfQ0KICAgICAgICAgICAgfSBjYXRjaCB7DQogICAgICAgICAg
ICAgICAgJHNjID0gJG51bGw7IHRyeSB7ICRzYyA9IFtpbnRdJF8uRXhjZXB0aW9uLlJlc3BvbnNlLlN0YXR1c0NvZGUgfSBjYXRjaCB7fQ0KICAgICAgICAg
ICAgICAgIERiZyAidmVyaWZ5ICRwZyBhdCAkdXJsIGF0dGVtcHQgJHt2fTogSFRUUCAkc2MgJCgkXy5FeGNlcHRpb24uTWVzc2FnZSkiDQogICAgICAgICAg
ICAgICAgIyA0MDQgcmlnaHQgYWZ0ZXIgdXBsb2FkIGlzIHVzdWFsbHkgcHJvcGFnYXRpb247IHJlLXB1c2ggdGhlbiB3YWl0Lg0KICAgICAgICAgICAgICAg
ICRyc3JjID0gSm9pbi1QYXRoICRBc3NldHMuRGlyICRwZw0KICAgICAgICAgICAgICAgICRyZXh0ID0gW1N5c3RlbS5JTy5QYXRoXTo6R2V0RXh0ZW5zaW9u
KCRwZykuVG9Mb3dlcigpDQogICAgICAgICAgICAgICAgJHJjdCAgPSBpZiAoJGN0TWFwLkNvbnRhaW5zS2V5KCRyZXh0KSkgeyAkY3RNYXBbJHJleHRdIH0g
ZWxzZSB7ICd0ZXh0L2h0bWw7IGNoYXJzZXQ9dXRmLTgnIH0NCiAgICAgICAgICAgICAgICBbdm9pZF0oSW52b2tlLVVwbG9hZCAkcnNyYyAkY2FuZENvbnRh
aW5lciAkcGcgJHJjdCAkY3R4KQ0KICAgICAgICAgICAgICAgIFB1bXAtU2xlZXAgNg0KICAgICAgICAgICAgfQ0KICAgICAgICB9DQogICAgICAgIGlmICgk
cmVhY2hhYmxlKSB7IERiZyAidmVyaWZpZWQgcmVhY2hhYmxlOiAkdXJsIiB9IGVsc2UgeyAkbWlzc2luZyArPSAkcGc7IFdyaXRlLVdhcm4yICJQYWdlIHN0
aWxsIG5vdCByZWFjaGFibGUgYWZ0ZXIgcmUtdXBsb2FkOiAkcGciIH0NCiAgICB9DQogICAgaWYgKCRtaXNzaW5nLkNvdW50IC1ndCAwKSB7DQogICAgICAg
IFdyaXRlLVdhcm4yICgiVGhlc2UgcGFnZShzKSA0MDQgYXQgdGhlIGhvc3RpbmcgZW5kcG9pbnQgYW5kIHdpbGwgYnJlYWsgdGhlaXIgY3VzdG9tLXBvbGlj
eSBwYWdlczogezB9IiAtZiAoJG1pc3NpbmcgLWpvaW4gJywgJykpDQogICAgICAgIFdyaXRlLVdhcm4yICJFbmRwb2ludDogJGNhbmRpZGF0ZSAoY29udGFp
bmVyICckY2FuZENvbnRhaW5lcicpLiBSZS1ydW4gdGhlIHRoZW1lIG9uY2UgcHJvcGFnYXRpb24gc2V0dGxlcy4iDQogICAgfSBlbHNlIHsNCiAgICAgICAg
V3JpdGUtT2sgIkFsbCAkKCRwYWdlcy5Db3VudCkgdGhlbWUgcGFnZXMgdmVyaWZpZWQgcmVhY2hhYmxlIGF0ICRjYW5kaWRhdGUuIg0KICAgIH0NCg0KICAg
ICMgVmVyaWZ5IHRoZSBjaG9zZW4gZW5kcG9pbnQgYWN0dWFsbHkgc2VydmVzIENPUlMgZm9yIHRoZSBwYWdlIEIyQyB3aWxsIGZldGNoLg0KICAgICRjb3Jz
T2sgPSBUZXN0LUNvcnNFbmRwb2ludCAiJGNhbmRpZGF0ZS91bmlmaWVkLmh0bWwiDQogICAgaWYgKCRjb3JzT2spIHsNCiAgICAgICAgV3JpdGUtT2sgIkFz
c2V0cyBob3N0ZWQsIENPUlMgdmVyaWZpZWQ6ICRjYW5kaWRhdGUiDQogICAgfSBlbHNlIHsNCiAgICAgICAgV3JpdGUtV2FybjIgIkFzc2V0cyBob3N0ZWQg
YXQgJGNhbmRpZGF0ZSwgYnV0IGl0IGRpZCBub3QgcmV0dXJuIENPUlMgaGVhZGVycy4iDQogICAgICAgIFdyaXRlLVdhcm4yICdCMkMgbG9hZHMgY3VzdG9t
LXBvbGljeSBwYWdlcyBvdmVyIENPUlMsIHNvIHRoZXkgY2Fubm90IGJlIHRoZW1lZCBmcm9tIHRoaXMgZW5kcG9pbnQuJw0KICAgIH0NCiAgICBpZiAoJHdl
Yk9rIC1hbmQgJGNhbmRpZGF0ZSAtbmUgJHdlYkJhc2UpIHsgV3JpdGUtSW5mbyAiQnJvd3NhYmxlIGxhbmRpbmc6ICR3ZWJCYXNlIiB9DQogICAgcmV0dXJu
IEB7IEJhc2U9JGNhbmRpZGF0ZTsgQ29ycz1bYm9vbF0kY29yc09rOyBXZWI9JHdlYkJhc2U7IEJsb2JQdWJsaWM9JGJsb2JQdWJsaWM7IEFjY291bnQ9JEFj
Y291bnROYW1lIH0NCn0NCiNlbmRyZWdpb24NCg0KI3JlZ2lvbiAtLS0tLS0tLS0tIENvbXBhbnkgYnJhbmRpbmcgLS0tLS0tLS0tLQ0KZnVuY3Rpb24gU2V0
LUJyYW5kaW5nIHsNCiAgICBwYXJhbShbc3RyaW5nXSRPcmdJZCxbaGFzaHRhYmxlXSRBc3NldHMsW3N0cmluZ10kQmFzZVVybCxbc3RyaW5nXSRDb21wYW55
KQ0KICAgIFdyaXRlLVNlY3Rpb24gJ0NvbXBhbnkgYnJhbmRpbmcnDQoNCiAgICAkaGRyID0gQHsgJ0FjY2VwdC1MYW5ndWFnZScgPSAnMCcgfSAgICMgJzAn
IGFkZHJlc3NlcyB0aGUgKmRlZmF1bHQqIGJyYW5kaW5nL2xvY2FsaXphdGlvbi4NCiAgICAkcGF0Y2ggPSBAew0KICAgICAgICBiYWNrZ3JvdW5kQ29sb3Ig
ID0gJE1LLkJnDQogICAgICAgIHNpZ25JblBhZ2VUZXh0ICAgPSAiLy8gV2VsY29tZSB0byAkQ29tcGFueSINCiAgICAgICAgdXNlcm5hbWVIaW50VGV4dCA9
ICduYW1lQGV4YW1wbGUuY29tJw0KICAgIH0NCiAgICAkcGF0Y2hlZCA9ICRmYWxzZQ0KICAgIGZvciAoJGE9MTsgJGEgLWxlIDYgLWFuZCAtbm90ICRwYXRj
aGVkOyAkYSsrKSB7DQogICAgICAgIHRyeSB7IEludm9rZS1BcHAgUEFUQ0ggIiRHcmFwaEJhc2UvdjEuMC9vcmdhbml6YXRpb24vJE9yZ0lkL2JyYW5kaW5n
IiAkcGF0Y2ggJ2FwcGxpY2F0aW9uL2pzb24nICRoZHIgfCBPdXQtTnVsbDsgJHBhdGNoZWQ9JHRydWUgfQ0KICAgICAgICBjYXRjaCB7DQogICAgICAgICAg
ICBEYmcgImJyYW5kaW5nIFBBVENIIGF0dGVtcHQgJHthfTogJCgkXy5FeGNlcHRpb24uTWVzc2FnZSkiDQogICAgICAgICAgICBpZiAoJGEgLWVxIDEpIHsN
CiAgICAgICAgICAgICAgICAjIFNvbWUgdGVuYW50cyBuZWVkIHRoZSBkZWZhdWx0IGJyYW5kaW5nIGJvb3RzdHJhcHBlZCB2aWEgUE9TVCBmaXJzdC4NCiAg
ICAgICAgICAgICAgICB0cnkgeyBJbnZva2UtQXBwIFBPU1QgIiRHcmFwaEJhc2UvdjEuMC9vcmdhbml6YXRpb24vJE9yZ0lkL2JyYW5kaW5nL2xvY2FsaXph
dGlvbnMiIEB7IGlkPSdlbi1VUyc7IGJhY2tncm91bmRDb2xvcj0kTUsuQmcgfSAnYXBwbGljYXRpb24vanNvbicgfCBPdXQtTnVsbDsgRGJnICdib290c3Ry
YXBwZWQgZGVmYXVsdCBicmFuZGluZyB2aWEgbG9jYWxpemF0aW9ucyBQT1NUJyB9IGNhdGNoIHsgRGJnICJib290c3RyYXAgUE9TVDogJCgkXy5FeGNlcHRp
b24uTWVzc2FnZSkiIH0NCiAgICAgICAgICAgIH0NCiAgICAgICAgICAgIFB1bXAtU2xlZXAgNA0KICAgICAgICB9DQogICAgfQ0KICAgIGlmICgkcGF0Y2hl
ZCkgeyBXcml0ZS1PayAnQnJhbmRpbmcgdGV4dCArIGNvbG9ycyBzZXQuJyB9IGVsc2UgeyBXcml0ZS1XYXJuMiAnQnJhbmRpbmcgdGV4dC9jb2xvcnMgUEFU
Q0ggZGlkIG5vdCBzdWNjZWVkLicgfQ0KDQogICAgIyBTdHJlYW0gdXBsb2FkcyBnbyB0byB0aGUgZGVmYXVsdCBsb2NhbGl6YXRpb24gKGlkIDApLiBPbmUg
UFVUIHBlciBhc3NldCwgZWFjaA0KICAgICMgd2l0aCBpdHMgb3duIGNvbnRlbnQgdHlwZSAoeW91IGNhbm5vdCBtaXggc3RyZWFtIHR5cGVzIGluIG9uZSBy
ZXF1ZXN0KS4NCiAgICAkc3RyZWFtcyA9IEAoDQogICAgICAgIEB7IHByb3A9J2JhY2tncm91bmRJbWFnZSc7IGZpbGU9J2JhY2tncm91bmQuanBnJzsgY3Q9
J2ltYWdlL2pwZWcnIH0sDQogICAgICAgIEB7IHByb3A9J2Jhbm5lckxvZ28nOyAgICAgIGZpbGU9J2Jhbm5lci5wbmcnOyAgICAgY3Q9J2ltYWdlL3BuZycg
fSwNCiAgICAgICAgQHsgcHJvcD0nc3F1YXJlTG9nbyc7ICAgICAgZmlsZT0nc3F1YXJlLnBuZyc7ICAgICBjdD0naW1hZ2UvcG5nJyB9LA0KICAgICAgICBA
eyBwcm9wPSdzcXVhcmVMb2dvRGFyayc7ICBmaWxlPSdzcXVhcmUtZGFyay5wbmcnO2N0PSdpbWFnZS9wbmcnIH0sDQogICAgICAgIEB7IHByb3A9J2Zhdmlj
b24nOyAgICAgICAgIGZpbGU9J2Zhdmljb24ucG5nJzsgICAgY3Q9J2ltYWdlL3BuZycgfQ0KICAgICkNCiAgICBmb3JlYWNoICgkcyBpbiAkc3RyZWFtcykg
ew0KICAgICAgICAkcCA9IEpvaW4tUGF0aCAkQXNzZXRzLkRpciAkcy5maWxlDQogICAgICAgIGlmICgtbm90IChUZXN0LVBhdGggJHApKSB7IGNvbnRpbnVl
IH0NCiAgICAgICAgJGJ5dGVzID0gW1N5c3RlbS5JTy5GaWxlXTo6UmVhZEFsbEJ5dGVzKCRwKQ0KICAgICAgICAkZG9uZT0kZmFsc2UNCiAgICAgICAgZm9y
ICgkYT0xOyAkYSAtbGUgNSAtYW5kIC1ub3QgJGRvbmU7ICRhKyspIHsNCiAgICAgICAgICAgIHRyeSB7IEludm9rZS1BcHAgUFVUICIkR3JhcGhCYXNlL3Yx
LjAvb3JnYW5pemF0aW9uLyRPcmdJZC9icmFuZGluZy9sb2NhbGl6YXRpb25zLzAvJCgkcy5wcm9wKSIgJGJ5dGVzICRzLmN0ICRudWxsIC1SYXcgfCBPdXQt
TnVsbDsgJGRvbmU9JHRydWU7IFdyaXRlLU9rICJVcGxvYWRlZCAkKCRzLnByb3ApIiB9DQogICAgICAgICAgICBjYXRjaCB7IERiZyAiJCgkcy5wcm9wKSBh
dHRlbXB0ICR7YX06ICQoJF8uRXhjZXB0aW9uLk1lc3NhZ2UpIjsgUHVtcC1TbGVlcCAzIH0NCiAgICAgICAgfQ0KICAgICAgICBpZiAoLW5vdCAkZG9uZSkg
eyBXcml0ZS1XYXJuMiAiQ291bGQgbm90IHVwbG9hZCAkKCRzLnByb3ApLiIgfQ0KICAgIH0NCg0KICAgICMgY3VzdG9tQ1NTIHJlc3R5bGVzIHRoZSBuYXRp
dmUgc2lnbi1pbiBBTkQgdXNlciBmbG93cy4gSXQgbXVzdCB1c2UgT05MWSB0aGUNCiAgICAjIGFsbG93ZWQgRW50cmEgJy5leHQtKicgLyAnYm9keScgLyAn
YScgc2VsZWN0b3JzICh2YWxpZGF0ZWQgc2VydmVyLXNpZGUpLCBzbyB3ZQ0KICAgICMgc2VuZCB0aGUgZGVkaWNhdGVkIGJyYW5kaW5nIHN0eWxlc2hlZXQg
aGVyZSAtIE5PVCB0aGUgRE9NLXRhcmdldGluZyB0ZW1wbGF0ZSBDU1MuDQogICAgIyBXZSBmaXJzdCB0cnkgdGhlIHZhcmlhbnQgV0lUSCB0aGUgYm90dG9t
LXJpZ2h0IG1ha2VyIGNyZWRpdCAoYSBib2R5OjphZnRlcg0KICAgICMgcnVsZSk7IGlmIHRoZSBzZXJ2ZXIgcmVqZWN0cyB0aGF0IHBzZXVkby1lbGVtZW50
IHdlIGZhbGwgYmFjayB0byB0aGUgcGxhaW4NCiAgICAjIHN0eWxlc2hlZXQgc28gdGhlIG5hdGl2ZSB0aGVtaW5nIHN0aWxsIGFwcGxpZXMgZWl0aGVyIHdh
eS4NCiAgICAkdXBsb2FkZWQgPSAkZmFsc2UNCiAgICBmb3JlYWNoICgkdmFyaWFudCBpbiBAKEB7IGNzcz0oTmV3LUJyYW5kaW5nQ3NzIC1XaXRoQ3JlZGl0
KTsgbGFiZWw9J2N1c3RvbUNTUyArIGNyZWRpdCcgfSwgQHsgY3NzPShOZXctQnJhbmRpbmdDc3MpOyBsYWJlbD0nY3VzdG9tQ1NTIChwbGFpbiknIH0pKSB7
DQogICAgICAgIGlmICgkdXBsb2FkZWQpIHsgYnJlYWsgfQ0KICAgICAgICAkY3NzQnl0ZXMgPSBbU3lzdGVtLlRleHQuRW5jb2RpbmddOjpVVEY4LkdldEJ5
dGVzKCR2YXJpYW50LmNzcykNCiAgICAgICAgZm9yICgkYT0xOyAkYSAtbGUgMyAtYW5kIC1ub3QgJHVwbG9hZGVkOyAkYSsrKSB7DQogICAgICAgICAgICB0
cnkgeyBJbnZva2UtQXBwIFBVVCAiJEdyYXBoQmFzZS92MS4wL29yZ2FuaXphdGlvbi8kT3JnSWQvYnJhbmRpbmcvbG9jYWxpemF0aW9ucy8wL2N1c3RvbUNT
UyIgJGNzc0J5dGVzICd0ZXh0L2NzcycgJG51bGwgLVJhdyB8IE91dC1OdWxsOyAkdXBsb2FkZWQ9JHRydWU7IFdyaXRlLU9rICJVcGxvYWRlZCAkKCR2YXJp
YW50LmxhYmVsKSAodGhlbWVzIG5hdGl2ZSBwYWdlcyArIHVzZXIgZmxvd3MpLiIgfQ0KICAgICAgICAgICAgY2F0Y2ggeyBEYmcgIiQoJHZhcmlhbnQubGFi
ZWwpIGF0dGVtcHQgJHthfTogJCgkXy5FeGNlcHRpb24uTWVzc2FnZSkiOyBpZiAoJGEgLWx0IDMpIHsgUHVtcC1TbGVlcCAzIH0gfQ0KICAgICAgICB9DQog
ICAgICAgIGlmICgtbm90ICR1cGxvYWRlZCAtYW5kICR2YXJpYW50LmxhYmVsIC1saWtlICcqY3JlZGl0KicpIHsgV3JpdGUtSW5mbyAnQ3JlZGl0IHZhcmlh
bnQgd2FzIHJlamVjdGVkOyByZXRyeWluZyB3aXRob3V0IHRoZSBjcmVkaXQgbGluZS4uLicgfQ0KICAgIH0NCiAgICBpZiAoLW5vdCAkdXBsb2FkZWQpIHsg
V3JpdGUtV2FybjIgJ0NvdWxkIG5vdCB1cGxvYWQgY3VzdG9tQ1NTIChicmFuZGluZyBjb2xvcnMvbG9nbyBzdGlsbCBhcHBsaWVkKS4nIH0NCn0NCiNlbmRy
ZWdpb24NCg0KI3JlZ2lvbiAtLS0tLS0tLS0tIFVzZXIgZmxvd3MgLS0tLS0tLS0tLQ0KZnVuY3Rpb24gU2V0LVVzZXJGbG93cyB7DQogICAgV3JpdGUtU2Vj
dGlvbiAnVXNlciBmbG93cycNCiAgICB0cnkgeyAkZmxvd3MgPSAoSW52b2tlLUFwcCBHRVQgIiRHcmFwaEJhc2UvYmV0YS9pZGVudGl0eS9iMmNVc2VyRmxv
d3MiKS52YWx1ZSB9DQogICAgY2F0Y2ggeyBXcml0ZS1XYXJuMiAiQ291bGQgbm90IGVudW1lcmF0ZSB1c2VyIGZsb3dzOiAkKCRfLkV4Y2VwdGlvbi5NZXNz
YWdlKSI7IHJldHVybiB9DQogICAgaWYgKC1ub3QgJGZsb3dzIC1vciBAKCRmbG93cykuQ291bnQgLWVxIDApIHsgV3JpdGUtSW5mbyAnTm8gYnVpbHQtaW4g
dXNlciBmbG93cyBmb3VuZCAoY3VzdG9tLXBvbGljeS1vbmx5IHRlbmFudD8pLic7IHJldHVybiB9DQogICAgZm9yZWFjaCAoJGYgaW4gJGZsb3dzKSB7IFdy
aXRlLU9rICJUaGVtZWQgdmlhIGNvbXBhbnkgYnJhbmRpbmc6ICQoJGYuaWQpIiB9DQogICAgV3JpdGUtSW5mbyAnVXNlciBmbG93cyBwaWNrIHVwIHRoZSBN
b25va2FpIGNvbG9ycywgbG9nb3MgYW5kIGN1c3RvbUNTUyBhdXRvbWF0aWNhbGx5LicNCn0NCiNlbmRyZWdpb24NCg0KI3JlZ2lvbiAtLS0tLS0tLS0tIEN1
c3RvbSBwb2xpY2llcyAtLS0tLS0tLS0tDQpmdW5jdGlvbiBHZXQtUG9saWN5WG1sKCRwb2xpY3lJZCl7DQogICAgIyBGZXRjaCB0aGUgcG9saWN5IGFzIFJB
VyBURVhULiBJbnZva2UtUmVzdE1ldGhvZCBhdXRvLWRlc2VyaWFsaXplcyBhbiBYTUwNCiAgICAjIHJlc3BvbnNlIGludG8gYW4gWG1sRG9jdW1lbnQsIGFu
ZCBbc3RyaW5nXSBvZiB0aGF0IGlzIG5vdCB0aGUgcG9saWN5IG1hcmt1cCAtDQogICAgIyByZS11cGxvYWRpbmcgaXQgcHJvZHVjZWQgIkRhdGEgYXQgdGhl
IHJvb3QgbGV2ZWwgaXMgaW52YWxpZCIgKEhUVFAgNDAwKS4NCiAgICAjIEludm9rZS1XZWJSZXF1ZXN0IHJldHVybnMgdGhlIGJ5dGVzL3N0cmluZyB1bnRv
dWNoZWQuDQogICAgJHVyaSA9ICIkR3JhcGhCYXNlL2JldGEvdHJ1c3RGcmFtZXdvcmsvcG9saWNpZXMvJHBvbGljeUlkLyIgKyAnJHZhbHVlJw0KICAgIHRy
eSB7DQogICAgICAgICRyZXNwID0gSW52b2tlLVdlYlJlcXVlc3QgLVVyaSAkdXJpIC1IZWFkZXJzIEB7IEF1dGhvcml6YXRpb24gPSAiQmVhcmVyICRzY3Jp
cHQ6QXBwVG9rZW4iIH0gLVVzZUJhc2ljUGFyc2luZyAtRXJyb3JBY3Rpb24gU3RvcA0KICAgICAgICAkdGV4dCA9IGlmICgkcmVzcC5Db250ZW50IC1pcyBb
Ynl0ZVtdXSkgeyBbU3lzdGVtLlRleHQuRW5jb2RpbmddOjpVVEY4LkdldFN0cmluZygkcmVzcC5Db250ZW50KSB9IGVsc2UgeyBbc3RyaW5nXSRyZXNwLkNv
bnRlbnQgfQ0KICAgICAgICBpZiAoJG51bGwgLWVxICR0ZXh0KSB7IHJldHVybiAkbnVsbCB9DQogICAgICAgICMgU3RyaXAgYSBCT00gLyBhbnkgbGVhZGlu
ZyBqdW5rIHNvIHRoZSBYTUwgc3RhcnRzIGV4YWN0bHkgYXQgJzwnLg0KICAgICAgICAkdGV4dCA9ICR0ZXh0LlRyaW1TdGFydChbY2hhcl0weEZFRkYsW2No
YXJdMHhGRkZFKQ0KICAgICAgICAkbHQgPSAkdGV4dC5JbmRleE9mKCc8Jyk7IGlmICgkbHQgLWd0IDApIHsgJHRleHQgPSAkdGV4dC5TdWJzdHJpbmcoJGx0
KSB9DQogICAgICAgIHJldHVybiAkdGV4dA0KICAgIH0NCiAgICBjYXRjaCB7IERiZyAiZmV0Y2ggcG9saWN5ICR7cG9saWN5SWR9OiAkKEdldC1IdHRwRXJy
b3JEZXRhaWwgJF8pIjsgcmV0dXJuICRudWxsIH0NCn0NCmZ1bmN0aW9uIEdldC1Db250ZW50RGF0YVVyaXMoW3N0cmluZ1tdXSR4bWxzKXsNCiAgICAjIE1h
cCBDb250ZW50RGVmaW5pdGlvbiBJZCAtPiBEYXRhVXJpIGZyb20gd2hhdGV2ZXIgcG9saWNpZXMgd2UgY291bGQgcmVhZCwgc28NCiAgICAjIHRoZSBvdmVy
cmlkZXMgd2UgZW1pdCBjYXJyeSB0aGUgZXhhY3QgY29udHJhY3QgdmVyc2lvbiB0aGlzIHRlbmFudCB1c2VzLg0KICAgICRtYXAgPSBAe30NCiAgICBmb3Jl
YWNoICgkeCBpbiAkeG1scykgew0KICAgICAgICBpZiAoLW5vdCAkeCkgeyBjb250aW51ZSB9DQogICAgICAgIGZvcmVhY2ggKCRtIGluIFtyZWdleF06Ok1h
dGNoZXMoJHgsJyg/cyk8Q29udGVudERlZmluaXRpb25ccytJZD0iKFteIl0rKSIuKj88RGF0YVVyaT5ccyooW148XHNdKylccyo8L0RhdGFVcmk+JykpIHsN
CiAgICAgICAgICAgICRpZCA9ICRtLkdyb3Vwc1sxXS5WYWx1ZQ0KICAgICAgICAgICAgaWYgKC1ub3QgJG1hcC5Db250YWluc0tleSgkaWQpKSB7ICRtYXBb
JGlkXSA9ICRtLkdyb3Vwc1syXS5WYWx1ZSB9DQogICAgICAgIH0NCiAgICB9DQogICAgcmV0dXJuICRtYXANCn0NCmZ1bmN0aW9uIEJ1aWxkLU92ZXJyaWRl
WG1sIHsNCiAgICBwYXJhbShbc3RyaW5nXSRCYXNlVXJsLFtoYXNodGFibGVdJERhdGFVcmlzKQ0KICAgICRmYWxsYmFjayA9IEB7DQogICAgICAgICdhcGku
c2lnbnVwb3JzaWduaW4nICAgICAgICAgICAgID0gJ3Vybjpjb206bWljcm9zb2Z0OmFhZDpiMmM6ZWxlbWVudHM6Y29udHJhY3Q6dW5pZmllZHNzcDoyLjEu
NycNCiAgICAgICAgJ2FwaS5zZWxmYXNzZXJ0ZWQnICAgICAgICAgICAgICAgPSAndXJuOmNvbTptaWNyb3NvZnQ6YWFkOmIyYzplbGVtZW50czpjb250cmFj
dDpzZWxmYXNzZXJ0ZWQ6Mi4xLjcnDQogICAgICAgICdhcGkuc2VsZmFzc2VydGVkLnByb2ZpbGV1cGRhdGUnID0gJ3Vybjpjb206bWljcm9zb2Z0OmFhZDpi
MmM6ZWxlbWVudHM6Y29udHJhY3Q6c2VsZmFzc2VydGVkOjIuMS43Jw0KICAgICAgICAnYXBpLmxvY2FsYWNjb3VudHNpZ251cCcgICAgICAgICA9ICd1cm46
Y29tOm1pY3Jvc29mdDphYWQ6YjJjOmVsZW1lbnRzOmNvbnRyYWN0OnNlbGZhc3NlcnRlZDoyLjEuNycNCiAgICAgICAgJ2FwaS5sb2NhbGFjY291bnRwYXNz
d29yZHJlc2V0JyAgPSAndXJuOmNvbTptaWNyb3NvZnQ6YWFkOmIyYzplbGVtZW50czpjb250cmFjdDpzZWxmYXNzZXJ0ZWQ6Mi4xLjcnDQogICAgICAgICdh
cGkubG9jYWxhY2NvdW50c2lnbmluJyAgICAgICAgID0gJ3Vybjpjb206bWljcm9zb2Z0OmFhZDpiMmM6ZWxlbWVudHM6Y29udHJhY3Q6c2VsZmFzc2VydGVk
OjIuMS43Jw0KICAgICAgICAnYXBpLmlkcHNlbGVjdGlvbnMnICAgICAgICAgICAgICA9ICd1cm46Y29tOm1pY3Jvc29mdDphYWQ6YjJjOmVsZW1lbnRzOmNv
bnRyYWN0OnByb3ZpZGVyc2VsZWN0aW9uOjEuMi4xJw0KICAgICAgICAnYXBpLmVycm9yJyAgICAgICAgICAgICAgICAgICAgICA9ICd1cm46Y29tOm1pY3Jv
c29mdDphYWQ6YjJjOmVsZW1lbnRzOmNvbnRyYWN0Omdsb2JhbGV4Y2VwdGlvbjoxLjIuMScNCiAgICB9DQogICAgJHRtcGwgPSBAew0KICAgICAgICAnYXBp
LnNpZ251cG9yc2lnbmluJyAgICAgICAgICAgICA9ICd1bmlmaWVkLmh0bWwnDQogICAgICAgICdhcGkuc2VsZmFzc2VydGVkJyAgICAgICAgICAgICAgID0g
J3NlbGZBc3NlcnRlZC5odG1sJw0KICAgICAgICAnYXBpLnNlbGZhc3NlcnRlZC5wcm9maWxldXBkYXRlJyA9ICdzZWxmQXNzZXJ0ZWQuaHRtbCcNCiAgICAg
ICAgJ2FwaS5sb2NhbGFjY291bnRzaWdudXAnICAgICAgICAgPSAnc2VsZkFzc2VydGVkLmh0bWwnDQogICAgICAgICdhcGkubG9jYWxhY2NvdW50cGFzc3dv
cmRyZXNldCcgID0gJ3NlbGZBc3NlcnRlZC5odG1sJw0KICAgICAgICAnYXBpLmxvY2FsYWNjb3VudHNpZ25pbicgICAgICAgICA9ICdzZWxmQXNzZXJ0ZWQu
aHRtbCcNCiAgICAgICAgJ2FwaS5pZHBzZWxlY3Rpb25zJyAgICAgICAgICAgICAgPSAnaWRwU2VsZWN0b3IuaHRtbCcNCiAgICAgICAgJ2FwaS5lcnJvcicg
ICAgICAgICAgICAgICAgICAgICAgPSAnZXhjZXB0aW9uLmh0bWwnDQogICAgfQ0KICAgICRzYiA9IE5ldy1PYmplY3QgU3lzdGVtLlRleHQuU3RyaW5nQnVp
bGRlcg0KICAgIFt2b2lkXSRzYi5BcHBlbmRMaW5lKCcgICAgICA8IS0tIE1vbm9rYWlCcmFuZGluZzpCRUdJTiAobWFuYWdlZCBieSBTZXQtQjJDLU1vbm9r
YWkucHMxIC0gZG8gbm90IGVkaXQgYnkgaGFuZCkgLS0+JykNCiAgICBmb3JlYWNoICgkaWQgaW4gJHRtcGwuS2V5cykgew0KICAgICAgICAkZHUgPSBpZiAo
JERhdGFVcmlzLkNvbnRhaW5zS2V5KCRpZCkpIHsgJERhdGFVcmlzWyRpZF0gfSBlbHNlIHsgJGZhbGxiYWNrWyRpZF0gfQ0KICAgICAgICBbdm9pZF0kc2Iu
QXBwZW5kTGluZSgiICAgICAgPENvbnRlbnREZWZpbml0aW9uIElkPWAiJGlkYCI+IikNCiAgICAgICAgW3ZvaWRdJHNiLkFwcGVuZExpbmUoIiAgICAgICAg
PExvYWRVcmk+JEJhc2VVcmwvJCgkdG1wbFskaWRdKTwvTG9hZFVyaT4iKQ0KICAgICAgICBbdm9pZF0kc2IuQXBwZW5kTGluZSgiICAgICAgICA8RGF0YVVy
aT4kZHU8L0RhdGFVcmk+IikNCiAgICAgICAgW3ZvaWRdJHNiLkFwcGVuZExpbmUoJyAgICAgIDwvQ29udGVudERlZmluaXRpb24+JykNCiAgICB9DQogICAg
W3ZvaWRdJHNiLkFwcGVuZExpbmUoJyAgICAgIDwhLS0gTW9ub2thaUJyYW5kaW5nOkVORCAtLT4nKQ0KICAgIHJldHVybiAkc2IuVG9TdHJpbmcoKQ0KfQ0K
ZnVuY3Rpb24gTWVyZ2UtRXh0ZW5zaW9uc1htbCB7DQogICAgcGFyYW0oW3N0cmluZ10kWG1sLFtzdHJpbmddJE92ZXJyaWRlcykNCiAgICAjIFN0cmlwIGFu
eSBwcmV2aW91cyBtYW5hZ2VkIGJsb2NrIChpZGVtcG90ZW50IHJlLXJ1bikuIENvbnN1bWUgc3Vycm91bmRpbmcNCiAgICAjIHdoaXRlc3BhY2UgdG9vIHNv
IHJlcGVhdGVkIHJ1bnMgY29udmVyZ2UgaW5zdGVhZCBvZiBhY2NyZXRpbmcgYmxhbmsgbGluZXMuDQogICAgJFhtbCA9IFtyZWdleF06OlJlcGxhY2UoJFht
bCwnKD9zKVxzKjwhLS0gTW9ub2thaUJyYW5kaW5nOkJFR0lOLio/TW9ub2thaUJyYW5kaW5nOkVORCAtLT5ccyonLCJgcmBuICAgICAgIikNCg0KICAgICRp
bm5lciA9ICI8Q29udGVudERlZmluaXRpb25zPmByYG4kT3ZlcnJpZGVzICAgIDwvQ29udGVudERlZmluaXRpb25zPiINCg0KICAgIGlmICgkWG1sIC1tYXRj
aCAnKD9zKTxCdWlsZGluZ0Jsb2Nrcz4nKSB7DQogICAgICAgIGlmICgkWG1sIC1tYXRjaCAnKD9zKTxDb250ZW50RGVmaW5pdGlvbnM+Jykgew0KICAgICAg
ICAgICAgIyBJbnNlcnQgb3VyIG1hbmFnZWQgQ29udGVudERlZmluaXRpb24gZWxlbWVudHMgYWZ0ZXIgdGhlIG9wZW5pbmcgdGFnLg0KICAgICAgICAgICAg
cmV0dXJuIFtyZWdleF06OlJlcGxhY2UoJFhtbCwnKDxDb250ZW50RGVmaW5pdGlvbnM+KScsImAkMWByYG4kT3ZlcnJpZGVzIiwxKQ0KICAgICAgICB9DQog
ICAgICAgICMgQnVpbGRpbmdCbG9ja3MgcHJlc2VudCBidXQgbm8gQ29udGVudERlZmluaXRpb25zIC0+IGFkZCBvbmUgcmlnaHQgYWZ0ZXIgaXQuDQogICAg
ICAgIHJldHVybiBbcmVnZXhdOjpSZXBsYWNlKCRYbWwsJyg8QnVpbGRpbmdCbG9ja3M+KScsImAkMWByYG4gICAgJGlubmVyIiwxKQ0KICAgIH0NCiAgICAj
IE5vIEJ1aWxkaW5nQmxvY2tzIHlldC4gU2NoZW1hIG9yZGVyIGlzIEJhc2VQb2xpY3ksIHRoZW4gQnVpbGRpbmdCbG9ja3MsIHRoZW4NCiAgICAjIENsYWlt
c1Byb3ZpZGVycy8uLi4gc28gaW5zZXJ0IEFGVEVSIDwvQmFzZVBvbGljeT4gd2hlbiBwcmVzZW50IChFeHRlbnNpb25zDQogICAgIyBhbHdheXMgaGFzIG9u
ZSk7IG90aGVyd2lzZSByaWdodCBhZnRlciB0aGUgcm9vdCBvcGVuIHRhZy4NCiAgICBpZiAoJFhtbCAtbWF0Y2ggJyg/cyk8L0Jhc2VQb2xpY3k+Jykgew0K
ICAgICAgICByZXR1cm4gW3JlZ2V4XTo6UmVwbGFjZSgkWG1sLCcoPC9CYXNlUG9saWN5PiknLCJgJDFgcmBuYHJgbiAgPEJ1aWxkaW5nQmxvY2tzPmByYG4g
ICAgJGlubmVyYHJgbiAgPC9CdWlsZGluZ0Jsb2Nrcz4iLDEpDQogICAgfQ0KICAgIHJldHVybiBbcmVnZXhdOjpSZXBsYWNlKCRYbWwsJyg8VHJ1c3RGcmFt
ZXdvcmtQb2xpY3lcYltePl0qPiknLCJgJDFgcmBuICA8QnVpbGRpbmdCbG9ja3M+YHJgbiAgICAkaW5uZXJgcmBuICA8L0J1aWxkaW5nQmxvY2tzPiIsMSkN
Cn0NCmZ1bmN0aW9uIFNldC1DdXN0b21Qb2xpY2llcyB7DQogICAgcGFyYW0oW3N0cmluZ10kQmFzZVVybCxbc3RyaW5nXSRFeHRJZCxbc3RyaW5nXSRCYXNl
SWQsW3N0cmluZ10kQmFja3VwRGlyLFtzd2l0Y2hdJERyeVJ1bikNCiAgICBXcml0ZS1TZWN0aW9uICdDdXN0b20gcG9saWNpZXMnDQoNCiAgICAkZXh0ID0g
R2V0LVBvbGljeVhtbCAkRXh0SWQNCiAgICBpZiAoLW5vdCAkZXh0KSB7IFdyaXRlLUluZm8gIk5vICckRXh0SWQnIHBvbGljeSBmb3VuZDsgc2tpcHBpbmcg
Y3VzdG9tLXBvbGljeSB0aGVtaW5nICh1c2VyIGZsb3dzICsgYnJhbmRpbmcgc3RpbGwgYXBwbGllZCkuIjsgcmV0dXJuIH0NCiAgICAkYmFzZSA9IEdldC1Q
b2xpY3lYbWwgJEJhc2VJZA0KICAgICRkYXRhVXJpcyA9IEdldC1Db250ZW50RGF0YVVyaXMgQCgkYmFzZSwkZXh0KQ0KICAgIERiZyAoImRpc2NvdmVyZWQg
RGF0YVVyaXM6ICIgKyAoKCRkYXRhVXJpcy5HZXRFbnVtZXJhdG9yKCkgfCBGb3JFYWNoLU9iamVjdCB7ICIkKCRfLktleSk9JCgkXy5WYWx1ZSkiIH0pIC1q
b2luICc7ICcpKQ0KDQogICAgIyBHdWFyZDogaWYgdGhlIEV4dGVuc2lvbnMgcG9saWN5IGFscmVhZHkgaGFuZC1kZWZpbmVzIG9uZSBvZiB0aGVzZSBwYWdl
DQogICAgIyBDb250ZW50RGVmaW5pdGlvbnMgKG91dHNpZGUgb3VyIG1hbmFnZWQgbWFya2VycyksIGRvIG5vdCByaXNrIGEgZHVwbGljYXRlLUlkDQogICAg
IyBpbnZhbGlkIHBvbGljeSAtIHRlbGwgdGhlIHVzZXIgYW5kIHN0b3AuDQogICAgJGNsZWFuID0gW3JlZ2V4XTo6UmVwbGFjZSgkZXh0LCcoP3MpPCEtLSBN
b25va2FpQnJhbmRpbmc6QkVHSU4uKj9Nb25va2FpQnJhbmRpbmc6RU5EIC0tPicsJycpDQogICAgZm9yZWFjaCAoJGlkIGluIEAoJ2FwaS5zaWdudXBvcnNp
Z25pbicsJ2FwaS5zZWxmYXNzZXJ0ZWQnLCdhcGkuaWRwc2VsZWN0aW9ucycsJ2FwaS5lcnJvcicpKSB7DQogICAgICAgIGlmICgkY2xlYW4gLW1hdGNoIFty
ZWdleF06OkVzY2FwZSgiPENvbnRlbnREZWZpbml0aW9uIElkPWAiJGlkYCIiKSkgew0KICAgICAgICAgICAgV3JpdGUtV2FybjIgIkV4dGVuc2lvbnMgYWxy
ZWFkeSBkZWZpbmVzIENvbnRlbnREZWZpbml0aW9uICckaWQnLiBTa2lwcGluZyBwb2xpY3kgcGF0Y2ggdG8gYXZvaWQgYSBjb25mbGljdDsgYWRkIHRoZSBM
b2FkVXJpIG92ZXJyaWRlcyBtYW51YWxseSwgb3IgcG9pbnQgdGhlbSBhdCAkQmFzZVVybC4iDQogICAgICAgICAgICByZXR1cm4NCiAgICAgICAgfQ0KICAg
IH0NCg0KICAgICRvdmVycmlkZXMgPSBCdWlsZC1PdmVycmlkZVhtbCAtQmFzZVVybCAkQmFzZVVybCAtRGF0YVVyaXMgJGRhdGFVcmlzDQogICAgJG1lcmdl
ZCA9IE1lcmdlLUV4dGVuc2lvbnNYbWwgLVhtbCAkZXh0IC1PdmVycmlkZXMgJG92ZXJyaWRlcw0KICAgICMgQmVsdC1hbmQtc3VzcGVuZGVyczogZW5zdXJl
IHRoZSBwYXlsb2FkIGJlZ2lucyBleGFjdGx5IGF0IHRoZSBYTUwgcm9vdC4NCiAgICAkbWVyZ2VkID0gJG1lcmdlZC5UcmltU3RhcnQoW2NoYXJdMHhGRUZG
LFtjaGFyXTB4RkZGRSkNCiAgICAkbHQgPSAkbWVyZ2VkLkluZGV4T2YoJzw/eG1sJyk7IGlmICgkbHQgLWx0IDApIHsgJGx0ID0gJG1lcmdlZC5JbmRleE9m
KCc8JykgfTsgaWYgKCRsdCAtZ3QgMCkgeyAkbWVyZ2VkID0gJG1lcmdlZC5TdWJzdHJpbmcoJGx0KSB9DQogICAgaWYgKC1ub3QgKCRtZXJnZWQuVHJpbVN0
YXJ0KCkgLW1hdGNoICdePCcpKSB7IFdyaXRlLUVycjIgJ01lcmdlZCBwb2xpY3kgZG9lcyBub3Qgc3RhcnQgd2l0aCBYTUw7IGFib3J0aW5nIHVwbG9hZCB0
byBhdm9pZCBjb3JydXB0aW5nIHRoZSBwb2xpY3kuJzsgcmV0dXJuIH0NCg0KICAgIE5ldy1JdGVtIC1JdGVtVHlwZSBEaXJlY3RvcnkgLVBhdGggJEJhY2t1
cERpciAtRm9yY2UgfCBPdXQtTnVsbA0KICAgICRzdGFtcCA9IEdldC1EYXRlIC1Gb3JtYXQgeXl5eU1NZGQtSEhtbXNzDQogICAgJGJhY2t1cFBhdGggPSBK
b2luLVBhdGggJEJhY2t1cERpciAiJEV4dElkLmJhY2t1cC0kc3RhbXAueG1sIg0KICAgIFNldC1Db250ZW50IC1QYXRoICRiYWNrdXBQYXRoIC1WYWx1ZSAk
ZXh0IC1FbmNvZGluZyBVVEY4DQogICAgV3JpdGUtSW5mbyAiQmFja2VkIHVwIG9yaWdpbmFsIHRvICRiYWNrdXBQYXRoIg0KDQogICAgaWYgKCREcnlSdW4p
IHsNCiAgICAgICAgJHByZXZpZXdQYXRoID0gSm9pbi1QYXRoICRCYWNrdXBEaXIgIiRFeHRJZC5tb25va2FpLXByZXZpZXctJHN0YW1wLnhtbCINCiAgICAg
ICAgU2V0LUNvbnRlbnQgLVBhdGggJHByZXZpZXdQYXRoIC1WYWx1ZSAkbWVyZ2VkIC1FbmNvZGluZyBVVEY4DQogICAgICAgIFdyaXRlLUluZm8gIltEcnlS
dW5dIFByb3Bvc2VkIEV4dGVuc2lvbnMgcG9saWN5IHdyaXR0ZW4gdG8gJHByZXZpZXdQYXRoIChub3QgdXBsb2FkZWQpLiINCiAgICAgICAgcmV0dXJuDQog
ICAgfQ0KDQogICAgJGJ5dGVzID0gKE5ldy1PYmplY3QgU3lzdGVtLlRleHQuVVRGOEVuY29kaW5nKCRmYWxzZSkpLkdldEJ5dGVzKCRtZXJnZWQpDQogICAg
JHVwbG9hZGVkPSRmYWxzZQ0KICAgIGZvciAoJHU9MTsgJHUgLWxlIDggLWFuZCAtbm90ICR1cGxvYWRlZDsgJHUrKykgew0KICAgICAgICB0cnkgeyBJbnZv
a2UtQXBwIFBVVCAoIiRHcmFwaEJhc2UvYmV0YS90cnVzdEZyYW1ld29yay9wb2xpY2llcy8kRXh0SWQvIiArICckdmFsdWUnKSAkYnl0ZXMgJ2FwcGxpY2F0
aW9uL3htbCcgJG51bGwgLVJhdyB8IE91dC1OdWxsOyAkdXBsb2FkZWQ9JHRydWUgfQ0KICAgICAgICBjYXRjaCB7IERiZyAiZXh0IHVwbG9hZCBhdHRlbXB0
ICR7dX06ICQoJF8uRXhjZXB0aW9uLk1lc3NhZ2UpIjsgaWYgKCR1IC1sdCA4KSB7IFdyaXRlLUluZm8gJ0V4dGVuc2lvbnMgdXBsb2FkIG5vdCBhY2NlcHRl
ZCB5ZXQ7IHJldHJ5aW5nLi4uJzsgUHVtcC1TbGVlcCAxMiB9IGVsc2UgeyBXcml0ZS1FcnIyICJVcGxvYWQgZmFpbGVkOiAkKCRfLkV4Y2VwdGlvbi5NZXNz
YWdlKSIgfSB9DQogICAgfQ0KICAgIGlmICgkdXBsb2FkZWQpIHsNCiAgICAgICAgV3JpdGUtT2sgIlBhdGNoZWQgJEV4dElkIC0gcGFnZSB0ZW1wbGF0ZXMg
bm93IGxvYWQgZnJvbSAkQmFzZVVybCINCiAgICAgICAgV3JpdGUtSW5mbyAnUmVseWluZy1wYXJ0eSBwb2xpY2llcyBpbmhlcml0IHRoaXMgYXV0b21hdGlj
YWxseTsgbm8gZnVydGhlciB1cGxvYWRzIG5lZWRlZC4nDQogICAgfQ0KfQ0KI2VuZHJlZ2lvbg0KDQojcmVnaW9uIC0tLS0tLS0tLS0gTW9kdWxlIGNoZWNr
IC0tLS0tLS0tLS0NCmZ1bmN0aW9uIEVuc3VyZS1Nb2R1bGVzIHsNCiAgICAkbmVlZGVkID0gJ0F6LkFjY291bnRzJywnQXouUmVzb3VyY2VzJywnQXouU3Rv
cmFnZScsJ01pY3Jvc29mdC5HcmFwaC5BdXRoZW50aWNhdGlvbicNCiAgICAkbWlzc2luZyA9ICRuZWVkZWQgfCBXaGVyZS1PYmplY3QgeyAtbm90IChHZXQt
TW9kdWxlIC1MaXN0QXZhaWxhYmxlIC1OYW1lICRfKSB9DQogICAgaWYgKCRtaXNzaW5nKSB7DQogICAgICAgIFdyaXRlLVdhcm4yICJNaXNzaW5nIG1vZHVs
ZXM6ICQoJG1pc3NpbmcgLWpvaW4gJywgJykiDQogICAgICAgICRhbnMgPSBSZWFkLUhvc3QgJ0luc3RhbGwgdGhlbSBub3cgZm9yIEN1cnJlbnRVc2VyPyAo
eS9OKScNCiAgICAgICAgaWYgKCRhbnMgLW1hdGNoICdeKHl8eWVzKSQnKSB7IEluc3RhbGwtTW9kdWxlICRtaXNzaW5nIC1TY29wZSBDdXJyZW50VXNlciAt
UmVwb3NpdG9yeSBQU0dhbGxlcnkgLUZvcmNlIC1BbGxvd0Nsb2JiZXIgfQ0KICAgICAgICBlbHNlIHsgV3JpdGUtRXJyMiAnUmVxdWlyZWQgbW9kdWxlcyBh
cmUgbWlzc2luZzsgYWJvcnRpbmcuJzsgcmV0dXJuICRmYWxzZSB9DQogICAgfQ0KICAgIEltcG9ydC1Nb2R1bGUgQXouQWNjb3VudHMsIEF6LlJlc291cmNl
cywgQXouU3RvcmFnZSwgTWljcm9zb2Z0LkdyYXBoLkF1dGhlbnRpY2F0aW9uIC1FcnJvckFjdGlvbiBTaWxlbnRseUNvbnRpbnVlDQogICAgcmV0dXJuICR0
cnVlDQp9DQojZW5kcmVnaW9uDQoNCiNyZWdpb24gLS0tLS0tLS0tLSBNYWluIC0tLS0tLS0tLS0NCmZ1bmN0aW9uIEludm9rZS1CMkNUaGVtZSB7DQogICAg
cGFyYW0oDQogICAgICAgIFtzdHJpbmddJFRlbmFudElkICAgICAgID0gJFRlbmFudElkLA0KICAgICAgICBbc3RyaW5nXSRUZW5hbnREb21haW4gICA9ICRU
ZW5hbnREb21haW4sDQogICAgICAgIFtzdHJpbmddJFN1YnNjcmlwdGlvbklkID0gJFN1YnNjcmlwdGlvbklkLA0KICAgICAgICBbc3RyaW5nXSRDb21wYW55
TmFtZSAgICA9ICRDb21wYW55TmFtZSwNCiAgICAgICAgW3N0cmluZ10kUGFsZXR0ZSAgICAgICAgPSAkUGFsZXR0ZSwNCiAgICAgICAgW3N3aXRjaF0kVXNl
Q3VycmVudENvbnRleHQNCiAgICApDQogICAgIyBSZS1yZXNvbHZlIHRoZSBwYWxldHRlIGluIGNhc2UgYSBjYWxsZXIgKGUuZy4gdGhlIGRlcGxveSBHVUkp
IHNlbGVjdGVkIGENCiAgICAjIGRpZmZlcmVudCBvbmUgYWZ0ZXIgZG90LXNvdXJjaW5nIHRoaXMgc2NyaXB0IGFzIGEgbGlicmFyeS4NCiAgICBpZiAoJFBh
bGV0dGVzLkNvbnRhaW5zS2V5KCRQYWxldHRlKSkgeyAkc2NyaXB0OlBhbGV0dGUgPSAkUGFsZXR0ZTsgJHNjcmlwdDpNSyA9ICRQYWxldHRlc1skUGFsZXR0
ZV0gfQ0KICAgICRza2lwSG9zdGluZyA9ICRmYWxzZQ0KICAgICRzY3JpcHQ6U2F3RXJyb3IgPSAkZmFsc2UNCiAgICB0cnkgew0KaWYgKC1ub3QgJFVzZUN1
cnJlbnRDb250ZXh0KSB7DQogICAgV3JpdGUtSG9zdCAnJw0KICAgIFdyaXRlLUhvc3QgJyAgKz09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09
PT09PT09PT09PT0rJyAtRm9yZWdyb3VuZENvbG9yIEdyZWVuDQogICAgV3JpdGUtSG9zdCAnICB8ICAgQXp1cmUgQUQgQjJDIC0gTW9ub2thaSBwZXJzb25h
bGl6YXRpb24gICAgICB8JyAtRm9yZWdyb3VuZENvbG9yIEdyZWVuDQogICAgV3JpdGUtSG9zdCAnICArPT09PT09PT09PT09PT09PT09PT09PT09PT09PT09
PT09PT09PT09PT09PT09PSsnIC1Gb3JlZ3JvdW5kQ29sb3IgR3JlZW4NCn0gZWxzZSB7DQogICAgV3JpdGUtU2VjdGlvbiAiQXBwbHlpbmcgJFBhbGV0dGUg
dGhlbWUiDQp9DQppZiAoJERyeVJ1bikgeyBXcml0ZS1XYXJuMiAnRHJ5UnVuOiBhc3NldHMgYXJlIGdlbmVyYXRlZCBsb2NhbGx5IGFuZCBhIHBsYW4gaXMg
cHJpbnRlZDsgbm90aGluZyBpcyBjcmVhdGVkIG9yIGNoYW5nZWQuJyB9DQoNCiMgQWx3YXlzIGdlbmVyYXRlIHRoZSBhc3NldHMgZmlyc3QgKHdvcmtzIG9m
ZmxpbmUsIGFuZCBEcnlSdW4gbmVlZHMgdGhlbSkuDQppZiAoLW5vdCAkT3V0cHV0RGlyKSB7ICRPdXRwdXREaXIgPSBKb2luLVBhdGggJGVudjpURU1QICJi
MmMtbW9ub2thaS1hc3NldHMiIH0NCiRhc3NldHMgPSBCdWlsZC1Bc3NldHMgLURpciAkT3V0cHV0RGlyIC1Db21wYW55ICRDb21wYW55TmFtZQ0KJGJhY2t1
cERpciA9IEpvaW4tUGF0aCAkc2NyaXB0OlNjcmlwdERpciAnbW9ub2thaS1iYWNrdXBzJw0KDQppZiAoJERyeVJ1bikgew0KICAgIFdyaXRlLVNlY3Rpb24g
J1BsYW4gKERyeVJ1biknDQogICAgV3JpdGUtSW5mbyAiQ29tcGFueSBuYW1lIDogJENvbXBhbnlOYW1lIg0KICAgIFdyaXRlLUluZm8gIkFzc2V0cyAgICAg
ICA6ICRPdXRwdXREaXIiDQogICAgV3JpdGUtSW5mbyAiV291bGQgaG9zdCAgIDogbmV3IEF6dXJlIEJsb2Igc3RhdGljIHdlYnNpdGUgaW4gUkcgJyRSZXNv
dXJjZUdyb3VwJyAoJExvY2F0aW9uKSINCiAgICBXcml0ZS1JbmZvICJXb3VsZCBicmFuZCAgOiBiYWNrZ3JvdW5kLCBiYW5uZXIsIHNxdWFyZSBsb2dvcywg
ZmF2aWNvbiwgY3VzdG9tQ1NTLCBjb2xvcnMiDQogICAgV3JpdGUtSW5mbyAoIldvdWxkIHRoZW1lICA6IHVzZXIgZmxvd3MgKHZpYSBicmFuZGluZykgKyBj
dXN0b20gcG9saWN5ICd7MH0nIiAtZiAkRXh0ZW5zaW9uc1BvbGljeUlkKQ0KICAgICMgUmVuZGVyIHRoZSBDb250ZW50RGVmaW5pdGlvbiBvdmVycmlkZXMg
dGhhdCB3b3VsZCBiZSBpbmplY3RlZCAoZnVsbHkgb2ZmbGluZSkuDQogICAgaWYgKC1ub3QgJFNraXBDdXN0b21Qb2xpY2llcykgew0KICAgICAgICAkb3Zl
cnJpZGVzID0gQnVpbGQtT3ZlcnJpZGVYbWwgLUJhc2VVcmwgJ2h0dHBzOi8vPHlvdXItc3RhdGljLXNpdGU+JyAtRGF0YVVyaXMgQHt9DQogICAgICAgIE5l
dy1JdGVtIC1JdGVtVHlwZSBEaXJlY3RvcnkgLVBhdGggJGJhY2t1cERpciAtRm9yY2UgfCBPdXQtTnVsbA0KICAgICAgICAkcHJldmlld1BhdGggPSBKb2lu
LVBhdGggJGJhY2t1cERpciAoInswfS5tb25va2FpLW92ZXJyaWRlcy1wcmV2aWV3LnhtbCIgLWYgJEV4dGVuc2lvbnNQb2xpY3lJZCkNCiAgICAgICAgU2V0
LUNvbnRlbnQgLVBhdGggJHByZXZpZXdQYXRoIC1WYWx1ZSAkb3ZlcnJpZGVzIC1FbmNvZGluZyBVVEY4DQogICAgICAgIFdyaXRlLUluZm8gIkNvbnRlbnRE
ZWZpbml0aW9uIG92ZXJyaWRlcyBwcmV2aWV3IC0+ICRwcmV2aWV3UGF0aCINCiAgICB9DQogICAgV3JpdGUtSG9zdCAnJw0KICAgIFdyaXRlLU9rICdEcnlS
dW4gY29tcGxldGUuIFJldmlldyB0aGUgZ2VuZXJhdGVkIGFzc2V0cywgdGhlbiByZS1ydW4gd2l0aG91dCAtRHJ5UnVuLicNCiAgICByZXR1cm4NCn0NCg0K
IyBSZWFsIHJ1biBuZWVkcyB0aGUgQXp1cmUgLyBHcmFwaCBtb2R1bGVzLiBXaGVuIHRoZSBHVUkgZHJpdmVzIHVzIGl0IGhhcyBhbHJlYWR5DQojIGltcG9y
dGVkIHRoZW0gYW5kIGVzdGFibGlzaGVkIGEgY29udGV4dCwgc28gc2tpcCB0aGUgaW50ZXJhY3RpdmUgbW9kdWxlIGNoZWNrIHRoZW4uDQppZiAoLW5vdCAk
VXNlQ3VycmVudENvbnRleHQpIHsgaWYgKC1ub3QgKEVuc3VyZS1Nb2R1bGVzKSkgeyByZXR1cm4gfSB9DQoNCiMgLS0tLS0gQXp1cmUgc2lnbi1pbiAtLS0t
LQ0KIyBBbHdheXMgcmV1c2UgdGhlIGV4aXN0aW5nIEF6dXJlIHNpZ24taW4gaWYgdGhlcmUgaXMgb25lLiBPbmx5IGZhbGwgYmFjayB0byBhbg0KIyBpbnRl
cmFjdGl2ZSBkZXZpY2UtY29kZSBsb2dpbiB3aGVuIHRoZXJlIGlzIG5vIGNvbnRleHQgQU5EIHdlJ3JlIGFsbG93ZWQgdG8NCiMgcHJvbXB0IChpLmUuIG5v
dCBiZWluZyBkcml2ZW4gYnkgdGhlIEdVSSwgd2hpY2ggaGFuZGxlcyBzaWduLWluIGl0c2VsZikuDQpXcml0ZS1TZWN0aW9uICdTaWduIGluIHRvIEF6dXJl
Jw0KJGN0eCA9IEdldC1BekNvbnRleHQgLUVycm9yQWN0aW9uIFNpbGVudGx5Q29udGludWUNCmlmICgtbm90ICRjdHggLWFuZCAkQ3R4RmlsZSAtYW5kIChU
ZXN0LVBhdGggJEN0eEZpbGUpKSB7DQogICAgdHJ5IHsgSW1wb3J0LUF6Q29udGV4dCAtUGF0aCAkQ3R4RmlsZSAtRXJyb3JBY3Rpb24gU3RvcCB8IE91dC1O
dWxsIH0gY2F0Y2ggeyBEYmcgIkltcG9ydC1BekNvbnRleHQ6ICQoJF8uRXhjZXB0aW9uLk1lc3NhZ2UpIiB9DQogICAgJGN0eCA9IEdldC1BekNvbnRleHQg
LUVycm9yQWN0aW9uIFNpbGVudGx5Q29udGludWUNCn0NCmlmICgtbm90ICRjdHgpIHsNCiAgICBpZiAoJFVzZUN1cnJlbnRDb250ZXh0KSB7IFdyaXRlLUVy
cjIgJ05vIGV4aXN0aW5nIEF6dXJlIHNpZ24taW4gdG8gcmV1c2UuIFNpZ24gaW4gZmlyc3QsIHRoZW4gcmV0cnkuJzsgcmV0dXJuIH0NCiAgICBXcml0ZS1J
bmZvICdBIGRldmljZSBjb2RlIHdpbGwgYXBwZWFyIGJlbG93IC0gb3BlbiBodHRwczovL21pY3Jvc29mdC5jb20vZGV2aWNlbG9naW4gdG8gc2lnbiBpbi4n
DQogICAgQ29ubmVjdC1BekFjY291bnQgLVVzZURldmljZUF1dGhlbnRpY2F0aW9uIHwgT3V0LU51bGwNCiAgICAkY3R4ID0gR2V0LUF6Q29udGV4dA0KfQ0K
aWYgKC1ub3QgJGN0eCkgeyBXcml0ZS1FcnIyICdBenVyZSBzaWduLWluIGZhaWxlZC4nOyByZXR1cm4gfQ0KV3JpdGUtT2sgIlVzaW5nIEF6dXJlIHNpZ24t
aW46ICQoJGN0eC5BY2NvdW50LklkKSINCg0KIyAtLS0tLSBDaG9vc2UgaG9zdGluZyBzdWJzY3JpcHRpb24gKG9ubHkgd2hlbiBwcm92aXNpb25pbmcpIC0t
LS0tDQokYmFzZVVybCA9ICRBc3NldEJhc2VVcmwNCmlmICgtbm90ICRiYXNlVXJsKSB7DQogICAgaWYgKCRTdWJzY3JpcHRpb25JZCkgew0KICAgICAgICB0
cnkgeyBTZXQtQXpDb250ZXh0IC1TdWJzY3JpcHRpb24gJFN1YnNjcmlwdGlvbklkIC1FcnJvckFjdGlvbiBTdG9wIHwgT3V0LU51bGw7IFdyaXRlLU9rICJI
b3N0aW5nIGluIHN1YnNjcmlwdGlvbiAkKChHZXQtQXpDb250ZXh0KS5TdWJzY3JpcHRpb24uTmFtZSkiIH0NCiAgICAgICAgY2F0Y2ggeyBXcml0ZS1XYXJu
MiAiQ291bGQgbm90IHN3aXRjaCB0byBzdWJzY3JpcHRpb24gJHtTdWJzY3JpcHRpb25JZH06ICQoJF8uRXhjZXB0aW9uLk1lc3NhZ2UpLiBTa2lwcGluZyBh
c3NldCBob3N0aW5nLiI7ICRza2lwSG9zdGluZyA9ICR0cnVlIH0NCiAgICB9DQogICAgZWxzZWlmICgkVXNlQ3VycmVudENvbnRleHQpIHsNCiAgICAgICAg
IyBEcml2ZW4gYnkgdGhlIEdVSSB3aXRob3V0IGEgY2hvc2VuIHN1YnNjcmlwdGlvbjogbmV2ZXIgcHJvbXB0IGluIGENCiAgICAgICAgIyBjb25zb2xlLiBU
aGVtZSB0aGUgYnJhbmRpbmcgKyB1c2VyIGZsb3dzICh3aGljaCBuZWVkIG5vIGhvc3RpbmcpIGFuZA0KICAgICAgICAjIHNraXAgYXNzZXQgaG9zdGluZyAr
IGN1c3RvbS1wb2xpY3kgcGFnZSB0aGVtaW5nLg0KICAgICAgICBXcml0ZS1JbmZvICdObyBob3N0aW5nIHN1YnNjcmlwdGlvbiBzZWxlY3RlZDsgdGhlbWlu
ZyBicmFuZGluZyArIHVzZXIgZmxvd3Mgb25seSAoY3VzdG9tLXBvbGljeSBwYWdlcyBuZWVkIGEgc3Vic2NyaXB0aW9uIHRvIGhvc3QgYXNzZXRzKS4nDQog
ICAgICAgICRza2lwSG9zdGluZyA9ICR0cnVlDQogICAgfQ0KICAgIGVsc2Ugew0KICAgICAgICAkc3VicyA9IEdldC1BelN1YnNjcmlwdGlvbiAtV2Fybmlu
Z0FjdGlvbiBTaWxlbnRseUNvbnRpbnVlIHwgV2hlcmUtT2JqZWN0IHsgJF8uU3RhdGUgLWVxICdFbmFibGVkJyB9DQogICAgICAgIGlmICgtbm90ICRzdWJz
KSB7IFdyaXRlLUVycjIgJ05vIGVuYWJsZWQgQXp1cmUgc3Vic2NyaXB0aW9ucyBmb3VuZCB0byBob3N0IHRoZSBhc3NldHMuIFBhc3MgLUFzc2V0QmFzZVVy
bCB0byB1c2UgYW4gZXhpc3RpbmcgZW5kcG9pbnQuJzsgcmV0dXJuIH0NCiAgICAgICAgV3JpdGUtSW5mbyAnU2VsZWN0IHRoZSBzdWJzY3JpcHRpb24gdGhh
dCB3aWxsIGhvc3QgdGhlIE1vbm9rYWkgYXNzZXRzOicNCiAgICAgICAgJHN1YiA9IFNlbGVjdC1Gcm9tTGlzdCAkc3VicyB7IHBhcmFtKCRzKSAiJCgkcy5O
YW1lKSAgWyQoJHMuSWQpXSIgfSAnU3Vic2NyaXB0aW9uICMnDQogICAgICAgIFNldC1BekNvbnRleHQgLVN1YnNjcmlwdGlvbiAkc3ViLklkIHwgT3V0LU51
bGwNCiAgICAgICAgV3JpdGUtT2sgIkhvc3RpbmcgaW4gc3Vic2NyaXB0aW9uICQoKEdldC1BekNvbnRleHQpLlN1YnNjcmlwdGlvbi5OYW1lKSINCiAgICB9
DQp9DQoNCiMgLS0tLS0gQ2hvb3NlIHRhcmdldCBCMkMgdGVuYW50IC0tLS0tDQpXcml0ZS1TZWN0aW9uICdUYXJnZXQgQjJDIHRlbmFudCcNCiRiMmNUZW5h
bnRJZCA9ICRUZW5hbnRJZA0KaWYgKC1ub3QgJGIyY1RlbmFudElkIC1hbmQgJFRlbmFudERvbWFpbikgew0KICAgIHRyeSB7DQogICAgICAgICRvaWRjID0g
SW52b2tlLVJlc3RNZXRob2QgImh0dHBzOi8vbG9naW4ubWljcm9zb2Z0b25saW5lLmNvbS8kVGVuYW50RG9tYWluL3YyLjAvLndlbGwta25vd24vb3Blbmlk
LWNvbmZpZ3VyYXRpb24iDQogICAgICAgIGlmICgkb2lkYy5pc3N1ZXIgLW1hdGNoICcvKFswLTlhLWYtXXszNn0pLycpIHsgJGIyY1RlbmFudElkID0gJE1h
dGNoZXNbMV0gfQ0KICAgIH0gY2F0Y2ggeyBEYmcgImRvbWFpbiByZXNvbHZlOiAkKCRfLkV4Y2VwdGlvbi5NZXNzYWdlKSIgfQ0KfQ0KaWYgKC1ub3QgJGIy
Y1RlbmFudElkKSB7DQogICAgaWYgKCRVc2VDdXJyZW50Q29udGV4dCkgeyBXcml0ZS1FcnIyICdObyB0YXJnZXQgQjJDIHRlbmFudCB3YXMgcHJvdmlkZWQu
IFBpY2sgb25lIGluIHRoZSBhcHAgYW5kIHJldHJ5Lic7IHJldHVybiB9DQogICAgJHRlbmFudHMgPSBHZXQtQXpUZW5hbnQNCiAgICBXcml0ZS1JbmZvICdT
ZWxlY3QgdGhlIHRhcmdldCBCMkMgdGVuYW50OicNCiAgICAkdCA9IFNlbGVjdC1Gcm9tTGlzdCAkdGVuYW50cyB7IHBhcmFtKCR4KSAiJCgkeC5OYW1lKSAg
WyQoJHguVGVuYW50SWQpXSAgJChAKCR4LkRvbWFpbnMpIC1qb2luICcsICcpIiB9ICdUZW5hbnQgIycNCiAgICAkYjJjVGVuYW50SWQgPSAkdC5UZW5hbnRJ
ZA0KfQ0KV3JpdGUtT2sgIlRhcmdldCB0ZW5hbnQ6ICRiMmNUZW5hbnRJZCINCg0KIyAtLS0tLSBCcmlkZ2UgdG8gR3JhcGggZm9yIHRoZSBCMkMgdGVuYW50
IC0tLS0tDQojIFR3byBkaWZmZXJlbnQgdG9rZW5zIGFyZSBuZWVkZWQ6IGFuIEFSTSB0b2tlbiAoZm9yIHN0b3JhZ2Uvc3Vic2NyaXB0aW9uIC0gYWxyZWFk
eQ0KIyB3b3JraW5nKSBhbmQgYSBNaWNyb3NvZnQgR1JBUEggdG9rZW4gZm9yIHRoZSBCMkMgdGVuYW50IChmb3IgYnJhbmRpbmcvcG9saWNpZXMpLg0KIyBU
aGUgR3JhcGggdG9rZW4gb2Z0ZW4gY2FuJ3QgYmUgb2J0YWluZWQgU0lMRU5UTFkgYmVjYXVzZSB0aGUgQjJDIHRlbmFudCBlbmZvcmNlcw0KIyBNRkEvQ29u
ZGl0aW9uYWwgQWNjZXNzLCBzbyB3ZToNCiMgICAxKSB0cnkgdGhlIHNpbGVudCBicmlkZ2UgYSBmZXcgdGltZXMgKGNvdmVycyB0cmFuc2llbnQgY2FjaGUg
d2FybXVwKSwgdGhlbg0KIyAgIDIpIGlmIGludGVyYWN0aW9uIGlzIHJlcXVpcmVkLCBkbyBPTkUgaW50ZXJhY3RpdmUgZGV2aWNlLWNvZGUgc2lnbi1pbiBz
Y29wZWQgdG8NCiMgICAgICB0aGlzIHRlbmFudCArIEdyYXBoIChwcmVzZXJ2aW5nIHRoZSBob3N0aW5nIGNvbnRleHQpLCB0aGVuIGJyaWRnZSBzaWxlbnRs
eS4NCiRicmlkZ2VkID0gJGZhbHNlDQpmb3IgKCRiPTE7ICRiIC1sZSA0IC1hbmQgLW5vdCAkYnJpZGdlZDsgJGIrKykgew0KICAgIGlmIChCcmlkZ2UtR3Jh
cGggJGIyY1RlbmFudElkKSB7ICRicmlkZ2VkID0gJHRydWU7IGJyZWFrIH0NCiAgICBXcml0ZS1JbmZvICJDb25uZWN0aW5nIHRvIE1pY3Jvc29mdCBHcmFw
aCBmb3IgdGhlIHRlbmFudCAoYXR0ZW1wdCAkYi80KS4uLiINCiAgICBQdW1wLVNsZWVwIDYNCn0NCmlmICgtbm90ICRicmlkZ2VkIC1hbmQgLW5vdCAkVXNl
Q3VycmVudENvbnRleHQgLWFuZCAoJHNjcmlwdDpCcmlkZ2VMYXN0RXJyb3IgLW1hdGNoICdpbnRlcmFjdGlvbnxNRkF8Y29uZGl0aW9uYWwgYWNjZXNzfEFB
RFNUU3xNaWNyb3NvZnRHcmFwaEVuZHBvaW50UmVzb3VyY2VJZCcpKSB7DQogICAgV3JpdGUtV2FybjIgJ1RoaXMgQjJDIHRlbmFudCBuZWVkcyBhbiBpbnRl
cmFjdGl2ZSBzaWduLWluIGZvciBNaWNyb3NvZnQgR3JhcGggKE1GQSAvIENvbmRpdGlvbmFsIEFjY2VzcykuJw0KICAgIFdyaXRlLUluZm8gICdBIGRldmlj
ZSBjb2RlIHdpbGwgYXBwZWFyIGJlbG93IC0gY29tcGxldGUgaXQgdG8gZ3JhbnQgR3JhcGggYWNjZXNzIHRvIHRoaXMgdGVuYW50LicNCiAgICAjIFByZXNl
cnZlIHRoZSBjdXJyZW50IGhvc3RpbmcgY29udGV4dCAoaG9tZSB0ZW5hbnQgKyBzdWJzY3JpcHRpb24pIHNvIHN0b3JhZ2UNCiAgICAjIGFuZCBBUk0ga2Vl
cCB3b3JraW5nIGFmdGVyIHdlIGF1dGhlbnRpY2F0ZSBpbnRvIHRoZSBCMkMgdGVuYW50Lg0KICAgICRob21lVGVuYW50ID0gJG51bGw7ICRob21lU3ViID0g
JG51bGwNCiAgICB0cnkgeyAkaGMgPSBHZXQtQXpDb250ZXh0OyAkaG9tZVRlbmFudCA9ICRoYy5UZW5hbnQuSWQ7ICRob21lU3ViID0gJGhjLlN1YnNjcmlw
dGlvbi5JZCB9IGNhdGNoIHt9DQogICAgdHJ5IHsNCiAgICAgICAgQ29ubmVjdC1BekFjY291bnQgLVRlbmFudElkICRiMmNUZW5hbnRJZCAtQXV0aFNjb3Bl
IE1pY3Jvc29mdEdyYXBoRW5kcG9pbnRSZXNvdXJjZUlkIC1Vc2VEZXZpY2VBdXRoZW50aWNhdGlvbiAtRXJyb3JBY3Rpb24gU3RvcCB8IE91dC1OdWxsDQog
ICAgICAgIFdyaXRlLU9rICdJbnRlcmFjdGl2ZSBzaWduLWluIHRvIHRoZSBCMkMgdGVuYW50IGNvbXBsZXRlZC4nDQogICAgfSBjYXRjaCB7IFdyaXRlLUVy
cjIgIkludGVyYWN0aXZlIHNpZ24taW4gdG8gdGhlIEIyQyB0ZW5hbnQgZmFpbGVkOiAkKCRfLkV4Y2VwdGlvbi5NZXNzYWdlKSIgfQ0KICAgICMgUmVzdG9y
ZSB0aGUgaG9zdGluZyBjb250ZXh0ICh0aGUgQjJDIGNvbm5lY3QgbWFrZXMgdGhhdCB0ZW5hbnQgYWN0aXZlIGFuZCBpdA0KICAgICMgdXN1YWxseSBoYXMg
bm8gc3Vic2NyaXB0aW9uLCB3aGljaCB3b3VsZCBicmVhayB0aGUgYXNzZXQgaG9zdGluZyBzdGVwKS4NCiAgICBpZiAoJGhvbWVTdWIpIHsNCiAgICAgICAg
dHJ5IHsgU2V0LUF6Q29udGV4dCAtVGVuYW50ICRob21lVGVuYW50IC1TdWJzY3JpcHRpb24gJGhvbWVTdWIgLUVycm9yQWN0aW9uIFN0b3AgfCBPdXQtTnVs
bDsgRGJnICJSZXN0b3JlZCBob3N0aW5nIGNvbnRleHQ6IHRlbmFudD0kaG9tZVRlbmFudCBzdWI9JGhvbWVTdWIiIH0NCiAgICAgICAgY2F0Y2ggeyB0cnkg
eyBTZXQtQXpDb250ZXh0IC1TdWJzY3JpcHRpb24gJGhvbWVTdWIgLUVycm9yQWN0aW9uIFNpbGVudGx5Q29udGludWUgfCBPdXQtTnVsbCB9IGNhdGNoIHt9
IH0NCiAgICB9DQogICAgZm9yICgkYj0xOyAkYiAtbGUgNCAtYW5kIC1ub3QgJGJyaWRnZWQ7ICRiKyspIHsNCiAgICAgICAgaWYgKEJyaWRnZS1HcmFwaCAk
YjJjVGVuYW50SWQpIHsgJGJyaWRnZWQgPSAkdHJ1ZTsgYnJlYWsgfQ0KICAgICAgICBXcml0ZS1JbmZvICJSZS1jb25uZWN0aW5nIHRvIE1pY3Jvc29mdCBH
cmFwaCBmb3IgdGhlIHRlbmFudCAoYXR0ZW1wdCAkYi80KS4uLiINCiAgICAgICAgUHVtcC1TbGVlcCA1DQogICAgfQ0KfQ0KaWYgKC1ub3QgJGJyaWRnZWQp
IHsNCiAgICBXcml0ZS1FcnIyICJDb3VsZCBub3QgYnJpZGdlIGFuIEF6dXJlIHRva2VuIHRvIE1pY3Jvc29mdCBHcmFwaCBmb3IgdGhlIEIyQyB0ZW5hbnQu
ICQoJHNjcmlwdDpCcmlkZ2VMYXN0RXJyb3IpIg0KICAgIGlmICgkVXNlQ3VycmVudENvbnRleHQpIHsNCiAgICAgICAgV3JpdGUtV2FybjIgIlRoaXMgdGVu
YW50IG5lZWRzIGFuIGludGVyYWN0aXZlIEdyYXBoIHNpZ24taW4gKE1GQSAvIENvbmRpdGlvbmFsIEFjY2VzcykgdGhhdCBtdXN0IGJlIGdyYW50ZWQgZnJv
bSB0aGUgYXBwIEJFRk9SRSB0aGVtaW5nLiBSZS1ydW4gdGhlIHRoZW1lIGFjdGlvbjsgdGhlIGFwcCB3aWxsIHByb21wdCBmb3IgYSBvbmUtdGltZSBkZXZp
Y2UgY29kZSBpbiB0aGUgY29uc29sZS4iDQogICAgfSBlbHNlIHsNCiAgICAgICAgV3JpdGUtV2FybjIgIklmIHRoaXMgcGVyc2lzdHMsIGNvbmZpcm0geW91
ciBhY2NvdW50IGlzIGFuIGFkbWluIGluICQoJFRlbmFudERvbWFpbikgYW5kIGNhbiBzYXRpc2Z5IGl0cyBDb25kaXRpb25hbCBBY2Nlc3MuIg0KICAgIH0N
CiAgICByZXR1cm4NCn0NCiRvcmcgPSAoSW52b2tlLUdyYXBoIEdFVCAiJEdyYXBoQmFzZS92MS4wL29yZ2FuaXphdGlvbiIpLnZhbHVlIHwgU2VsZWN0LU9i
amVjdCAtRmlyc3QgMQ0KJG9yZ0lkID0gJG9yZy5pZA0KV3JpdGUtT2sgIkNvbm5lY3RlZCB0byBHcmFwaCBmb3Igb3JnYW5pemF0aW9uICRvcmdJZCINCg0K
IyAtLS0tLSBFbnN1cmUgdGhlIGFwcC1vbmx5IGRlcGxveWVyIHdpdGgganVzdCB0aGUgcm9sZXMgd2UgbmVlZCAtLS0tLQ0KJHJvbGVWYWx1ZXMgPSBAKCkN
CmlmICgtbm90ICRTa2lwQnJhbmRpbmcpICAgICAgeyAkcm9sZVZhbHVlcyArPSAnT3JnYW5pemF0aW9uLlJlYWRXcml0ZS5BbGwnIH0NCmlmICgtbm90ICRT
a2lwQ3VzdG9tUG9saWNpZXMpeyAkcm9sZVZhbHVlcyArPSAnUG9saWN5LlJlYWRXcml0ZS5UcnVzdEZyYW1ld29yaycgfQ0KaWYgKC1ub3QgJFNraXBVc2Vy
Rmxvd3MpICAgICB7ICRyb2xlVmFsdWVzICs9ICdJZGVudGl0eVVzZXJGbG93LlJlYWQuQWxsJyB9DQppZiAoLW5vdCAkcm9sZVZhbHVlcykgeyBXcml0ZS1X
YXJuMiAnQWxsIHBoYXNlcyBza2lwcGVkOyBub3RoaW5nIHRvIGRvLic7IHJldHVybiB9DQokZGVwbG95ZXIgPSBFbnN1cmUtRGVwbG95ZXIgLVRlbmFudElk
ICRiMmNUZW5hbnRJZCAtUm9sZVZhbHVlcyAkcm9sZVZhbHVlcw0KaWYgKC1ub3QgJGRlcGxveWVyKSB7IFdyaXRlLUVycjIgJ0RlcGxveWVyIHNldHVwIGZh
aWxlZDsgY2Fubm90IGNvbnRpbnVlLic7IHJldHVybiB9DQoNCiMgLS0tLS0gSG9zdCBhc3NldHMgKG9yIHJldXNlIHByb3ZpZGVkIGVuZHBvaW50KSAtLS0t
LQ0KJGNvcnNPayA9ICRmYWxzZQ0KaWYgKC1ub3QgJGJhc2VVcmwgLWFuZCAtbm90ICRza2lwSG9zdGluZykgew0KICAgICRob3N0aW5nID0gUHVibGlzaC1B
c3NldHMgLUFzc2V0cyAkYXNzZXRzIC1SZyAkUmVzb3VyY2VHcm91cCAtTG9jICRMb2NhdGlvbiAtQWNjb3VudE5hbWUgJFN0b3JhZ2VBY2NvdW50TmFtZSAt
VGVuYW50U2VlZCAkYjJjVGVuYW50SWQNCiAgICBpZiAoJGhvc3RpbmcpIHsgJGJhc2VVcmwgPSAkaG9zdGluZy5CYXNlOyAkY29yc09rID0gJGhvc3Rpbmcu
Q29ycyB9DQoNCiAgICAjIE9wdGlvbmFsOiByZW1vdmUgbGVmdG92ZXIgYjJjbW9ub2thaTxyYW5kb20+IGFjY291bnRzIGZyb20gZWFybGllciBydW5zIChu
b3cNCiAgICAjIHRoYXQgbmFtaW5nIGlzIGRldGVybWluaXN0aWMsIHRoZXNlIGFyZSBvcnBoYW5zKS4gT3B0LWluLCBsaXN0cyB3aGF0IGl0IHdpbGwNCiAg
ICAjIGRlbGV0ZSBhbmQgYXNrcyBmb3IgY29uZmlybWF0aW9uIGZpcnN0LCBhbmQgbmV2ZXIgdG91Y2hlcyB0aGUgYWNjb3VudCB3ZSBqdXN0DQogICAgIyB1
c2VkIG9yIGFueSBub24tYjJjbW9ub2thaSBhY2NvdW50Lg0KICAgIGlmICgkQ2xlYW51cE9sZFN0b3JhZ2UgLWFuZCAkaG9zdGluZyAtYW5kICRob3N0aW5n
LkFjY291bnQpIHsNCiAgICAgICAgV3JpdGUtU2VjdGlvbiAnQ2xlYW51cCBvbGQgc3RvcmFnZScNCiAgICAgICAgJGtlZXAgPSAkaG9zdGluZy5BY2NvdW50
DQogICAgICAgICRvcnBoYW5zID0gQChHZXQtQXpTdG9yYWdlQWNjb3VudCAtUmVzb3VyY2VHcm91cE5hbWUgJFJlc291cmNlR3JvdXAgLUVycm9yQWN0aW9u
IFNpbGVudGx5Q29udGludWUgfA0KICAgICAgICAgICAgV2hlcmUtT2JqZWN0IHsgJF8uU3RvcmFnZUFjY291bnROYW1lIC1saWtlICdiMmNtb25va2FpKicg
LWFuZCAkXy5TdG9yYWdlQWNjb3VudE5hbWUgLW5lICRrZWVwIH0pDQogICAgICAgIGlmICgtbm90ICRvcnBoYW5zIC1vciAkb3JwaGFucy5Db3VudCAtZXEg
MCkgeyBXcml0ZS1JbmZvICdObyBvcnBoYW5lZCBzdG9yYWdlIGFjY291bnRzIGZvdW5kLicgfQ0KICAgICAgICBlbHNlIHsNCiAgICAgICAgICAgIFdyaXRl
LUluZm8gIktlZXBpbmcgKGluIHVzZSk6ICRrZWVwIg0KICAgICAgICAgICAgV3JpdGUtV2FybjIgIlRoZSBmb2xsb3dpbmcgJCgkb3JwaGFucy5Db3VudCkg
b3JwaGFuZWQgYWNjb3VudChzKSBXT1VMRCBiZSBkZWxldGVkOiINCiAgICAgICAgICAgIGZvcmVhY2ggKCRvIGluICRvcnBoYW5zKSB7IFdyaXRlLUhvc3Qg
KCIgICAgICAgIC0gezB9ICAoezF9KSIgLWYgJG8uU3RvcmFnZUFjY291bnROYW1lLCAkby5Mb2NhdGlvbikgLUZvcmVncm91bmRDb2xvciBZZWxsb3cgfQ0K
ICAgICAgICAgICAgJHByb2NlZWQgPSAkZmFsc2UNCiAgICAgICAgICAgIGlmICgkRHJ5UnVuQ2xlYW51cCkgeyBXcml0ZS1JbmZvICdbcHJldmlld10gLURy
eVJ1bkNsZWFudXAgc2V0OyBub3RoaW5nIGRlbGV0ZWQuJyB9DQogICAgICAgICAgICBlbHNlIHsNCiAgICAgICAgICAgICAgICAkYW5zID0gUmVhZC1Ib3N0
ICJUeXBlIERFTEVURSB0byByZW1vdmUgdGhlc2UgJCgkb3JwaGFucy5Db3VudCkgYWNjb3VudChzKSwgb3IgYW55dGhpbmcgZWxzZSB0byBza2lwIg0KICAg
ICAgICAgICAgICAgICRwcm9jZWVkID0gKCRhbnMgLWNlcSAnREVMRVRFJykNCiAgICAgICAgICAgICAgICBpZiAoLW5vdCAkcHJvY2VlZCkgeyBXcml0ZS1J
bmZvICdTa2lwcGVkIGRlbGV0aW9uIChubyBjb25maXJtYXRpb24pLicgfQ0KICAgICAgICAgICAgfQ0KICAgICAgICAgICAgaWYgKCRwcm9jZWVkKSB7DQog
ICAgICAgICAgICAgICAgZm9yZWFjaCAoJG8gaW4gJG9ycGhhbnMpIHsNCiAgICAgICAgICAgICAgICAgICAgdHJ5IHsgUmVtb3ZlLUF6U3RvcmFnZUFjY291
bnQgLVJlc291cmNlR3JvdXBOYW1lICRSZXNvdXJjZUdyb3VwIC1OYW1lICRvLlN0b3JhZ2VBY2NvdW50TmFtZSAtRm9yY2UgLUVycm9yQWN0aW9uIFN0b3A7
IFdyaXRlLU9rICJSZW1vdmVkICQoJG8uU3RvcmFnZUFjY291bnROYW1lKSIgfQ0KICAgICAgICAgICAgICAgICAgICBjYXRjaCB7IFdyaXRlLVdhcm4yICJD
b3VsZCBub3QgcmVtb3ZlICQoJG8uU3RvcmFnZUFjY291bnROYW1lKTogJChHZXQtSHR0cEVycm9yRGV0YWlsICRfKSIgfQ0KICAgICAgICAgICAgICAgIH0N
CiAgICAgICAgICAgIH0NCiAgICAgICAgfQ0KICAgIH0NCn0gZWxzZWlmICgkYmFzZVVybCkgew0KICAgICRiYXNlVXJsID0gJGJhc2VVcmwuVHJpbUVuZCgn
LycpDQogICAgV3JpdGUtSW5mbyAiVXNpbmcgZXhpc3RpbmcgYXNzZXQgZW5kcG9pbnQ6ICRiYXNlVXJsIg0KICAgICMgQmFrZSB0aGUgYWJzb2x1dGUgYmFz
ZSBpbnRvIHRoZSBsb2NhbCBIVE1MIHNvIHRoZSBjb3B5IHlvdSBob3N0IGlzIGNvcnJlY3QuDQogICAgU2V0LUFzc2V0QmFzZUluSHRtbCAtRGlyICRhc3Nl
dHMuRGlyIC1GaWxlcyAkYXNzZXRzLkZpbGVzIC1CYXNlICRiYXNlVXJsDQogICAgV3JpdGUtV2FybjIgIk1ha2Ugc3VyZSB0aGVzZSB0aGVtZWQgZmlsZXMg
YXJlIGhvc3RlZCBhdCAkYmFzZVVybCAocmUtdXBsb2FkIGZyb20gJE91dHB1dERpciBpZiBuZWVkZWQpLiINCiAgICBXcml0ZS1JbmZvICdWZXJpZnlpbmcg
aXQgc2VydmVzIENPUlMgaGVhZGVycy4uLicNCiAgICAkY29yc09rID0gVGVzdC1Db3JzRW5kcG9pbnQgIiRiYXNlVXJsL3VuaWZpZWQuaHRtbCINCiAgICBp
ZiAoJGNvcnNPaykgeyBXcml0ZS1PayAnQ09SUyB2ZXJpZmllZCBvbiB0aGUgcHJvdmlkZWQgZW5kcG9pbnQuJyB9DQogICAgZWxzZSB7IFdyaXRlLVdhcm4y
ICdUaGUgcHJvdmlkZWQgZW5kcG9pbnQgZGlkIG5vdCByZXR1cm4gQ09SUyBoZWFkZXJzOyBCMkMgY3VzdG9tLXBvbGljeSBwYWdlcyBtYXkgbm90IGxvYWQg
ZnJvbSBpdC4nIH0NCn0NCg0KIyAtLS0tLSBBcHBseSB0aGVtZSAtLS0tLQ0KIyBCcmFuZGluZyArIHVzZXIgZmxvd3MgbmVlZCBOTyBleHRlcm5hbCBob3N0
aW5nIChhc3NldHMgZ28gc3RyYWlnaHQgdG8gR3JhcGgpLCBzbw0KIyB0aGV5IGFsd2F5cyBydW4uIEN1c3RvbS1wb2xpY3kgcGFnZSB0aGVtaW5nIHJ1bnMg
b25seSB3aGVuIHdlIGhhdmUgYW4gYXNzZXQNCiMgZW5kcG9pbnQgdGhhdCBhY3R1YWxseSBzZXJ2ZXMgQ09SUyAtIG90aGVyd2lzZSB0aGUgcGFnZXMgd291
bGQgZmFpbCB0byBsb2FkLg0KaWYgKC1ub3QgJFNraXBCcmFuZGluZykgIHsgU2V0LUJyYW5kaW5nIC1PcmdJZCAkb3JnSWQgLUFzc2V0cyAkYXNzZXRzIC1C
YXNlVXJsICRiYXNlVXJsIC1Db21wYW55ICRDb21wYW55TmFtZSB9DQppZiAoLW5vdCAkU2tpcFVzZXJGbG93cykgeyBTZXQtVXNlckZsb3dzIH0NCmlmICgt
bm90ICRTa2lwQ3VzdG9tUG9saWNpZXMpIHsNCiAgICBpZiAoJGJhc2VVcmwgLWFuZCAkY29yc09rKSB7DQogICAgICAgIFNldC1DdXN0b21Qb2xpY2llcyAt
QmFzZVVybCAkYmFzZVVybCAtRXh0SWQgJEV4dGVuc2lvbnNQb2xpY3lJZCAtQmFzZUlkICRCYXNlUG9saWN5SWQgLUJhY2t1cERpciAkYmFja3VwRGlyDQog
ICAgfSBlbHNlIHsNCiAgICAgICAgV3JpdGUtU2VjdGlvbiAnQ3VzdG9tIHBvbGljaWVzJw0KICAgICAgICBXcml0ZS1XYXJuMiAnU2tpcHBlZDogbm8gQ09S
Uy1lbmFibGVkIGFzc2V0IGVuZHBvaW50IGlzIGF2YWlsYWJsZS4nDQogICAgICAgIFdyaXRlLUluZm8gICdDb21wYW55IGJyYW5kaW5nIGFuZCB1c2VyIGZs
b3dzIEFSRSB0aGVtZWQuIFRvIGFsc28gdGhlbWUgY3VzdG9tIHBvbGljaWVzLCBkbyBvbmUgb2Y6Jw0KICAgICAgICBXcml0ZS1JbmZvICAiICAtIFJlLXJ1
biB3aXRoIC1Bc3NldEJhc2VVcmwgPGh0dHBzLXVybD4gcG9pbnRpbmcgdG8gYSBDT1JTLWVuYWJsZWQgaG9zdCB0aGF0IHNlcnZlcyB0aGUgZmlsZXMgaW4g
JE91dHB1dERpciINCiAgICAgICAgV3JpdGUtSW5mbyAgJyAgLSBIYXZlIGFuIGFkbWluIGFsbG93IGFub255bW91cyBibG9iIGFjY2VzcyBvbiB0aGUgc3Rv
cmFnZSBhY2NvdW50IChvciBsaWZ0IHRoZSBibG9ja2luZyBBenVyZSBQb2xpY3kpLCB0aGVuIHJlLXJ1bicNCiAgICAgICAgV3JpdGUtSW5mbyAgJyAgLSBQ
dXQgQXp1cmUgRnJvbnQgRG9vciAvIENETiBpbiBmcm9udCBvZiB0aGUgc3RhdGljIHdlYnNpdGUgYW5kIHBhc3MgaXRzIFVSTCB2aWEgLUFzc2V0QmFzZVVy
bCcNCiAgICB9DQp9DQoNCiMgLS0tLS0gU3VtbWFyeSAtLS0tLQ0KV3JpdGUtU2VjdGlvbiAnRG9uZScNCldyaXRlLU9rICAgIlRlbmFudCAgICAgICAgIDog
JGIyY1RlbmFudElkIg0KaWYgKCRiYXNlVXJsKSB7IFdyaXRlLU9rICJBc3NldCBlbmRwb2ludCA6ICRiYXNlVXJsICAoQ09SUzogJChpZigkY29yc09rKXsn
dmVyaWZpZWQnfWVsc2V7J25vdCBhdmFpbGFibGUnfSkpIiB9DQpXcml0ZS1PayAgICJBc3NldHMgKGxvY2FsKSA6ICRPdXRwdXREaXIiDQokY3VzdG9tVGhl
bWVkID0gKCgtbm90ICRTa2lwQ3VzdG9tUG9saWNpZXMpIC1hbmQgJGJhc2VVcmwgLWFuZCAkY29yc09rKQ0KJGNwU3RhdGUgPSBpZiAoJFNraXBDdXN0b21Q
b2xpY2llcykgeyAnc2tpcHBlZCAoLVNraXBDdXN0b21Qb2xpY2llcyknIH0gZWxzZWlmICgkY3VzdG9tVGhlbWVkKSB7ICd0aGVtZWQnIH0gZWxzZSB7ICdu
b3QgdGhlbWVkIChubyBDT1JTIGVuZHBvaW50IC0gc2VlIGd1aWRhbmNlIGFib3ZlKScgfQ0KV3JpdGUtT2sgICAiQ3VzdG9tIHBvbGljaWVzOiAkY3BTdGF0
ZSINCmlmICgkY3VzdG9tVGhlbWVkKSB7IFdyaXRlLU9rICJQb2xpY3kgYmFja3VwcyA6ICRiYWNrdXBEaXIiIH0NCldyaXRlLUhvc3QgJycNCldyaXRlLUlu
Zm8gJ1Rlc3QgaXQ6Jw0KV3JpdGUtSW5mbyAnICAtIFVzZXIgZmxvdzogICAgcnVuIGEgZmxvdyBpbiB0aGUgcG9ydGFsIChSdW4gdXNlciBmbG93KSBvciB5
b3VyIGFwcC4nDQppZiAoJGN1c3RvbVRoZW1lZCkgeyBXcml0ZS1JbmZvICcgIC0gQ3VzdG9tIHBvbGljeTogZXhlY3V0ZSB5b3VyIHNpZ24tdXAvc2lnbi1p
biBwb2xpY3kgYWdhaW5zdCBodHRwczovL2p3dC5tcy4nIH0NCldyaXRlLUhvc3QgJycNCldyaXRlLUluZm8gJ1JldmVydDonDQpXcml0ZS1JbmZvICcgIC0g
QnJhbmRpbmc6ICAgICAgcmVtb3ZlL292ZXJ3cml0ZSB0aGUgZGVmYXVsdCBicmFuZGluZyBpbiBFbnRyYSA+IENvbXBhbnkgYnJhbmRpbmcuJw0KV3JpdGUt
SW5mbyAiICAtIEN1c3RvbSBwb2xpY3k6IHJlLXVwbG9hZCB0aGUgYmFja3VwIFhNTCBpbiAkYmFja3VwRGlyLCBvciByZS1ydW4gd2l0aCB0aGUiDQpXcml0
ZS1JbmZvICcgICAgICAgICAgICAgICAgICAgbWFuYWdlZCA8IS0tIE1vbm9rYWlCcmFuZGluZyAtLT4gYmxvY2sgcmVtb3ZlZC4nDQpXcml0ZS1Ib3N0ICcn
DQpXcml0ZS1PayAnTW9ub2thaSBwZXJzb25hbGl6YXRpb24gY29tcGxldGUuJw0KfQ0KY2F0Y2ggew0KICAgICMgQW55IHRlcm1pbmF0aW5nIGVycm9yIGZy
b20gdGhlIHJ1biBsYW5kcyBoZXJlIHdpdGggdGhlIGZ1bGwgSFRUUC9HcmFwaCBkZXRhaWwuDQogICAgV3JpdGUtRXJyb3JEZXRhaWwgJF8gJ0ZhdGFsIGVy
cm9yIC0gcnVuIHN0b3BwZWQnDQogICAgV3JpdGUtSG9zdCAnJw0KICAgIFdyaXRlLUVycjIgJ1RoZSBydW4gc3RvcHBlZCBiZWNhdXNlIG9mIHRoZSBlcnJv
ciBhYm92ZS4gSXQgaXMgc2FmZSB0byByZS1ydW4gKGlkZW1wb3RlbnQpLicNCn0NCmZpbmFsbHkgew0KICAgIFdyaXRlLUhvc3QgJycNCiAgICBXcml0ZS1J
bmZvICJEZWJ1ZyBsb2c6ICRzY3JpcHQ6RGVidWdMb2ciDQogICAgaWYgKCRzY3JpcHQ6U2F3RXJyb3IpIHsgV3JpdGUtV2FybjIgJ09uZSBvciBtb3JlIGVy
cm9ycyBvY2N1cnJlZCBkdXJpbmcgdGhpcyBydW4gLSBzZWUgdGhlIGRldGFpbCBhYm92ZSBhbmQgdGhlIGxvZy4nIH0NCiAgICAjIEtlZXAgdGhlIHdpbmRv
dyBvcGVuIHNvIHRoZSBvdXRwdXQgaXMgbmV2ZXIgbG9zdCBvZmYgYSBjbG9zaW5nIGNvbnNvbGU6DQogICAgIyBhbHdheXMgb24gZXJyb3IsIGFuZCBvbiBz
dWNjZXNzIG9ubHkgd2hlbiAtUGF1c2Ugd2FzIHJlcXVlc3RlZC4gTmV2ZXIgd2hlbg0KICAgICMgdGhlIEdVSSBkcml2ZXMgdXMgKHRoZXJlIGlzIG5vIGNv
bnNvbGUgdG8gcGF1c2UgYW5kIGl0IHdvdWxkIGhhbmcgdGhlIHdvcmtlcikuDQogICAgaWYgKC1ub3QgJFVzZUN1cnJlbnRDb250ZXh0IC1hbmQgW0Vudmly
b25tZW50XTo6VXNlckludGVyYWN0aXZlIC1hbmQgKCRQYXVzZSAtb3IgJHNjcmlwdDpTYXdFcnJvcikpIHsNCiAgICAgICAgdHJ5IHsgUmVhZC1Ib3N0ICdQ
cmVzcyBFbnRlciB0byBjbG9zZScgfCBPdXQtTnVsbCB9IGNhdGNoIHt9DQogICAgfQ0KfQ0KfSAgICMgZW5kIGZ1bmN0aW9uIEludm9rZS1CMkNUaGVtZQ0K
DQojIEF1dG8tcnVuIG9ubHkgd2hlbiBleGVjdXRlZCBkaXJlY3RseSAoLlxTZXQtQjJDLU1vbm9rYWkucHMxIG9yIC1GaWxlKS4gV2hlbiB0aGUNCiMgZGVw
bG95IEdVSSBkb3Qtc291cmNlcyB0aGlzIGZpbGUgYXMgYSBsaWJyYXJ5IGl0IHNldHMgJEIyQ1RoZW1lQXNMaWJyYXJ5IGZpcnN0LA0KIyBzbyBvbmx5IHRo
ZSBmdW5jdGlvbnMvcGFsZXR0ZXMgbG9hZCBhbmQgbm90aGluZyBydW5zIHVudGlsIGl0IGNhbGxzIEludm9rZS1CMkNUaGVtZS4NCmlmICgtbm90ICRCMkNU
aGVtZUFzTGlicmFyeSkgew0KICAgIEludm9rZS1CMkNUaGVtZQ0KfQ0KI2VuZHJlZ2lvbg0K
'@
        $bytes = [Convert]::FromBase64String(($b64 -replace '\s',''))
        $sha = [Security.Cryptography.SHA256]::Create()
        $hash = ([BitConverter]::ToString($sha.ComputeHash($bytes)) -replace '-','').Substring(0,12).ToLower()
        $sha.Dispose()
        $path = Join-Path $env:TEMP ("b2c-theme-engine-$hash.ps1")
        if (-not (Test-Path $path)) { [IO.File]::WriteAllBytes($path, $bytes) }
        return $path
    } catch {
        Dbg "Embedded theme engine extraction failed: $($_.Exception.Message)"
        return $null
    }
}
$script:ThemeEnginePath = Resolve-EmbeddedThemeEngine
Dbg "Theme engine path: $script:ThemeEnginePath"
Dbg 'UI built; showing window.'
try { [void]$form.ShowDialog() }
catch {
    Dbg "ShowDialog error: $($_.Exception.Message)`n$($_.ScriptStackTrace)"
    [System.Windows.Forms.MessageBox]::Show("Error showing the window:`n$($_.Exception.Message)`n`nLog:`n$script:DebugLog",'B2C Deploy — Error','OK','Error') | Out-Null
}
finally { $form.Dispose() }
