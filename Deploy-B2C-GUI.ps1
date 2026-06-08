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
    [string] $DeployerAppName           = 'B2C-Policy-Deployer'
)

if ($env:OS -ne 'Windows_NT') { Write-Error 'This GUI runs on Windows only.'; return }
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# ---------- Debug log + startup error trap ----------
$script:DebugLog = Join-Path $env:TEMP 'b2c-gui-debug.log'
try { "==== B2C GUI start $(Get-Date -Format o) ====" | Out-File -FilePath $script:DebugLog -Encoding utf8 } catch {}
function Dbg($m){ try { Add-Content -Path $script:DebugLog -Value ("{0}  {1}" -f (Get-Date -Format HH:mm:ss), $m) } catch {} }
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
#endregion

#region ---------- Build window ----------
$form = New-Object System.Windows.Forms.Form
$form.Text='Azure AD B2C — Deploy'; $form.Size=New-Object System.Drawing.Size(900,800)
$form.StartPosition='CenterScreen'; $form.BackColor=$cBg; $form.Font=$fNorm; $form.ForeColor=$cTxt
$form.FormBorderStyle='FixedDialog'; $form.MaximizeBox=$false

$header = New-Object System.Windows.Forms.Panel
$header.Size=New-Object System.Drawing.Size(900,64); $header.Location=New-Object System.Drawing.Point(0,0); $header.BackColor=$cAccent
$form.Controls.Add($header)
$hTitle = New-Object System.Windows.Forms.Label
$hTitle.Text='Azure AD B2C  —  End-to-End Deployment'; $hTitle.ForeColor=$cCrust
$hTitle.Font=New-Object System.Drawing.Font('Segoe UI',14,[System.Drawing.FontStyle]::Bold); $hTitle.AutoSize=$true
$hTitle.Location=New-Object System.Drawing.Point(20,16); $hTitle.BackColor=[System.Drawing.Color]::Transparent
$header.Controls.Add($hTitle)

# Sign in row
$btnSignIn = New-FlatButton '1.  Sign in to Azure' 20 80 200 34 $cBlue
$form.Controls.Add($btnSignIn)
$lblAccount = New-Label 'Not signed in' 232 88 420
$lblAccount.ForeColor=$cMuted
$form.Controls.Add($lblAccount)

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

# Deploy + progress
$btnDeploy = New-FlatButton '2.  Deploy foundation' 20 376 220 38 $cGreen
$btnDeploy.Enabled=$false
$form.Controls.Add($btnDeploy)
$progress = New-Object System.Windows.Forms.ProgressBar
$progress.Style='Marquee'; $progress.MarqueeAnimationSpeed=0; $progress.Location=New-Object System.Drawing.Point(260,386); $progress.Size=New-Object System.Drawing.Size(612,18)
$form.Controls.Add($progress)

# Log
$log = New-Object System.Windows.Forms.RichTextBox
$log.Location=New-Object System.Drawing.Point(20,424); $log.Size=New-Object System.Drawing.Size(852,286)
$log.ReadOnly=$true; $log.BackColor=$cCrust; $log.ForeColor=$cTxt; $log.Font=$fMono
$log.BorderStyle='None'
$form.Controls.Add($log)

# Credit box (bottom-right)
$credit = New-Object System.Windows.Forms.Panel
$credit.Size=New-Object System.Drawing.Size(548,34); $credit.Location=New-Object System.Drawing.Point(324,720); $credit.BackColor=$cSurf0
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
function Get-SpId($appId){ ((Invoke-Graph GET "$GraphBase/v1.0/servicePrincipals?`$filter=appId eq '$appId'").value | Select-Object -First 1).id }
function New-SpFor($appId){ try { return (Invoke-Graph POST "$GraphBase/v1.0/servicePrincipals" @{ appId=$appId }).id } catch { return Get-SpId $appId } }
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
#endregion

#region ---------- Sign-in + populate ----------
$btnSignIn.Add_Click({
    try {
        Spin $true; $btnSignIn.Enabled=$false
        if (-not (Get-AzContext -ErrorAction SilentlyContinue)) {
            Write-Info 'A device code will appear in the PowerShell CONSOLE window behind this app — complete sign-in there.'
            Connect-AzAccount -UseDeviceAuthentication -ErrorAction Stop | Out-Null
        }
        $acct = (Get-AzContext).Account.Id
        $lblAccount.Text = "Signed in: $acct"; $lblAccount.ForeColor=$cGreen
        Write-Ok "Signed in as $acct"

        # Tenants
        $cmbTenant.Items.Clear(); $script:TenantMap=@{}
        $b2c = Get-AzTenant -ErrorAction SilentlyContinue -WarningAction SilentlyContinue | Where-Object { $_.TenantType -eq 'AAD B2C' }
        foreach ($t in $b2c) {
            $ok=$true; try { $null=Get-AzAccessToken -TenantId $t.Id -ErrorAction Stop -WarningAction SilentlyContinue } catch { $ok=$false }
            if ($ok) { $dom=($t.Domains|Select-Object -First 1); $label="$($t.Name)  ($dom)"; [void]$cmbTenant.Items.Add($label); $script:TenantMap[$label]=@{ TenantName=$t.Name; TenantId=$t.Id; Domain=$dom } }
        }
        if ($cmbTenant.Items.Count -gt 0) { $cmbTenant.SelectedIndex=0; $cmbTenant.Enabled=-not $chkCreate.Checked }
        Write-Ok "Found $($cmbTenant.Items.Count) usable B2C tenant(s)."

        # Subscriptions (for create path)
        $cmbSub.Items.Clear(); $script:SubMap=@{}
        foreach ($s in (Get-AzSubscription -ErrorAction SilentlyContinue -WarningAction SilentlyContinue | Sort-Object Name)) {
            $label="$($s.Name)  ($($s.Id))"; [void]$cmbSub.Items.Add($label); $script:SubMap[$label]=$s.Id
        }
        if ($cmbSub.Items.Count -gt 0) { $cmbSub.SelectedIndex=0 }
        $btnDeploy.Enabled=$true
        Spin $false
    } catch { Spin $false; Write-Err2 "Sign-in failed: $($_.Exception.Message)" }
    finally { $btnSignIn.Enabled=$true }
})

$chkCreate.Add_CheckedChanged({
    $cmbTenant.Enabled = -not $chkCreate.Checked
    foreach($c in $pnlNew.Controls){ if($c -is [System.Windows.Forms.TextBox] -or $c -is [System.Windows.Forms.ComboBox]){ $c.Enabled=$chkCreate.Checked } }
})
#endregion

#region ---------- Create tenant ----------
function New-B2CTenantFromGui {
    if ($cmbSub.SelectedItem -eq $null) { Write-Err2 'Pick a subscription.'; return $null }
    $name = $txtName.Text.Trim()
    if ($name -notmatch '^[a-zA-Z0-9]{1,60}$') { Write-Err2 'Tenant name must be 1-60 letters/digits.'; return $null }
    $subId=$script:SubMap[$cmbSub.SelectedItem]; $display=$txtDisplay.Text.Trim(); if(-not $display){$display=$name}
    $rg=$txtRg.Text.Trim(); $region=$txtRegion.Text.Trim(); $country=$txtCountry.Text.Trim()
    $dataLoc=$cmbData.SelectedItem; $sku=$cmbSku.SelectedItem; $fullName="$name.onmicrosoft.com"; $apiVersion='2021-04-01'
    Write-Section "Creating tenant $fullName"
    Set-AzContext -Subscription $subId -ErrorAction Stop | Out-Null
    $prov = Get-AzResourceProvider -ProviderNamespace Microsoft.AzureActiveDirectory -ErrorAction SilentlyContinue
    if (-not $prov -or $prov[0].RegistrationState -ne 'Registered') {
        Write-Info 'Registering provider...'
        Register-AzResourceProvider -ProviderNamespace Microsoft.AzureActiveDirectory | Out-Null
        $st=$null
        for ($r=1; $r -le 30; $r++) {
            Pump-Sleep 8
            $st=(Get-AzResourceProvider -ProviderNamespace Microsoft.AzureActiveDirectory)[0].RegistrationState
            if ($st -eq 'Registered') { break }
            Write-Info "Provider registration state: $st ($r/30)..."
        }
        if ($st -ne 'Registered') { Write-Err2 "Provider Microsoft.AzureActiveDirectory did not reach 'Registered' (last state: $st). Try again shortly."; return $null }
    }
    if (-not (Get-AzResourceGroup -Name $rg -ErrorAction SilentlyContinue)) { New-AzResourceGroup -Name $rg -Location $region | Out-Null }
    $path = "/subscriptions/$subId/resourceGroups/$rg/providers/Microsoft.AzureActiveDirectory/b2cDirectories/$fullName`?api-version=$apiVersion"
    $body = @{ location=$dataLoc; sku=@{name=$sku;tier='A0'}; properties=@{ createTenantProperties=@{ displayName=$display; countryCode=$country } } } | ConvertTo-Json -Depth 10
    Write-Info "Submitting creation request..."
    $resp = Invoke-AzRestMethod -Method PUT -Path $path -Payload $body
    if ($resp.StatusCode -notin 200,201,202) { Write-Err2 "Create failed (HTTP $($resp.StatusCode)): $($resp.Content)"; return $null }
    $newId=$null
    for ($k=1;$k -le 15;$k++){ try { $g=Invoke-AzRestMethod -Method GET -Path $path; if($g.StatusCode -in 200,201){ $newId=($g.Content|ConvertFrom-Json).properties.tenantId; if($newId){break} } } catch {}; Write-Info "Provisioning... (check $k)"; Pump-Sleep 10 }
    if (-not $newId) { Write-Err2 'Created but could not read tenantId; re-open and pick it from the list.'; return $null }
    Write-Ok "Tenant created: $fullName (tenantId $newId)"
    return [pscustomobject]@{ TenantName=$display; TenantId=$newId; Domain=$fullName }
}
#endregion

#region ---------- Deploy ----------
function Deploy-Foundation($target,$starterPack,$includeBg,$includeTa){
    $tenantDomain=$target.Domain; $tenantShort=($tenantDomain -replace '\.onmicrosoft\.com$',''); $tenantId=$target.TenantId
    Write-Section "Connecting to $tenantDomain via Microsoft Graph"
    $ok=$false
    for ($b=1;$b -le 6 -and -not $ok;$b++){ Write-Info "Bridging Azure sign-in into Graph (attempt $b/6)..."; if (Bridge-Graph $tenantId) { $ok=$true; Write-Ok 'Connected to Graph.' } else { Pump-Sleep 15 } }
    if (-not $ok) { Write-Err2 'Could not connect to Graph for the tenant.'; return }

    $graphAppId='00000003-0000-0000-c000-000000000000'; $graphOpenId='37f7f235-527c-4136-accd-4a02d197296e'; $graphOfflineAccess='7427e0e9-2fba-42fe-b0c0-848c9e6a8182'

    Write-Section 'Waiting for the tenant to accept Graph admin operations'
    $ready=$false
    for ($g=1;$g -le 30;$g++){ try { Invoke-Graph GET "$GraphBase/v1.0/applications?`$top=1" | Out-Null; $ready=$true; break } catch { Write-Info "Directory still provisioning ($g/30); waiting 20s..."; Pump-Sleep 20; Bridge-Graph $tenantId | Out-Null } }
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
    $iefSpId=New-SpFor $iefAppId; Write-Ok "IdentityExperienceFramework ready ($iefAppId)"
    $proxyApp = Get-OrCreateApp 'ProxyIdentityExperienceFramework' @{ displayName='ProxyIdentityExperienceFramework'; signInAudience='AzureADMyOrg'; isFallbackPublicClient=$true
        publicClient=@{ redirectUris=@('myapp://auth') }
        requiredResourceAccess=@(@{ resourceAppId=$iefAppId; resourceAccess=@(@{id=$iefScopeId;type='Scope'}) }, @{ resourceAppId=$graphAppId; resourceAccess=@(@{id=$graphOpenId;type='Scope'},@{id=$graphOfflineAccess;type='Scope'}) }) }
    $proxyAppId=$proxyApp.appId; $proxySpId=New-SpFor $proxyAppId; Write-Ok "ProxyIdentityExperienceFramework ready ($proxyAppId)"
    $graphSpId=Get-SpId $graphAppId
    foreach ($g in @(@($proxySpId,$iefSpId,'user_impersonation'),@($proxySpId,$graphSpId,'openid offline_access'),@($iefSpId,$graphSpId,'openid offline_access'))) {
        try { Invoke-Graph POST "$GraphBase/v1.0/oauth2PermissionGrants" @{ clientId=$g[0]; consentType='AllPrincipals'; resourceId=$g[1]; scope=$g[2] } | Out-Null } catch { Dbg "oauth2PermissionGrant ($($g[2])) skipped: $($_.Exception.Message)" }
    }
    Write-Ok 'Delegated admin consent ensured.'

    # 3b deployer
    Write-Section 'App-only deployer'
    $graphSp = (Invoke-Graph GET "$GraphBase/v1.0/servicePrincipals?`$filter=appId eq '$graphAppId'").value | Select-Object -First 1
    $roleKeyset = ($graphSp.appRoles | Where-Object { $_.value -eq 'TrustFrameworkKeySet.ReadWrite.All' -and $_.allowedMemberTypes -contains 'Application' }).id
    $rolePolicy = ($graphSp.appRoles | Where-Object { $_.value -eq 'Policy.ReadWrite.TrustFramework' -and $_.allowedMemberTypes -contains 'Application' }).id
    $deployer = Get-OrCreateApp $DeployerAppName @{ displayName=$DeployerAppName; signInAudience='AzureADMyOrg'; requiredResourceAccess=@(@{ resourceAppId=$graphAppId; resourceAccess=@(@{id=$roleKeyset;type='Role'},@{id=$rolePolicy;type='Role'}) }) }
    $deployerAppId=$deployer.appId; $deployerSpId=New-SpFor $deployerAppId
    foreach ($rid in @($roleKeyset,$rolePolicy)) { try { Invoke-Graph POST "$GraphBase/v1.0/servicePrincipals/$deployerSpId/appRoleAssignments" @{ principalId=$deployerSpId; resourceId=$graphSpId; appRoleId=$rid } | Out-Null } catch { Dbg "appRoleAssignment $rid skipped: $($_.Exception.Message)" } }
    $deployerSecret = (Invoke-Graph POST "$GraphBase/v1.0/applications/$($deployer.id)/addPassword" @{ passwordCredential=@{ displayName="deploy-$(Get-Date -Format yyyyMMddHHmmss)" } }).secretText
    Write-Ok "Deployer ready ($deployerAppId)"
    $script:AppToken=$null
    function Get-AppToken2($appId,$secret){ $b=@{client_id=$appId;client_secret=$secret;scope='https://graph.microsoft.com/.default';grant_type='client_credentials'}; for($n=1;$n -le 8;$n++){ try { return (Invoke-RestMethod -Method POST -Uri "https://login.microsoftonline.com/$tenantId/oauth2/v2.0/token" -Body $b -ContentType 'application/x-www-form-urlencoded' -ErrorAction Stop).access_token } catch { Write-Info "Deployer token not ready ($n/8)..."; Pump-Sleep 15 } }; return $null }
    function Invoke-GA($m,$u,$bytes,$ct){ $h=@{Authorization="Bearer $script:AppToken"}; if($bytes){ return Invoke-RestMethod -Method $m -Uri $u -Headers $h -Body $bytes -ContentType $ct -ErrorAction Stop } else { return Invoke-RestMethod -Method $m -Uri $u -Headers $h -ErrorAction Stop } }
    function Invoke-GAjson($m,$u,$obj){ $h=@{Authorization="Bearer $script:AppToken"}; if($obj){ return Invoke-RestMethod -Method $m -Uri $u -Headers $h -Body ($obj|ConvertTo-Json -Depth 20) -ContentType 'application/json' -ErrorAction Stop } else { return Invoke-RestMethod -Method $m -Uri $u -Headers $h -ErrorAction Stop } }
    Write-Info 'Acquiring app-only token...'
    $script:AppToken = Get-AppToken2 $deployerAppId $deployerSecret
    $cOk=$false; for($n=1;$n -le 10;$n++){ try { Invoke-GAjson GET "$GraphBase/beta/trustFramework/keySets" | Out-Null; $cOk=$true; break } catch { Write-Info "Permissions propagating ($n/10)..."; Pump-Sleep 20; $script:AppToken=Get-AppToken2 $deployerAppId $deployerSecret } }
    if ($cOk){ Write-Ok 'App-only token active.' } else { Write-Warn2 'App-only permissions not active yet; keys/policies may fail — deploy again.' }

    # 3c keys
    Write-Section 'Policy keys'
    function Get-KS($id){ try { return Invoke-GAjson GET "$GraphBase/beta/trustFramework/keySets/$id" } catch { return $null } }
    function New-Key($name,$use){ $id="B2C_1A_$name"; $ks=Get-KS $id; if(-not $ks){ try { $ks=Invoke-GAjson POST "$GraphBase/beta/trustFramework/keySets" @{id=$name}; $id=$ks.id } catch {} }; if($ks -and $ks.keys -and @($ks.keys).Count -gt 0){ Write-Info "$id already has a key."; return }; try { Invoke-GAjson POST "$GraphBase/beta/trustFramework/keySets/$id/generateKey" @{use=$use;kty='RSA'} | Out-Null; Write-Ok "Key $id ($use) ready" } catch { Write-Err2 "generateKey ${id}: $($_.Exception.Message)" } }
    function New-Secret($name,$val,$use){ $id="B2C_1A_$name"; $ks=Get-KS $id; if(-not $ks){ try { $ks=Invoke-GAjson POST "$GraphBase/beta/trustFramework/keySets" @{id=$name}; $id=$ks.id } catch {} }; if($ks -and $ks.keys -and @($ks.keys).Count -gt 0){ Write-Info "$id already has a secret."; return }; try { Invoke-GAjson POST "$GraphBase/beta/trustFramework/keySets/$id/uploadSecret" @{use=$use;k=$val} | Out-Null; Write-Ok "Manual secret $id ready" } catch { Write-Err2 "uploadSecret ${id}: $($_.Exception.Message)" } }
    New-Key 'TokenSigningKeyContainer' 'sig'; New-Key 'TokenEncryptionKeyContainer' 'enc'
    if ($starterPack -match 'Social') { New-Secret 'FacebookSecret' 'placeholder_replace_with_real_facebook_app_secret' 'sig' }

    # 3d policies
    Write-Section "SUSI starter pack ($starterPack)"
    $rawBase="https://raw.githubusercontent.com/Azure-Samples/active-directory-b2c-custom-policy-starterpack/master/$starterPack"
    $localPack=if ($script:ScriptDir) { Join-Path $script:ScriptDir "StarterPack\$starterPack" } else { $null }
    $work=Join-Path $env:TEMP "b2c-starterpack-$tenantShort"; New-Item -ItemType Directory -Path $work -Force | Out-Null
    $prevProgress=$ProgressPreference; $ProgressPreference='SilentlyContinue'
    try {
        foreach ($f in 'TrustFrameworkBase.xml','TrustFrameworkLocalization.xml','TrustFrameworkExtensions.xml','SignUpOrSignin.xml','ProfileEdit.xml','PasswordReset.xml') {
            $dest=Join-Path $work $f
            $got=$false
            try { Invoke-WebRequest "$rawBase/$f" -OutFile $dest -UseBasicParsing -ErrorAction Stop; $got=$true }
            catch {
                Dbg "Download failed for ${f}: $($_.Exception.Message)"
                $lf=if ($localPack) { Join-Path $localPack $f } else { $null }
                if ($lf -and (Test-Path $lf)) { Copy-Item $lf $dest -Force; $got=$true; Write-Warn2 "Download failed for $f; using bundled copy." }
            }
            if (-not $got) {
                if ($f -eq 'TrustFrameworkBase.xml' -or $f -eq 'TrustFrameworkExtensions.xml') { Write-Err2 "Critical policy file $f could not be downloaded or found locally; aborting policy upload."; return }
                Write-Warn2 "Skipping optional policy file $f."; continue
            }
            $xml=(Get-Content $dest -Raw) -replace 'yourtenant\.onmicrosoft\.com',$tenantDomain -replace 'IdentityExperienceFrameworkAppId',$iefAppId -replace 'ProxyIdentityExperienceFrameworkAppId',$proxyAppId
            $xml=$xml.TrimStart([char]0xFEFF,[char]0xFFFE); $lt=$xml.IndexOf('<?xml'); if($lt -lt 0){$lt=$xml.IndexOf('<')}; if($lt -gt 0){$xml=$xml.Substring($lt)}
            if ($xml -match 'PolicyId="([^"]+)"') {
                $polId=$Matches[1]; $uri="$GraphBase/beta/trustFramework/policies/$polId/"+'$value'; $bytes=(New-Object System.Text.UTF8Encoding($false)).GetBytes($xml)
                try { Invoke-GA PUT $uri $bytes 'application/xml' | Out-Null; Write-Ok "Uploaded $polId" } catch { Write-Err2 "Upload ${polId}: $($_.Exception.Message)" }
            }
        }
    } finally { $ProgressPreference=$prevProgress }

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
    [System.Windows.Forms.MessageBox]::Show("Foundation deployed to $tenantDomain.`n`nTest B2C_1A_signup_signin with the B2C-Test-WebApp (jwt.ms) in the portal.",'Done','OK','Information') | Out-Null
}

$btnDeploy.Add_Click({
    $btnDeploy.Enabled=$false; $btnSignIn.Enabled=$false; Spin $true
    try {
        $target=$null
        if ($chkCreate.Checked) { $target = New-B2CTenantFromGui }
        elseif ($cmbTenant.SelectedItem) { $target = [pscustomobject]$script:TenantMap[$cmbTenant.SelectedItem] }
        else { Write-Err2 'Select a tenant or check "Create a NEW tenant".' }
        if ($target) { Deploy-Foundation $target $cmbPack.SelectedItem $chkBg.Checked $chkTa.Checked }
    } catch { Write-Err2 "Failed: $($_.Exception.Message)" }
    finally { Spin $false; $btnDeploy.Enabled=$true; $btnSignIn.Enabled=$true }
})
#endregion

Dbg 'UI built; showing window.'
try { [void]$form.ShowDialog() }
catch {
    Dbg "ShowDialog error: $($_.Exception.Message)`n$($_.ScriptStackTrace)"
    [System.Windows.Forms.MessageBox]::Show("Error showing the window:`n$($_.Exception.Message)`n`nLog:`n$script:DebugLog",'B2C Deploy — Error','OK','Error') | Out-Null
}
finally { $form.Dispose() }
