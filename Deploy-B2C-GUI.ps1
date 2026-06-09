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
    [switch] $DebugMode = $true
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
Import-Module Az.Accounts,Az.Resources,Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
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
    if ($Work.Create) {
        $target = New-B2CTenant $Work.SubId $Work.Name $Work.Display $Work.Rg $Work.Region $Work.Country $Work.DataLoc $Work.Sku
    } else {
        $target = [pscustomobject]@{ TenantName=$Work.TargetName; TenantId=$Work.TargetTenantId; Domain=$Work.TargetDomain }
    }
    if ($target) { Deploy-Foundation $target $Work.Pack $Work.Bg $Work.Ta; $Work.Ok=$true } else { $Work.Ok=$false }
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
            Spin $false; $btnDeploy.Enabled=$true; $btnSignIn.Enabled=$true
            try { $script:Ps.EndInvoke($script:Async) } catch { Dbg "EndInvoke: $($_.Exception.Message)" }
            try { $script:Ps.Dispose() } catch {}
            try { $script:Rs.Close(); $script:Rs.Dispose() } catch {}
            if ($script:CtxFile -and (Test-Path $script:CtxFile)) { try { Remove-Item $script:CtxFile -Force -ErrorAction SilentlyContinue } catch {} }
            if ($script:Work.Ok) {
                [System.Windows.Forms.MessageBox]::Show('Foundation deployment finished. See the log for details.','Done','OK','Information') | Out-Null
            } else {
                [System.Windows.Forms.MessageBox]::Show('Deployment finished with errors. See the log.','B2C Deploy','OK','Warning') | Out-Null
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

    $btnDeploy.Enabled=$false; $btnSignIn.Enabled=$false; Spin $true

    $homeTenantId = $null
    try { $homeTenantId = (Get-AzContext).Tenant.Id } catch {}

    $script:Work = [hashtable]::Synchronized(@{
        Q   = New-Object System.Collections.Concurrent.ConcurrentQueue[object]
        Done=$false; Ok=$false
        Create=[bool]$chkCreate.Checked
        Pack=[string]$cmbPack.SelectedItem; Bg=[bool]$chkBg.Checked; Ta=[bool]$chkTa.Checked
        DeployerAppName=$DeployerAppName; BreakglassPrefix=$BreakglassPrefix; ScriptDir=$script:ScriptDir; DebugMode=[bool]$script:DebugMode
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
        $script:Work.TargetName     = $tt.TenantName
        $script:Work.TargetTenantId = $tt.TenantId
        $script:Work.TargetDomain   = $tt.Domain
    }
    try { Start-DeployWork }
    catch {
        Spin $false; $btnDeploy.Enabled=$true; $btnSignIn.Enabled=$true
        Write-Err2 "Could not start deployment: $($_.Exception.Message)"
    }
})
#endregion

Dbg 'UI built; showing window.'
try { [void]$form.ShowDialog() }
catch {
    Dbg "ShowDialog error: $($_.Exception.Message)`n$($_.ScriptStackTrace)"
    [System.Windows.Forms.MessageBox]::Show("Error showing the window:`n$($_.Exception.Message)`n`nLog:`n$script:DebugLog",'B2C Deploy — Error','OK','Error') | Out-Null
}
finally { $form.Dispose() }
