#Requires -Version 5.1
<#
.SYNOPSIS
    M365 God-Tier Admin Tool v4.1 - Storage + Security + File Management + Tenant Admin + Teams
.DESCRIPTION
    Run in WINDOWS POWERSHELL 5.1 (SharePoint Online module does not run in PS7).
    v4.1: complete single file (v3.5 engine + v4.0 additions).
    - SCAN ALL SPO SITES fixed: all users are read from Entra ID in bulk, so Status / Display Name no longer
      stay "Unknown" for hours (old code made one throttled Graph batch per 20 users).
    - Tab 4 Tenant Power Admin (licenses, shared mailbox, litigation hold), Tab 5 Teams Guardian (archive / delete),
      Tab 6 Storage Sync (moved from tab 4). Exchange Online connection added.
#>

if ($PSVersionTable.PSEdition -eq 'Core') {
    Write-Host 'Run this script in Windows PowerShell 5.1, not PowerShell 7.' -ForegroundColor Red
    Read-Host 'Press Enter to exit'
    exit 1
}
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

# ======================================================================================
# 0. GLOBAL STATE
# ======================================================================================
$script:LogDir   = 'C:\temp'
$script:LogFile  = Join-Path $script:LogDir 'M365_SuperHero.log'
if (-not (Test-Path $script:LogDir)) { New-Item -ItemType Directory -Path $script:LogDir -Force | Out-Null }
try { Add-Content -Path $script:LogFile -Value "`r`n=== SESSION STARTED: $(Get-Date) ===" -ErrorAction Stop } catch {}

$script:ConnectedGraph   = $false
$script:ConnectedSPO     = $false
$script:ConnectedPurview = $false
$script:ConnectedExchange= $false
$script:AdminUpn         = ''
$script:IsProcessing     = $false
$script:Cancel           = $false
$script:ExclLimit        = 100
$script:TotalFreed       = [double]0
$script:Results          = New-Object System.Collections.ArrayList
$script:DefaultPolicy    = ''
$script:DefaultPurview   = 'Example@YourDomain.com'
$script:HasExcel         = $false

$script:Version      = '4.2.0'
$script:SecureScore  = $null
$script:SourceStatus = [ordered]@{}
$script:ReadScopes   = @(
    'SecurityAlert.Read.All','SecurityIncident.Read.All','SecurityEvents.Read.All',
    'IdentityRiskyUser.Read.All','IdentityRiskEvent.Read.All','IdentityRiskyServicePrincipal.Read.All',
    'Policy.Read.All','RoleManagement.Read.Directory','AuditLog.Read.All','Reports.Read.All',
    'Application.Read.All','User.Read.All','Directory.Read.All','Files.Read.All',
    'Organization.Read.All','LicenseAssignment.ReadWrite.All','MailboxSettings.ReadWrite',
    'TeamSettings.ReadWrite.All','Group.ReadWrite.All'
)
$script:ScopeRevoke  = 'User.RevokeSessions.All'
$script:ScopeUserRW  = 'User.ReadWrite.All'
$script:ScopeRiskyRW = 'IdentityRiskyUser.ReadWrite.All'
$script:ScopeFilesRW = 'Files.ReadWrite.All'
$script:ScopePwd     = 'User-PasswordProfile.ReadWrite.All'
$script:ScopeMfa     = 'UserAuthenticationMethod.ReadWrite.All'
$script:LastErr      = $null

$script:ScanFiles        = New-Object System.Collections.ArrayList
$script:DangerExtensions = @(
    '.exe','.msi','.bat','.cmd','.ps1','.vbs','.dll','.sys','.scr','.com',
    '.pif','.jar','.lnk','.reg','.hta','.cpl','.msc','.gadget','.application',
    '.appref-ms','.xbap','.deploy','.manifest','.crx','.xpi','.wsf'
)
$script:ExtInventory     = @()
$script:ProtectedExtensions = @(
    'doc','docx','docm','dot','dotx','xls','xlsx','xlsm','xlsb','csv','ppt','pptx','pptm',
    'pdf','txt','rtf','one','onetoc2','msg','vsd','vsdx','jpg','jpeg','png','gif','mp4','zip'
)

# ======================================================================================
# 1. MODULES
# ======================================================================================
$RequiredModules = @('Microsoft.Graph.Authentication','Microsoft.Online.SharePoint.PowerShell','ExchangeOnlineManagement','ImportExcel')
foreach ($Mod in $RequiredModules) {
    if (-not (Get-Module -ListAvailable -Name $Mod)) {
        Write-Host "Installing $Mod (please wait)..." -ForegroundColor Yellow
        try {
            if (-not (Get-PackageProvider -Name NuGet -ErrorAction SilentlyContinue)) {
                Install-PackageProvider -Name NuGet -Force -Scope CurrentUser | Out-Null
            }
            Install-Module $Mod -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        } catch { Write-Host "Could not install ${Mod}: $($_.Exception.Message)" -ForegroundColor Red }
    }
}
Import-Module Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
Import-Module Microsoft.Online.SharePoint.PowerShell -DisableNameChecking -ErrorAction SilentlyContinue
Import-Module ExchangeOnlineManagement -ErrorAction SilentlyContinue
Import-Module ImportExcel -ErrorAction SilentlyContinue
$script:HasExcel = [bool](Get-Module -Name ImportExcel)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
try {
    Add-Type -TypeDefinition 'using System.Runtime.InteropServices; public class CuDpi { [DllImport("user32.dll")] public static extern bool SetProcessDPIAware(); }' -ErrorAction Stop
    [void][CuDpi]::SetProcessDPIAware()
} catch {}
[System.Windows.Forms.Application]::EnableVisualStyles()

# ======================================================================================
# 2. PALETTE / FONTS
# ======================================================================================
$script:Colors = @{
    Base=[System.Drawing.Color]::FromArgb(30,30,46); Mantle=[System.Drawing.Color]::FromArgb(24,24,37)
    Crust=[System.Drawing.Color]::FromArgb(17,17,27); Text=[System.Drawing.Color]::FromArgb(205,214,244)
    Subtext=[System.Drawing.Color]::FromArgb(166,173,200); Blue=[System.Drawing.Color]::FromArgb(137,180,250)
    Green=[System.Drawing.Color]::FromArgb(166,227,161); Red=[System.Drawing.Color]::FromArgb(243,139,168)
    Yellow=[System.Drawing.Color]::FromArgb(249,226,175); Orange=[System.Drawing.Color]::FromArgb(250,179,135)
    Purple=[System.Drawing.Color]::FromArgb(203,166,247); Surface0=[System.Drawing.Color]::FromArgb(49,50,68)
    Surface1=[System.Drawing.Color]::FromArgb(69,71,90)
}
$C = $script:Colors
$FontMain    = New-Object System.Drawing.Font('Segoe UI', 9.5)
$FontBold    = New-Object System.Drawing.Font('Segoe UI Semibold', 9.5, [System.Drawing.FontStyle]::Bold)
$FontTitle   = New-Object System.Drawing.Font('Segoe UI Semibold', 15, [System.Drawing.FontStyle]::Bold)
$FontConsole = New-Object System.Drawing.Font('Consolas', 9)
$script:FontBoldRef = $FontBold

# ======================================================================================
# 3. HELPERS
# ======================================================================================
function Write-Log {
    param([string]$Msg, [string]$Color = 'Green')
    $Time = Get-Date -Format 'HH:mm:ss'
    try { Add-Content -Path $script:LogFile -Value "[$Time] $Msg" -ErrorAction SilentlyContinue } catch {}
    if ($script:TxtLog -and -not $script:TxtLog.IsDisposed) {
        $cv = $script:Colors[$Color]; if ($null -eq $cv) { $cv = $script:Colors['Text'] }
        $script:TxtLog.SelectionStart = $script:TxtLog.TextLength
        $script:TxtLog.SelectionLength = 0
        $script:TxtLog.SelectionColor = $cv
        $script:TxtLog.AppendText("[$Time] $Msg`r`n")
        $script:TxtLog.ScrollToCaret()
    }
    [System.Windows.Forms.Application]::DoEvents()
}
function Sleep-Ui { param([int]$Seconds) $u=(Get-Date).AddSeconds($Seconds); while((Get-Date) -lt $u){Start-Sleep -Milliseconds 200;[System.Windows.Forms.Application]::DoEvents()} }
function Get-ErrText { param($ErrRec)
    $m = "$($ErrRec.Exception.Message)"
    if ($ErrRec.ErrorDetails -and $ErrRec.ErrorDetails.Message) {
        try { $j = $ErrRec.ErrorDetails.Message | ConvertFrom-Json -ErrorAction Stop; if ($j.error.message) { $m = "$($j.error.code): $($j.error.message)" } } catch {}
    }
    return ($m -replace '\s+', ' ')
}
function Get-GraphErrorInfo {
    param($ErrRec)
    $msg = "$($ErrRec.Exception.Message)"; $body = $null
    if ($ErrRec.ErrorDetails -and $ErrRec.ErrorDetails.Message) { $body = "$($ErrRec.ErrorDetails.Message)" }
    if (-not $body -and $msg -match '(?s)(\{\s*"error".*\})') { $body = $Matches[1] }
    $code = ''; $text = $msg
    if ($body) { try { $j = $body | ConvertFrom-Json -ErrorAction Stop; if ($j.error) { $code = "$($j.error.code)"; $text = "$($j.error.message)" } } catch { $text = $body } }
    $status = 0
    try { if ($ErrRec.Exception.Response -and $ErrRec.Exception.Response.StatusCode) { $status = [int]$ErrRec.Exception.Response.StatusCode } } catch {}
    if ($status -eq 0 -and $msg -match 'HTTP/\d(\.\d)?\s+(\d{3})') { $status = [int]$Matches[2] }
    if ($status -eq 0 -and $msg -match '\b(400|401|403|404|409|429|500|502|503|504)\b') { $status = [int]$Matches[1] }
    if ($status -eq 0 -and $code -match 'Forbidden|Authorization') { $status = 403 }
    return [PSCustomObject]@{ Status = $status; Code = $code; Message = ($text -replace '\s+', ' ') }
}
function Invoke-Graph {
    param([string]$Uri, [string]$Method = 'GET', $Body = $null, [int]$MaxRetry = 4, [string]$OutFile = '')
    $attempt = 0; $script:LastErr = $null
    while ($true) {
        $attempt++
        try {
            $p = @{ Uri = $Uri; Method = $Method; ErrorAction = 'Stop' }
            if ($null -ne $Body) { $p.Body = ($Body | ConvertTo-Json -Depth 10 -Compress); $p.ContentType = 'application/json' }
            if ($OutFile) { $p.OutputFilePath = $OutFile }
            return (Invoke-MgGraphRequest @p)
        } catch {
            $m = Get-ErrText $_; $ei = $null; try { $ei = Get-GraphErrorInfo $_ } catch {}
            $script:LastErr = $ei; $st = 0; if ($ei) { $st = [int]$ei.Status }
            if ($attempt -le $MaxRetry -and (($st -in 429,502,503,504) -or $m -match '(?i)too many requests|throttl|service unavailable|bad gateway|gateway time')) {
                $w = [math]::Min(30, [math]::Pow(2, $attempt))
                Write-Log "Graph throttled - retrying in ${w}s..." 'Yellow'; Sleep-Ui $w; continue
            }
            throw $m
        }
    }
}
function Get-GraphPaged {
    param([Parameter(Mandatory)][string]$Uri, [string]$Label = '', [int]$MaxPages = 200)
    $out = New-Object System.Collections.ArrayList
    $next = $Uri; $page = 0
    while ($next -and $page -lt $MaxPages) {
        $page++; if ($script:Cancel) { break }
        try { $r = Invoke-Graph -Uri $next }
        catch { $ei = $null; try { $ei = Get-GraphErrorInfo $_ } catch {}; if ($ei) { $script:LastErr = $ei }; throw }
        if ($null -ne $r -and (($r -is [System.Collections.IDictionary] -and ([System.Collections.IDictionary]$r).Contains('value')) -or $r.PSObject.Properties['value'])) {
            foreach ($v in @($r.value)) { [void]$out.Add($v) }
            $next = $r.'@odata.nextLink'
        } else { if ($null -ne $r) { [void]$out.Add($r) }; $next = $null }
        if ($Label) { Write-Log "  $Label page $page ($($out.Count) items)" 'Subtext' }
        [System.Windows.Forms.Application]::DoEvents()
    }
    return $out
}
function Invoke-GraphBatch {
    param([object[]]$Requests)
    $results = @{}; $pending = @($Requests); $round = 0
    while ($pending.Count -gt 0 -and $round -lt 5) {
        $round++
        $resp = Invoke-Graph -Method POST -Uri 'https://graph.microsoft.com/v1.0/$batch' -Body @{ requests = $pending }
        $retry = @(); $wait = 0
        foreach ($r in @($resp.responses)) {
            $st = [int]$r.status
            if ($st -eq 429 -or $st -eq 503 -or $st -eq 504) {
                $req = $pending | Where-Object { $_.id -eq $r.id } | Select-Object -First 1
                if ($req) { $retry += $req }
                $ra = 0
                if ($r.headers -and $r.headers['Retry-After']) { [void][int]::TryParse("$($r.headers['Retry-After'])", [ref]$ra) }
                if ($ra -gt $wait) { $wait = $ra }
            } else { $results[$r.id] = $r }
        }
        $pending = $retry
        if ($pending.Count -gt 0) { Sleep-Ui ([math]::Min(30, [math]::Max(2, $wait))) }
    }
    foreach ($req in $pending) { $results[$req.id] = @{ id = $req.id; status = 429; body = $null } }
    return $results
}
function Request-GraphScope {
    param([string[]]$Extra)
    $Extra = @($Extra | Where-Object { $_ })
    $ctx = $null; try { $ctx = Get-MgContext } catch {}
    if ($ctx -and $ctx.Scopes) {
        $missing = @($Extra | Where-Object { @($ctx.Scopes) -notcontains $_ })
        if ($missing.Count -eq 0) { return }
    }
    $scopes = @($script:ReadScopes) + @($Extra)
    if ($ctx -and $ctx.Scopes) { $scopes += @($ctx.Scopes | Where-Object { $_ -match '\.' }) }
    $scopes = @($scopes | Where-Object { $_ } | Sort-Object -Unique)
    Write-Log "Requesting Graph permission(s) $($Extra -join ', ') (keeping existing scopes)..." 'Yellow'
    Connect-MgGraph -Scopes $scopes -NoWelcome -ErrorAction Stop | Out-Null
}
function ConvertTo-RootUrl {
    param([string]$WebUrl)
    if ($WebUrl -match '^(https://[^/]+/personal/[^/]+)') { return $Matches[1] }
    return ($WebUrl -replace '/Documents$', '').TrimEnd('/')
}
function Show-Confirm {
    param([string]$Title, [string]$WhatItDoes, [string]$Warning = '', [string]$ConfirmColor = 'Blue')
    $pref = $null
    if ($script:Prefs.ContainsKey($Title)) {
        $pref = $script:Prefs[$Title]; $WhatItDoes = $pref.What
        if ($pref.Warning) { $Warning = $pref.Warning }
        $ConfirmColor = $pref.Color
    }
    $f = New-Object System.Windows.Forms.Form
    $f.Text = "Confirm: $Title"; $f.Size = New-Object System.Drawing.Size(550, 320); $f.StartPosition = 'CenterParent'
    $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.BackColor = $script:Colors.Base; $f.ForeColor = $script:Colors.Text
    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = $Title; $lblTitle.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
    $lblTitle.ForeColor = $script:Colors[$ConfirmColor]; $lblTitle.Location = New-Object System.Drawing.Point(15, 15); $lblTitle.AutoSize = $true
    $f.Controls.Add($lblTitle)
    $lblDesc = New-Object System.Windows.Forms.Label
    $lblDesc.Text = "ACTION:`n$WhatItDoes"; $lblDesc.Location = New-Object System.Drawing.Point(15, 50)
    $lblDesc.Size = New-Object System.Drawing.Size(500, 80); $lblDesc.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    $f.Controls.Add($lblDesc)
    if ($Warning) {
        $lblWarn = New-Object System.Windows.Forms.Label
        $lblWarn.Text = "WARNING:`n$Warning"; $lblWarn.ForeColor = $script:Colors.Red
        $lblWarn.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
        $lblWarn.Location = New-Object System.Drawing.Point(15, 140); $lblWarn.Size = New-Object System.Drawing.Size(500, 80)
        $f.Controls.Add($lblWarn)
    }
    $btnYes = New-Object System.Windows.Forms.Button
    $btnYes.Text = 'YES - Proceed'; $btnYes.Size = New-Object System.Drawing.Size(150, 40); $btnYes.Location = New-Object System.Drawing.Point(200, 220)
    $btnYes.DialogResult = 'Yes'; $btnYes.BackColor = $script:Colors[$ConfirmColor]; $btnYes.ForeColor = $script:Colors.Base
    $btnYes.FlatStyle = 'Flat'; $btnYes.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $btnNo = New-Object System.Windows.Forms.Button
    $btnNo.Text = 'NO - Cancel'; $btnNo.Size = New-Object System.Drawing.Size(150, 40); $btnNo.Location = New-Object System.Drawing.Point(370, 220)
    $btnNo.DialogResult = 'No'; $btnNo.FlatStyle = 'Flat'; $btnNo.Font = New-Object System.Drawing.Font('Segoe UI', 10)
    $f.Controls.Add($btnYes); $f.Controls.Add($btnNo); $f.AcceptButton = $btnYes; $f.CancelButton = $btnNo
    $res = $f.ShowDialog($script:Form); $f.Dispose(); return ($res -eq 'Yes')
}
function Show-Input {
    param([string]$Title, [string]$Message, [string]$Default = '')
    $f = New-Object System.Windows.Forms.Form
    $f.Text = $Title; $f.Size = New-Object System.Drawing.Size(520, 210); $f.StartPosition = 'CenterParent'
    $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.BackColor = $script:Colors.Base; $f.ForeColor = $script:Colors.Text
    $l = New-Object System.Windows.Forms.Label; $l.Text = $Message; $l.Location = New-Object System.Drawing.Point(15, 12); $l.Size = New-Object System.Drawing.Size(480, 80)
    $t = New-Object System.Windows.Forms.TextBox; $t.Location = New-Object System.Drawing.Point(15, 100); $t.Size = New-Object System.Drawing.Size(480, 25)
    $t.BackColor = $script:Colors.Surface0; $t.ForeColor = $script:Colors.Text; $t.Text = $Default
    $ok = New-Object System.Windows.Forms.Button; $ok.Text = 'OK'; $ok.DialogResult = 'OK'; $ok.Location = New-Object System.Drawing.Point(310, 135)
    $ca = New-Object System.Windows.Forms.Button; $ca.Text = 'Cancel'; $ca.DialogResult = 'Cancel'; $ca.Location = New-Object System.Drawing.Point(405, 135)
    $f.Controls.AddRange(@($l, $t, $ok, $ca)); $f.AcceptButton = $ok; $f.CancelButton = $ca
    $res = $f.ShowDialog($script:Form); $txt = $t.Text; $f.Dispose()
    if ($res -eq 'OK') { return $txt } else { return $null }
}
function New-Label {
    param([string]$Text, $Color, $Font = $FontMain)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text; $l.ForeColor = $Color; $l.Font = $Font; $l.AutoSize = $true
    $l.Margin = New-Object System.Windows.Forms.Padding(8, 8, 8, 3); return $l
}
function New-TextBox {
    param([int]$Width, [string]$Text = '')
    $t = New-Object System.Windows.Forms.TextBox
    $t.Width = $Width; $t.Text = $Text; $t.BackColor = $script:Colors.Surface0; $t.ForeColor = $script:Colors.Blue
    $t.BorderStyle = 'FixedSingle'; $t.Margin = New-Object System.Windows.Forms.Padding(2, 6, 8, 3); return $t
}
$script:ToolTip = New-Object System.Windows.Forms.ToolTip
function New-Button {
    param([string]$Text, [int]$W, $Bg, $Fg, [string]$Tip = '')
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text; $b.Size = New-Object System.Drawing.Size(($W + 15), 44)
    $b.BackColor = $Bg; $b.ForeColor = $Fg; $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderSize = 0
    $b.Font = $script:FontBoldRef; $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    $b.Margin = New-Object System.Windows.Forms.Padding(4)
    $b.Tag = @{ BG = $Bg; Hover = $script:Colors.Surface1 }
    $b.Add_MouseEnter({ if ($this.Enabled) { $this.BackColor = $this.Tag.Hover } })
    $b.Add_MouseLeave({ $this.BackColor = $this.Tag.BG })
    if ($Tip) { $script:ToolTip.SetToolTip($b, $Tip) }
    return $b
}

# ======================================================================================
# 3.5 PREFERENCES
# ======================================================================================
$script:Prefs = @{
    'PHL Clean' = @{ What="Deletes files from the Preservation Hold Library of the ticked OneDrives (only items older than the chosen number of days)."; Warning="DATA LOSS WARNING: PHL holds preserved copies. SharePoint refuses deletion where a hold is still active. Untick SIMULATION only after a dry-run."; Color='Red' }
    'Connect' = @{ What="Connects to Microsoft Graph, SharePoint Online, Exchange Online and Purview."; Warning="You will be prompted for credentials."; Color='Blue' }
    'Detect Policies' = @{ What="Scans Purview for all Retention Policies that cover OneDrive."; Warning="Requires an active Purview connection."; Color='Blue' }
    'Scan Usage Report' = @{ What="Downloads the M365 Usage Report via Graph API to find active OneDrives."; Warning="This report misses disabled users."; Color='Purple' }
    'Scan All SPO Sites' = @{ What="Queries the SharePoint Admin Center directly to list every OneDrive site."; Warning="This can take a moment for large tenants."; Color='Orange' }
    'Phase 1: Exclude' = @{ What="Adds the selected OneDrives to the Retention Policy Exclusions."; Warning="Exclusions take up to 24 hours to process."; Color='Orange' }
    'Check Preflight' = @{ What="Verifies if the selected OneDrives are safe to delete."; Warning="This is a read-only check."; Color='Yellow' }
    'Force Sync' = @{ What="Re-verifies the ticked OneDrives are truly gone and refreshes the Graph storage report."; Warning="Read-only. Microsoft report lag can be up to 4 hours."; Color='Yellow' }
    'Safe Purge' = @{ What="Deletes the OneDrive site, moves it to the recycle bin, and permanently purges it."; Warning="DATA LOSS WARNING: This permanently destroys all files in the selected OneDrives."; Color='Red' }
    'Provision' = @{ What="Requests the creation of a new OneDrive site for users who do not have one."; Warning="Microsoft requires the user to be active and have a SharePoint license."; Color='Surface0' }
    'Grant Admin' = @{ What="Makes you a Site Collection Administrator on the selected OneDrives."; Warning="Required if you need to manually access files before purging."; Color='Purple' }
    'Apply Sync Policy' = @{ What="Updates the tenant-wide OneDrive Sync Restrictions to block dangerous file types."; Warning="This affects all users in the organization."; Color='Orange' }
    'Delete Files' = @{ What="Permanently deletes the ticked files from the OneDrives."; Warning="DATA LOSS WARNING: This cannot be undone."; Color='Red' }
}

# ======================================================================================
# 4. MAIN FORM
# ======================================================================================
$script:Form = New-Object System.Windows.Forms.Form
$Form = $script:Form
$Form.Text = 'M365 GOD-TIER ADMIN v4.1'
$Form.Size = New-Object System.Drawing.Size(1500, 940)
$Form.MinimumSize = New-Object System.Drawing.Size(1150, 750)
$Form.StartPosition = 'CenterScreen'
$Form.BackColor = $C.Base; $Form.ForeColor = $C.Text; $Form.Font = $FontMain

$TopPanel = New-Object System.Windows.Forms.Panel
$TopPanel.Dock = 'Top'; $TopPanel.Height = 72; $TopPanel.BackColor = $C.Mantle
$Form.Controls.Add($TopPanel)
$FlowTop = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowTop.Dock = 'Fill'; $FlowTop.WrapContents = $true; $FlowTop.Padding = New-Object System.Windows.Forms.Padding(6, 4, 6, 4)
$FlowTop.BackColor = $C.Mantle; $TopPanel.Controls.Add($FlowTop)

$FlowTop.Controls.Add((New-Label 'M365 GOD-TIER ADMIN v4.1' $C.Blue $FontTitle))
$FlowTop.Controls.Add((New-Label 'SPO admin URL:' $C.Subtext))
$TxtUrl = New-TextBox 300; $FlowTop.Controls.Add($TxtUrl)
$FlowTop.Controls.Add((New-Label 'Purview/EXO UPN:' $C.Subtext))
$TxtPurview = New-TextBox 210 $script:DefaultPurview; $FlowTop.Controls.Add($TxtPurview)
$BtnConnectAll = New-Button 'CONNECT ALL' 120 $C.Blue $C.Base 'Connect to Graph, SharePoint Online, Exchange Online and Purview.'
$BtnDisconnect = New-Button 'DISCONNECT' 110 $C.Surface0 $C.Text 'Disconnect all services.'
$FlowTop.Controls.Add($BtnConnectAll); $FlowTop.Controls.Add($BtnDisconnect)
$LblGraphStatus   = New-Label '[O] Graph'   $C.Red $FontBold
$LblSPOStatus     = New-Label '[O] SPO'     $C.Red $FontBold
$LblEXOStatus     = New-Label '[O] Exchange' $C.Red $FontBold
$LblPurviewStatus = New-Label '[O] Purview' $C.Red $FontBold
$FlowTop.Controls.Add($LblGraphStatus); $FlowTop.Controls.Add($LblSPOStatus); $FlowTop.Controls.Add($LblEXOStatus); $FlowTop.Controls.Add($LblPurviewStatus)

$TabMain = New-Object System.Windows.Forms.TabControl
$TabMain.Dock = 'Fill'; $TabMain.Font = $FontBold; $Form.Controls.Add($TabMain)

$BottomPanel = New-Object System.Windows.Forms.Panel
$BottomPanel.Dock = 'Bottom'; $BottomPanel.Height = 200; $BottomPanel.BackColor = $C.Crust
$Form.Controls.Add($BottomPanel); $TabMain.BringToFront()
$ProgressBar = New-Object System.Windows.Forms.ProgressBar
$ProgressBar.Dock = 'Top'; $ProgressBar.Height = 10; $ProgressBar.Style = 'Continuous'
$BottomPanel.Controls.Add($ProgressBar); $script:ProgressBar = $ProgressBar
$script:TxtLog = New-Object System.Windows.Forms.RichTextBox
$TxtLog = $script:TxtLog
$TxtLog.Dock = 'Fill'; $TxtLog.ReadOnly = $true; $TxtLog.BackColor = $C.Crust; $TxtLog.ForeColor = $C.Green
$TxtLog.Font = $FontConsole; $TxtLog.BorderStyle = 'None'; $BottomPanel.Controls.Add($TxtLog)

# ======================================================================================
# 5. TAB 1 - STORAGE CLEANUP
# ======================================================================================
$TabCleanup = New-Object System.Windows.Forms.TabPage
$TabCleanup.Text = '1. Storage Cleanup'; $TabCleanup.BackColor = $C.Base
$TabMain.TabPages.Add($TabCleanup)

$TblClean = New-Object System.Windows.Forms.TableLayoutPanel
$TblClean.Dock = 'Fill'; $TblClean.ColumnCount = 1; $TblClean.RowCount = 6; $TblClean.BackColor = $C.Base
[void]$TblClean.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
for ($i=0;$i -lt 6;$i++) { [void]$TblClean.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize'))) }
$TblClean.RowStyles[3] = (New-Object System.Windows.Forms.RowStyle('Percent', 100))
$TabCleanup.Controls.Add($TblClean)

$FlowStats = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowStats.Dock = 'Fill'; $FlowStats.AutoSize = $true; $FlowStats.WrapContents = $true
$FlowStats.BackColor = $C.Surface0; $FlowStats.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$LblTotalUsers   = New-Label 'USERS: 0' $C.Text $FontBold
$LblTotalStorage = New-Label 'IDENTIFIED: 0.00 GB' $C.Yellow $FontBold
$LblSelStorage   = New-Label 'SELECTED: 0 / 0.00 GB' $C.Blue $FontBold
$LblFreedStorage = New-Label 'RECLAIMED: 0.00 GB' $C.Green $FontBold
foreach ($ctrl in @($LblTotalUsers, $LblTotalStorage, $LblSelStorage, $LblFreedStorage)) { $FlowStats.Controls.Add($ctrl) }
$TblClean.Controls.Add($FlowStats, 0, 0)

$FlowPolicies = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowPolicies.Dock = 'Fill'; $FlowPolicies.AutoSize = $true; $FlowPolicies.WrapContents = $true
$FlowPolicies.BackColor = $C.Base; $FlowPolicies.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$FlowPolicies.Controls.Add((New-Label 'Retention policies:' $C.Subtext))
$TxtPolicies = New-TextBox 340 $script:DefaultPolicy
$script:ToolTip.SetToolTip($TxtPolicies, 'Every org-wide retention policy that covers OneDrive, separated by semicolons.')
$FlowPolicies.Controls.Add($TxtPolicies)
$BtnDetect = New-Button 'DETECT' 80 $C.Surface0 $C.Text 'Detect all retention policies that apply to OneDrive.'
$FlowPolicies.Controls.Add($BtnDetect)
$TblClean.Controls.Add($FlowPolicies, 0, 1)

$FlowScan = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowScan.Dock = 'Fill'; $FlowScan.AutoSize = $true; $FlowScan.WrapContents = $true
$FlowScan.BackColor = $C.Base; $FlowScan.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$BtnImport = New-Button 'IMPORT CSV/XLSX' 140 $C.Surface0 $C.Text 'Import a list of UPNs and look up their OneDrive + sign-in activity.'
$BtnScanReport = New-Button 'SCAN USAGE REPORT' 170 $C.Purple $C.Base 'List OneDrives from the M365 usage report.'
$BtnScanSPO    = New-Button 'SCAN ALL SPO SITES' 160 $C.Orange $C.Base 'List ALL OneDrive sites from SharePoint Admin.'
$BtnRefresh = New-Button 'REFRESH DETAILS' 150 $C.Blue $C.Base 'Re-read size, last activity, sign-in and status for the ticked rows (or ALL rows if none are ticked).'
$FlowScan.Controls.Add($BtnImport); $FlowScan.Controls.Add($BtnRefresh); $FlowScan.Controls.Add($BtnScanReport); $FlowScan.Controls.Add($BtnScanSPO)
$FlowScan.Controls.Add((New-Label 'Min size GB:' $C.Subtext))
$NumMinGb = New-Object System.Windows.Forms.NumericUpDown
$NumMinGb.Minimum = 0; $NumMinGb.Maximum = 100000; $NumMinGb.DecimalPlaces = 1; $NumMinGb.Value = 5; $NumMinGb.Width = 70
$NumMinGb.Margin = New-Object System.Windows.Forms.Padding(2, 6, 8, 3); $FlowScan.Controls.Add($NumMinGb)
$FlowScan.Controls.Add((New-Label 'Inactive (days >=):' $C.Subtext))
$NumInactive = New-Object System.Windows.Forms.NumericUpDown
$NumInactive.Minimum = 0; $NumInactive.Maximum = 3650; $NumInactive.Value = 180; $NumInactive.Width = 65
$NumInactive.Margin = New-Object System.Windows.Forms.Padding(2, 6, 8, 3); $FlowScan.Controls.Add($NumInactive)
$ChkDisabledOnly = New-Object System.Windows.Forms.CheckBox
$ChkDisabledOnly.Text = 'Disabled accounts only'; $ChkDisabledOnly.AutoSize = $true; $ChkDisabledOnly.ForeColor = $C.Text
$ChkDisabledOnly.Margin = New-Object System.Windows.Forms.Padding(8, 9, 8, 3); $FlowScan.Controls.Add($ChkDisabledOnly)
$ChkSim = New-Object System.Windows.Forms.CheckBox
$ChkSim.Text = 'SIMULATION (dry-run purge)'; $ChkSim.AutoSize = $true; $ChkSim.ForeColor = $C.Yellow; $ChkSim.Checked = $true
$ChkSim.Margin = New-Object System.Windows.Forms.Padding(20, 9, 8, 3)
$script:ToolTip.SetToolTip($ChkSim, 'When ticked, SAFE PURGE only reports what it WOULD do.')
$FlowScan.Controls.Add($ChkSim)
$FlowScan.Controls.Add((New-Label 'PHL older than (days):' $C.Subtext))
$NumPhlDays = New-Object System.Windows.Forms.NumericUpDown
$NumPhlDays.Minimum = 0; $NumPhlDays.Maximum = 3650; $NumPhlDays.Value = 30; $NumPhlDays.Width = 65
$NumPhlDays.Margin = New-Object System.Windows.Forms.Padding(2, 6, 8, 3); $FlowScan.Controls.Add($NumPhlDays)
$script:ToolTip.SetToolTip($NumPhlDays, 'PHL CLEAN only deletes preserved copies older than this many days. 0 = everything.')
$ChkPhlPerm = New-Object System.Windows.Forms.CheckBox
$ChkPhlPerm.Text = 'PHL: delete permanently (skip recycle bin)'; $ChkPhlPerm.AutoSize = $true; $ChkPhlPerm.ForeColor = $C.Text; $ChkPhlPerm.Checked = $true
$ChkPhlPerm.Margin = New-Object System.Windows.Forms.Padding(8, 9, 8, 3)
$script:ToolTip.SetToolTip($ChkPhlPerm, 'Ticked: storage is released immediately. Unticked: items go to the recycle bin and still count against the quota until it is emptied.')
$FlowScan.Controls.Add($ChkPhlPerm)
$TblClean.Controls.Add($FlowScan, 0, 2)

$Grid = New-Object System.Windows.Forms.DataGridView
$Grid.Dock = 'Fill'; $Grid.BackgroundColor = $C.Base; $Grid.GridColor = $C.Surface0; $Grid.BorderStyle = 'None'; $Grid.CellBorderStyle = 'SingleHorizontal'
$Grid.DefaultCellStyle.BackColor = $C.Base; $Grid.DefaultCellStyle.ForeColor = $C.Text
$Grid.DefaultCellStyle.SelectionBackColor = $C.Surface1; $Grid.DefaultCellStyle.SelectionForeColor = $C.Text
$Grid.ColumnHeadersDefaultCellStyle.BackColor = $C.Mantle; $Grid.ColumnHeadersDefaultCellStyle.ForeColor = $C.Blue
$Grid.ColumnHeadersDefaultCellStyle.Font = $FontBold
$Grid.EnableHeadersVisualStyles = $false; $Grid.RowHeadersVisible = $false
$Grid.SelectionMode = 'FullRowSelect'; $Grid.AutoSizeColumnsMode = 'Fill'; $Grid.AllowUserToAddRows = $false
$Grid.RowTemplate.Height = 28; $Grid.ColumnHeadersHeightSizeMode = 'AutoSize'
$ColCheck = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
$ColCheck.HeaderText = 'Select'; $ColCheck.FillWeight = 5; $ColCheck.SortMode = 'NotSortable'
[void]$Grid.Columns.Add($ColCheck)
foreach ($def in @(@('Display Name', 15), @('UPN', 20), @('Status', 8), @('URL', 25), @('Size (GB)', 8), @('Preflight Status', 22), @('Last Activity', 12), @('Last Sign-in', 12), @('Site Modified', 11), @('Files', 6), @('Lock', 8), @('Source', 9))) {
    $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $col.HeaderText = $def[0]; $col.FillWeight = $def[1]; $col.ReadOnly = $true; $col.SortMode = 'Automatic'
    if ($def[0] -eq 'Size (GB)') { $col.ValueType = [double]; $col.DefaultCellStyle.Format = 'N2' }
    if ($def[0] -eq 'Files') { $col.ValueType = [double]; $col.DefaultCellStyle.Format = 'N0' }
    [void]$Grid.Columns.Add($col)
}
$TblClean.Controls.Add($Grid, 0, 3); $script:Grid = $Grid

$FlowSel = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowSel.Dock = 'Fill'; $FlowSel.AutoSize = $true; $FlowSel.WrapContents = $true
$FlowSel.BackColor = $C.Base; $FlowSel.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$ChkSelectAll = New-Object System.Windows.Forms.CheckBox
$ChkSelectAll.Text = 'Select All'; $ChkSelectAll.AutoSize = $true; $ChkSelectAll.ForeColor = $C.Text
$ChkSelectAll.Margin = New-Object System.Windows.Forms.Padding(8, 9, 12, 3)
$BtnSelDisabled = New-Button 'SELECT DISABLED' 140 $C.Surface0 $C.Text 'Tick every Disabled row.'
$BtnRemoveRows  = New-Button 'REMOVE TICKED ROWS' 160 $C.Surface0 $C.Text 'Remove ticked rows from grid.'
$FlowSel.Controls.Add($ChkSelectAll); $FlowSel.Controls.Add($BtnSelDisabled); $FlowSel.Controls.Add($BtnRemoveRows)
$TblClean.Controls.Add($FlowSel, 0, 4)

$FlowAct = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowAct.Dock = 'Fill'; $FlowAct.AutoSize = $true; $FlowAct.WrapContents = $true
$FlowAct.BackColor = $C.Mantle; $FlowAct.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$BtnManual1   = New-Button '1. PROVISION'       115 $C.Surface0 $C.Text 'Trigger OneDrive provisioning.'
$BtnManual2   = New-Button '2. GRANT ADMIN'     125 $C.Purple   $C.Base 'Make yourself Site Collection Admin.'
$BtnCopyUrls  = New-Button 'COPY URLS'          100 $C.Surface0 $C.Text 'Copy selected URLs.'
$BtnExportCsv = New-Button 'EXPORT CSV'         105 $C.Surface0 $C.Text 'Export selected rows to CSV.'
$BtnAuto1     = New-Button 'PHASE 1: EXCLUDE'   150 $C.Orange  $C.Base 'Exclude from retention policies.'
$BtnPreflight = New-Button 'CHECK PREFLIGHT'    150 $C.Yellow   $C.Base 'Read-only safety check.'
$BtnDiagExcl  = New-Button 'DIAGNOSE EXCLUSIONS' 170 $C.Blue     $C.Base 'Read-only: shows what each retention policy really holds (count/100, location, distribution status) and why ticked sites are or are not excluded.'
$BtnSafePurge = New-Button 'SAFE PURGE'         130 $C.Red      $C.Base 'Delete + permanently purge.'
$BtnForceSync = New-Button 'FORCE SYNC'         125 $C.Yellow   $C.Base 'Re-verify deletions replicated + refresh storage numbers from Graph.'
$BtnCleanExcl = New-Button 'CLEAN EXCLUSIONS'   150 $C.Purple  $C.Base 'Remove exclusions to free the 100-slot limit.'
$BtnReport    = New-Button 'PROOF REPORT'       130 $C.Green    $C.Base 'Export audit trail.'
$BtnStorage   = New-Button 'TENANT STORAGE'     150 $C.Blue     $C.Base 'Show real tenant storage.'
$BtnPhlScan   = New-Button 'PHL SCAN'           115 $C.Yellow   $C.Base 'Read-only: count and size of the Preservation Hold Library in each ticked OneDrive.'
$BtnPhlClean  = New-Button 'PHL CLEAN'          120 $C.Red      $C.Base 'Delete preserved copies older than N days from the Preservation Hold Library of the ticked OneDrives (honours SIMULATION).'
$BtnCancel    = New-Button 'CANCEL'             90  $C.Red     $C.Base 'Stop operation.'
foreach ($b in @($BtnManual1, $BtnManual2, $BtnCopyUrls, $BtnExportCsv, $BtnAuto1, $BtnPreflight, $BtnDiagExcl, $BtnSafePurge, $BtnForceSync, $BtnCleanExcl, $BtnReport, $BtnStorage, $BtnPhlScan, $BtnPhlClean, $BtnCancel)) { $FlowAct.Controls.Add($b) }
$TblClean.Controls.Add($FlowAct, 0, 5)

# ======================================================================================
# 6. TAB 2 - ENTRA SECURITY HERO
# ======================================================================================
$TabSecurity = New-Object System.Windows.Forms.TabPage
$TabSecurity.Text = '2. Entra Security Hero'; $TabSecurity.BackColor = $C.Base
$TabMain.TabPages.Add($TabSecurity)

$TblSec = New-Object System.Windows.Forms.TableLayoutPanel
$TblSec.Dock = 'Fill'; $TblSec.ColumnCount = 1; $TblSec.RowCount = 5; $TblSec.BackColor = $C.Base
[void]$TblSec.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
[void]$TblSec.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
[void]$TblSec.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
[void]$TblSec.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
[void]$TblSec.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Absolute', 190)))
[void]$TblSec.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
$TabSecurity.Controls.Add($TblSec)

$FlowSecTop = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowSecTop.Dock = 'Fill'; $FlowSecTop.AutoSize = $true; $FlowSecTop.WrapContents = $true
$FlowSecTop.BackColor = $C.Base; $FlowSecTop.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$BtnCollect = New-Button 'COLLECT FINDINGS' 150 $C.Purple $C.Base 'Collect alerts, incidents, risky users, detections, Secure Score and CA posture.'
$BtnRemediate = New-Button 'REVOKE SESSIONS' 150 $C.Red $C.Base 'Revoke ALL sign-in sessions of the ticked users (signed out everywhere). Passwords are not changed.'
$BtnUserInsight = New-Button 'USER INSIGHT' 130 $C.Blue $C.Base 'Profile, sign-in activity and risk for a UPN.'
$BtnExportSec = New-Button 'EXPORT REPORT' 130 $C.Green $C.Base 'Export all findings to CSV or HTML.'
$BtnScanList = New-Button 'SCAN IMPORTED LIST' 175 $C.Orange $C.Base 'Check every user of the imported list (Tab 1: ticked rows, else all) against Entra ID and recommend an action per user.'
$BtnDisable  = New-Button 'DISABLE SELECTED' 150 $C.Red $C.Base 'Disable the ticked accounts (typed confirmation). Never disables your own account.'
$BtnForcePwd  = New-Button 'FORCE PWD CHANGE' 165 $C.Orange $C.Base 'Force the ticked users to change their password at next sign-in (cloud accounts). Your own account is skipped.'
$BtnEnableMfa = New-Button 'ENABLE MFA' 125 $C.Blue $C.Base 'Enforce per-user MFA on the ticked users: they must register / use MFA at next sign-in. Your own account is skipped.'
$BtnApplyPlan = New-Button 'APPLY RECOMMENDED' 170 $C.Green $C.Base 'Run the automatic steps of each ticked user plan (enable MFA, force password change, revoke sessions). Disable / licenses / OneDrive steps stay manual.'
$FlowSecTop.Controls.Add($BtnScanList); $FlowSecTop.Controls.Add($BtnCollect); $FlowSecTop.Controls.Add($BtnApplyPlan); $FlowSecTop.Controls.Add($BtnRemediate); $FlowSecTop.Controls.Add($BtnForcePwd); $FlowSecTop.Controls.Add($BtnEnableMfa); $FlowSecTop.Controls.Add($BtnDisable); $FlowSecTop.Controls.Add($BtnUserInsight); $FlowSecTop.Controls.Add($BtnExportSec)
$TblSec.Controls.Add($FlowSecTop, 0, 0)

$FlowSecOpt = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowSecOpt.Dock = 'Fill'; $FlowSecOpt.AutoSize = $true; $FlowSecOpt.WrapContents = $true
$FlowSecOpt.BackColor = $C.Base; $FlowSecOpt.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$FlowSecOpt.Controls.Add((New-Label 'Min severity:' $C.Subtext))
$CmbSev = New-Object System.Windows.Forms.ComboBox
$CmbSev.Items.AddRange(@('High','Medium','Low','Info')); $CmbSev.SelectedIndex = 1; $CmbSev.Width = 80
$CmbSev.Margin = New-Object System.Windows.Forms.Padding(2, 6, 12, 3); $FlowSecOpt.Controls.Add($CmbSev)
$FlowSecOpt.Controls.Add((New-Label 'Lookback days:' $C.Subtext))
$NumLookback = New-Object System.Windows.Forms.NumericUpDown
$NumLookback.Minimum = 1; $NumLookback.Maximum = 365; $NumLookback.Value = 90; $NumLookback.Width = 60
$NumLookback.Margin = New-Object System.Windows.Forms.Padding(2, 6, 12, 3); $FlowSecOpt.Controls.Add($NumLookback)
$BtnSelAllSec  = New-Button 'SELECT ALL SHOWN' 150 $C.Surface0 $C.Text 'Tick every finding currently shown (after the severity filter).'
$BtnSelNoneSec = New-Button 'SELECT NONE' 120 $C.Surface0 $C.Text 'Untick all findings.'
$FlowSecOpt.Controls.Add($BtnSelAllSec); $FlowSecOpt.Controls.Add($BtnSelNoneSec)
$TblSec.Controls.Add($FlowSecOpt, 0, 1)

$GridSec = New-Object System.Windows.Forms.DataGridView
$GridSec.Dock = 'Fill'; $GridSec.BackgroundColor = $C.Base; $GridSec.GridColor = $C.Surface0; $GridSec.BorderStyle = 'None'; $GridSec.CellBorderStyle = 'SingleHorizontal'
$GridSec.DefaultCellStyle.BackColor = $C.Base; $GridSec.DefaultCellStyle.ForeColor = $C.Text
$GridSec.DefaultCellStyle.SelectionBackColor = $C.Surface1; $GridSec.DefaultCellStyle.SelectionForeColor = $C.Text
$GridSec.ColumnHeadersDefaultCellStyle.BackColor = $C.Mantle; $GridSec.ColumnHeadersDefaultCellStyle.ForeColor = $C.Blue
$GridSec.ColumnHeadersDefaultCellStyle.Font = $FontBold
$GridSec.EnableHeadersVisualStyles = $false; $GridSec.RowHeadersVisible = $false
$GridSec.SelectionMode = 'FullRowSelect'; $GridSec.AutoSizeColumnsMode = 'Fill'; $GridSec.AllowUserToAddRows = $false
$GridSec.RowTemplate.Height = 28; $TblSec.Controls.Add($GridSec, 0, 2)

$FlowSecStatus = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowSecStatus.Dock = 'Fill'; $FlowSecStatus.AutoSize = $true; $FlowSecStatus.WrapContents = $true
$FlowSecStatus.BackColor = $C.Mantle; $FlowSecStatus.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$LblSecStatus = New-Label 'Ready.' $C.Subtext
$FlowSecStatus.Controls.Add($LblSecStatus); $TxtSecDetail = New-Object System.Windows.Forms.TextBox
$TxtSecDetail.Multiline = $true; $TxtSecDetail.ReadOnly = $true; $TxtSecDetail.ScrollBars = 'Vertical'; $TxtSecDetail.Dock = 'Fill'
$TxtSecDetail.BackColor = $C.Mantle; $TxtSecDetail.ForeColor = $C.Text; $TxtSecDetail.BorderStyle = 'None'
$TxtSecDetail.Font = New-Object System.Drawing.Font('Consolas', 9.5)
$TxtSecDetail.Text = 'Select a finding to see all details and the recommended remediation steps here.'
$TblSec.Controls.Add($TxtSecDetail, 0, 3)
$TblSec.Controls.Add($FlowSecStatus, 0, 4)
$script:LblSecStatus = $LblSecStatus

# ======================================================================================
# 7. TAB 3 - NON-WORK FILE SCANNER
# ======================================================================================
$TabFiles = New-Object System.Windows.Forms.TabPage
$TabFiles.Text = '3. Non-Work File Scanner'; $TabFiles.BackColor = $C.Base
$TabMain.TabPages.Add($TabFiles)

$TblFiles = New-Object System.Windows.Forms.TableLayoutPanel
$TblFiles.Dock = 'Fill'; $TblFiles.ColumnCount = 1; $TblFiles.RowCount = 6; $TblFiles.BackColor = $C.Base
[void]$TblFiles.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
for ($i=0;$i -lt 6;$i++) { [void]$TblFiles.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize'))) }
$TblFiles.RowStyles[3] = (New-Object System.Windows.Forms.RowStyle('Percent', 100))
$TabFiles.Controls.Add($TblFiles)

$FlowFileFilter = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowFileFilter.Dock = 'Fill'; $FlowFileFilter.AutoSize = $true; $FlowFileFilter.WrapContents = $true
$FlowFileFilter.BackColor = $C.Base; $FlowFileFilter.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$FlowFileFilter.Controls.Add((New-Label 'Dangerous extensions (comma-separated):' $C.Subtext))
$TxtExtensions = New-TextBox 700 ($script:DangerExtensions -join ',')
$TxtExtensions.Height = 25; $FlowFileFilter.Controls.Add($TxtExtensions)
$TblFiles.Controls.Add($FlowFileFilter, 0, 0)

$FlowAllowed = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowAllowed.Dock = 'Fill'; $FlowAllowed.AutoSize = $true; $FlowAllowed.WrapContents = $true
$FlowAllowed.BackColor = $C.Base; $FlowAllowed.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$FlowAllowed.Controls.Add((New-Label 'Allowed extensions:' $C.Subtext))
$TxtAllowedExt = New-TextBox 230 ''
$script:ToolTip.SetToolTip($TxtAllowedExt, 'Extensions to KEEP allowed, e.g. ps1,lnk.')
$FlowAllowed.Controls.Add($TxtAllowedExt)
$FlowAllowed.Controls.Add((New-Label 'Sync policy - block these (no dots):' $C.Subtext))
$TxtPolicyExt = New-TextBox 520 (($script:DangerExtensions | ForEach-Object { $_.TrimStart('.') }) -join ',')
$script:ToolTip.SetToolTip($TxtPolicyExt, 'Extensions OneDrive sync client must refuse to sync.')
$FlowAllowed.Controls.Add($TxtPolicyExt)
$TblFiles.Controls.Add($FlowAllowed, 0, 1)

$FlowPolicyAct = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowPolicyAct.Dock = 'Fill'; $FlowPolicyAct.AutoSize = $true; $FlowPolicyAct.WrapContents = $true
$FlowPolicyAct.BackColor = $C.Base; $FlowPolicyAct.Padding = New-Object System.Windows.Forms.Padding(8, 0, 8, 4)
$BtnViewPolicy   = New-Button 'VIEW SYNC POLICY'   150 $C.Surface0 $C.Text 'Read tenant OneDrive sync restriction.'
$BtnAddScanned   = New-Button 'ADD SCANNED EXTS'   150 $C.Surface0 $C.Text 'Add every extension found by last scan.'
$BtnApplyPolicy  = New-Button 'APPLY SYNC POLICY'  160 $C.Orange   $C.Base 'Create/update tenant policy.'
$BtnExportPolicy = New-Button 'EXPORT POLICY TEXT' 160 $C.Green    $C.Base 'Save policy list to file.'
$FlowPolicyAct.Controls.Add($BtnViewPolicy); $FlowPolicyAct.Controls.Add($BtnAddScanned)
$FlowPolicyAct.Controls.Add($BtnApplyPolicy); $FlowPolicyAct.Controls.Add($BtnExportPolicy)
$BtnExtInventory = New-Button 'EXTENSION INVENTORY' 175 $C.Purple $C.Base 'Count extensions in ticked OneDrives.'
$BtnExportInv    = New-Button 'EXPORT INVENTORY'    150 $C.Green  $C.Base 'Save last inventory to file.'
$FlowPolicyAct.Controls.Add($BtnExtInventory); $FlowPolicyAct.Controls.Add($BtnExportInv)
$TblFiles.Controls.Add($FlowPolicyAct, 0, 2)

$GridFiles = New-Object System.Windows.Forms.DataGridView
$GridFiles.Dock = 'Fill'; $GridFiles.BackgroundColor = $C.Base; $GridFiles.GridColor = $C.Surface0; $GridFiles.BorderStyle = 'None'; $GridFiles.CellBorderStyle = 'SingleHorizontal'
$GridFiles.DefaultCellStyle.BackColor = $C.Base; $GridFiles.DefaultCellStyle.ForeColor = $C.Text
$GridFiles.DefaultCellStyle.SelectionBackColor = $C.Surface1; $GridFiles.DefaultCellStyle.SelectionForeColor = $C.Text
$GridFiles.ColumnHeadersDefaultCellStyle.BackColor = $C.Mantle; $GridFiles.ColumnHeadersDefaultCellStyle.ForeColor = $C.Blue
$GridFiles.ColumnHeadersDefaultCellStyle.Font = $FontBold
$GridFiles.EnableHeadersVisualStyles = $false; $GridFiles.RowHeadersVisible = $false
$GridFiles.SelectionMode = 'FullRowSelect'; $GridFiles.AutoSizeColumnsMode = 'Fill'; $GridFiles.AllowUserToAddRows = $false
$GridFiles.RowTemplate.Height = 26
$ColFileCheck = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
$ColFileCheck.HeaderText = 'Del'; $ColFileCheck.FillWeight = 4; $ColFileCheck.SortMode = 'NotSortable'
[void]$GridFiles.Columns.Add($ColFileCheck)
foreach ($def in @(@('User', 18), @('File', 22), @('Path', 28), @('Ext', 6), @('Size MB', 8), @('Modified', 12), @('DriveId', 6))) {
    $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $col.HeaderText = $def[0]; $col.FillWeight = $def[1]; $col.ReadOnly = $true
    if ($def[0] -eq 'Size MB') { $col.ValueType = [double]; $col.DefaultCellStyle.Format = 'N2' }
    [void]$GridFiles.Columns.Add($col)
}
$ColItemId = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
$ColItemId.HeaderText = 'ItemId'; $ColItemId.Visible = $false
[void]$GridFiles.Columns.Add($ColItemId)
$TblFiles.Controls.Add($GridFiles, 0, 3)

$FlowFileAct = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowFileAct.Dock = 'Fill'; $FlowFileAct.AutoSize = $true; $FlowFileAct.WrapContents = $true
$FlowFileAct.BackColor = $C.Mantle; $FlowFileAct.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$BtnScanFiles = New-Button 'SCAN SELECTED ONEDRIVES' 190 $C.Purple $C.Base 'Walk every folder in selected OneDrives.'
$BtnSelAllFiles = New-Button 'SELECT ALL FILES' 140 $C.Surface0 $C.Text 'Tick every file.'
$BtnSelNoneFiles = New-Button 'CLEAR SELECTION' 130 $C.Surface0 $C.Text 'Untick every file.'
$BtnExportFiles = New-Button 'EXPORT REPORT' 130 $C.Green $C.Base 'Save scanned files to CSV.'
$BtnDeleteFiles = New-Button 'DELETE SELECTED FILES' 170 $C.Red $C.Base 'Permanently delete ticked files.'
$FlowFileAct.Controls.Add($BtnScanFiles); $FlowFileAct.Controls.Add($BtnSelAllFiles); $FlowFileAct.Controls.Add($BtnSelNoneFiles)
$FlowFileAct.Controls.Add($BtnExportFiles); $FlowFileAct.Controls.Add($BtnDeleteFiles)
$TblFiles.Controls.Add($FlowFileAct, 0, 4)

$FlowFileStatus = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowFileStatus.Dock = 'Fill'; $FlowFileStatus.AutoSize = $true; $FlowFileStatus.WrapContents = $true
$FlowFileStatus.BackColor = $C.Base; $FlowFileStatus.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$LblFileStatus = New-Label 'Scan a set of OneDrives to list non-work files.' $C.Subtext
$LblFileCount  = New-Label 'FILES: 0' $C.Blue $FontBold
$LblFileSel    = New-Label 'SELECTED: 0' $C.Yellow $FontBold
$LblFileSize   = New-Label 'TOTAL SIZE: 0.00 MB' $C.Green $FontBold
foreach ($ctl in @($LblFileStatus, $LblFileCount, $LblFileSel, $LblFileSize)) { $FlowFileStatus.Controls.Add($ctl) }
$TblFiles.Controls.Add($FlowFileStatus, 0, 5)
$script:LblFileStatus = $LblFileStatus

# ======================================================================================
# 7.5 TAB 4 - TENANT POWER ADMIN (UI)
# ======================================================================================
$TabAdmin = New-Object System.Windows.Forms.TabPage
$TabAdmin.Text = '4. Tenant Power Admin'; $TabAdmin.BackColor = $C.Base
$TabMain.TabPages.Add($TabAdmin)

$TblAdmin = New-Object System.Windows.Forms.TableLayoutPanel
$TblAdmin.Dock = 'Fill'; $TblAdmin.ColumnCount = 1; $TblAdmin.RowCount = 3; $TblAdmin.BackColor = $C.Base
[void]$TblAdmin.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
[void]$TblAdmin.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
[void]$TblAdmin.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
[void]$TblAdmin.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
$TabAdmin.Controls.Add($TblAdmin)

$FlowAdminTop = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowAdminTop.Dock = 'Fill'; $FlowAdminTop.AutoSize = $true; $FlowAdminTop.WrapContents = $true
$FlowAdminTop.BackColor = $C.Base; $FlowAdminTop.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$BtnLoadUsers     = New-Button 'LOAD ALL USERS' 140 $C.Blue $C.Base 'Fetch all users, licenses and mailbox types (needs Graph; Exchange for mailbox type).'
$BtnTickAdmin     = New-Button 'TICK / UNTICK ALL' 150 $C.Surface0 $C.Text 'Toggle every user in the grid.'
$BtnAssignLic     = New-Button 'ASSIGN LICENSE' 130 $C.Green $C.Base 'Assign the SKU(s) typed below to the ticked users.'
$BtnRemoveLic     = New-Button 'REMOVE LICENSE' 130 $C.Red $C.Base 'Remove ALL licenses from the ticked users (your own account is skipped).'
$BtnConvertShared = New-Button 'TO SHARED MAILBOX' 150 $C.Orange $C.Base 'Convert the ticked user mailboxes to Shared mailboxes (Exchange Online).'
$BtnLitHold       = New-Button 'ENABLE LITIGATION HOLD' 170 $C.Purple $C.Base 'Place the ticked mailboxes on Litigation Hold (Exchange Online).'
foreach ($ctl in @($BtnLoadUsers, $BtnTickAdmin, $BtnAssignLic, $BtnRemoveLic, $BtnConvertShared, $BtnLitHold)) { $FlowAdminTop.Controls.Add($ctl) }
$TblAdmin.Controls.Add($FlowAdminTop, 0, 0)

$FlowLic = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowLic.Dock = 'Fill'; $FlowLic.AutoSize = $true; $FlowLic.WrapContents = $true
$FlowLic.BackColor = $C.Base; $FlowLic.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$FlowLic.Controls.Add((New-Label 'SKU part number(s) to assign, comma separated (LOAD ALL USERS lists the tenant SKUs in the log):' $C.Subtext))
$TxtSku = New-TextBox 360 ''
$script:ToolTip.SetToolTip($TxtSku, 'Example: ENTERPRISEPACK, EMS. Names must match the SKU list printed in the log after LOAD ALL USERS.')
$FlowLic.Controls.Add($TxtSku)
$TblAdmin.Controls.Add($FlowLic, 0, 1)

$GridAdmin = New-Object System.Windows.Forms.DataGridView
$GridAdmin.Dock = 'Fill'; $GridAdmin.BackgroundColor = $C.Base; $GridAdmin.GridColor = $C.Surface0; $GridAdmin.BorderStyle = 'None'; $GridAdmin.CellBorderStyle = 'SingleHorizontal'
$GridAdmin.DefaultCellStyle.BackColor = $C.Base; $GridAdmin.DefaultCellStyle.ForeColor = $C.Text
$GridAdmin.DefaultCellStyle.SelectionBackColor = $C.Surface1; $GridAdmin.DefaultCellStyle.SelectionForeColor = $C.Text
$GridAdmin.ColumnHeadersDefaultCellStyle.BackColor = $C.Mantle; $GridAdmin.ColumnHeadersDefaultCellStyle.ForeColor = $C.Blue
$GridAdmin.ColumnHeadersDefaultCellStyle.Font = $FontBold
$GridAdmin.EnableHeadersVisualStyles = $false; $GridAdmin.RowHeadersVisible = $false
$GridAdmin.SelectionMode = 'FullRowSelect'; $GridAdmin.AutoSizeColumnsMode = 'Fill'; $GridAdmin.AllowUserToAddRows = $false
$GridAdmin.RowTemplate.Height = 26
# cells: 0 Select | 1 Name | 2 UPN | 3 Enabled | 4 Licenses | 5 MailboxType | 6 UserId (hidden) | 7 SkuIds (hidden)
$colAdminCheck = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
$colAdminCheck.HeaderText = 'Select'; $colAdminCheck.FillWeight = 6; $colAdminCheck.SortMode = 'NotSortable'
[void]$GridAdmin.Columns.Add($colAdminCheck)
foreach ($def in @(@('Display Name', 20, $true), @('UPN', 28, $true), @('Enabled?', 8, $true), @('Licenses', 26, $true), @('Mailbox Type', 14, $true), @('UserId', 5, $false), @('SkuIds', 5, $false))) {
    $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $col.HeaderText = $def[0]; $col.FillWeight = $def[1]; $col.ReadOnly = $true; $col.SortMode = 'Automatic'; $col.Visible = [bool]$def[2]
    [void]$GridAdmin.Columns.Add($col)
}
$TblAdmin.Controls.Add($GridAdmin, 0, 2); $script:GridAdmin = $GridAdmin
$GridAdmin.Add_CurrentCellDirtyStateChanged({ if ($GridAdmin.IsCurrentCellDirty) { [void]$GridAdmin.CommitEdit('CurrentCellChange') } })

# ======================================================================================
# 7.6 TAB 5 - TEAMS GUARDIAN (UI)
# ======================================================================================
$TabTeams = New-Object System.Windows.Forms.TabPage
$TabTeams.Text = '5. Teams Guardian'; $TabTeams.BackColor = $C.Base
$TabMain.TabPages.Add($TabTeams)

$TblTeams = New-Object System.Windows.Forms.TableLayoutPanel
$TblTeams.Dock = 'Fill'; $TblTeams.ColumnCount = 1; $TblTeams.RowCount = 2; $TblTeams.BackColor = $C.Base
[void]$TblTeams.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
[void]$TblTeams.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
[void]$TblTeams.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
$TabTeams.Controls.Add($TblTeams)

$FlowTeamsTop = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowTeamsTop.Dock = 'Fill'; $FlowTeamsTop.AutoSize = $true; $FlowTeamsTop.WrapContents = $true
$FlowTeamsTop.BackColor = $C.Base; $FlowTeamsTop.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$BtnScanTeams    = New-Button 'SCAN INACTIVE TEAMS' 180 $C.Purple $C.Base 'List Teams with no activity in the last 90 days (Microsoft usage report).'
$BtnTickTeams    = New-Button 'TICK / UNTICK ALL' 150 $C.Surface0 $C.Text 'Toggle every Team in the grid.'
$BtnArchiveTeams = New-Button 'ARCHIVE SELECTED' 150 $C.Yellow $C.Base 'Archive (make read-only) the ticked Teams. Reversible.'
$BtnDeleteTeams  = New-Button 'DELETE SELECTED' 140 $C.Red $C.Base 'Delete the ticked Teams (soft-delete, 30 days to restore).'
foreach ($ctl in @($BtnScanTeams, $BtnTickTeams, $BtnArchiveTeams, $BtnDeleteTeams)) { $FlowTeamsTop.Controls.Add($ctl) }
$TblTeams.Controls.Add($FlowTeamsTop, 0, 0)

$GridTeams = New-Object System.Windows.Forms.DataGridView
$GridTeams.Dock = 'Fill'; $GridTeams.BackgroundColor = $C.Base; $GridTeams.GridColor = $C.Surface0; $GridTeams.BorderStyle = 'None'; $GridTeams.CellBorderStyle = 'SingleHorizontal'
$GridTeams.DefaultCellStyle.BackColor = $C.Base; $GridTeams.DefaultCellStyle.ForeColor = $C.Text
$GridTeams.DefaultCellStyle.SelectionBackColor = $C.Surface1; $GridTeams.DefaultCellStyle.SelectionForeColor = $C.Text
$GridTeams.ColumnHeadersDefaultCellStyle.BackColor = $C.Mantle; $GridTeams.ColumnHeadersDefaultCellStyle.ForeColor = $C.Blue
$GridTeams.ColumnHeadersDefaultCellStyle.Font = $FontBold
$GridTeams.EnableHeadersVisualStyles = $false; $GridTeams.RowHeadersVisible = $false
$GridTeams.SelectionMode = 'FullRowSelect'; $GridTeams.AutoSizeColumnsMode = 'Fill'; $GridTeams.AllowUserToAddRows = $false
$GridTeams.RowTemplate.Height = 26
# cells: 0 Select | 1 Name | 2 Type | 3 Status | 4 TeamId (hidden)
$colTeamCheck = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
$colTeamCheck.HeaderText = 'Select'; $colTeamCheck.FillWeight = 6; $colTeamCheck.SortMode = 'NotSortable'
[void]$GridTeams.Columns.Add($colTeamCheck)
foreach ($def in @(@('Workspace Name', 40, $true), @('Type', 12, $true), @('Status', 25, $true), @('TeamId', 5, $false))) {
    $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $col.HeaderText = $def[0]; $col.FillWeight = $def[1]; $col.ReadOnly = $true; $col.SortMode = 'Automatic'; $col.Visible = [bool]$def[2]
    [void]$GridTeams.Columns.Add($col)
}
$TblTeams.Controls.Add($GridTeams, 0, 1); $script:GridTeams = $GridTeams
$GridTeams.Add_CurrentCellDirtyStateChanged({ if ($GridTeams.IsCurrentCellDirty) { [void]$GridTeams.CommitEdit('CurrentCellChange') } })

# ======================================================================================
# 8. UI STATE HELPERS
# ======================================================================================
function Set-UiBusy {
    param([bool]$Busy)
    foreach ($b in @($BtnConnectAll, $BtnDisconnect, $BtnDetect, $BtnImport, $BtnRefresh, $BtnScanReport, $BtnScanSPO,
                     $BtnSelDisabled, $BtnRemoveRows, $BtnManual1, $BtnManual2, $BtnCopyUrls,
                     $BtnExportCsv, $BtnAuto1, $BtnPreflight, $BtnDiagExcl, $BtnSafePurge, $BtnForceSync, $BtnCleanExcl,
                     $BtnReport, $BtnStorage, $BtnPhlScan, $BtnPhlClean, $BtnCollect, $BtnRemediate, $BtnUserInsight, $BtnScanList, $BtnDisable, $BtnForcePwd, $BtnEnableMfa, $BtnApplyPlan, $BtnSelAllSec, $BtnSelNoneSec,
                     $BtnExportSec, $BtnScanFiles, $BtnSelAllFiles, $BtnSelNoneFiles,
                     $BtnExportFiles, $BtnDeleteFiles, $BtnViewPolicy, $BtnAddScanned,
                     $BtnApplyPolicy, $BtnExportPolicy, $BtnExtInventory, $BtnExportInv,
                     $BtnLoadUsers, $BtnTickAdmin, $BtnAssignLic, $BtnRemoveLic, $BtnConvertShared, $BtnLitHold,
                     $BtnScanTeams, $BtnTickTeams, $BtnArchiveTeams, $BtnDeleteTeams,
                     $BtnSsCheck, $BtnSsPurge, $BtnSsTrend, $BtnSsExport)) {
        if ($b) { $b.Enabled = -not $Busy }
    }
    if ($BtnCancel) { $BtnCancel.Enabled = $Busy }
    [System.Windows.Forms.Application]::DoEvents()
}
function Invoke-Guarded {
    param([scriptblock]$Action, [string]$Name)
    if ($script:IsProcessing) { return }
    $script:IsProcessing = $true; $script:Cancel = $false; Set-UiBusy $true
    try { & $Action }
    catch {
        Write-Log "$Name failed: $(Get-ErrText $_)" 'Red'
        try { Add-Content -Path $script:LogFile -Value ("   AT: " + $_.InvocationInfo.PositionMessage + "`n" + $_.ScriptStackTrace) -ErrorAction SilentlyContinue } catch {}
        [System.Windows.Forms.MessageBox]::Show((Get-ErrText $_), "$Name failed", 'OK', 'Error') | Out-Null
    } finally {
        $script:IsProcessing = $false
        if ($script:ProgressBar) { $script:ProgressBar.Style = 'Continuous'; $script:ProgressBar.Value = 0 }
        Set-UiBusy $false; Update-Stats
    }
}
function Require-Services {
    param([switch]$SPO, [switch]$Purview, [switch]$Graph, [switch]$Exchange)
    $miss = @()
    if ($SPO -and -not $script:ConnectedSPO) { $miss += 'SharePoint Online' }
    if ($Purview -and -not $script:ConnectedPurview) { $miss += 'Purview' }
    if ($Graph -and -not $script:ConnectedGraph) { $miss += 'Graph' }
    if ($Exchange -and -not $script:ConnectedExchange) { $miss += 'Exchange Online' }
    if ($miss.Count -gt 0) { [System.Windows.Forms.MessageBox]::Show("Connect first: " + ($miss -join ', '), 'Not connected') | Out-Null; return $false }
    return $true
}
function Update-Stats {
    if (-not $script:Grid -or $script:Grid.IsDisposed) { return }
    $total = [double]0; $sel = [double]0; $selN = 0
    foreach ($r in $script:Grid.Rows) {
        $v = 0.0; if ($r.Cells[5].Value -is [double]) { $v = $r.Cells[5].Value }
        $total += $v
        if ($r.Cells[0].Value -eq $true) { $sel += $v; $selN++ }
    }
    if ($LblTotalUsers)   { $LblTotalUsers.Text   = "USERS: $($script:Grid.Rows.Count)" }
    if ($LblTotalStorage) { $LblTotalStorage.Text = "IDENTIFIED: $($total.ToString('N2')) GB" }
    if ($LblSelStorage)   { $LblSelStorage.Text   = "SELECTED: $selN / $($sel.ToString('N2')) GB" }
    if ($LblFreedStorage) { $LblFreedStorage.Text = "RECLAIMED: $($script:TotalFreed.ToString('N2')) GB" }
}
function Update-FileStats {
    $n = 0; $sz = 0.0
    foreach ($r in $GridFiles.Rows) {
        if ($r.Cells[0].Value -eq $true) {
            $n++
            $v = 0.0; if ($r.Cells[5].Value -is [double]) { $v = $r.Cells[5].Value }
            $sz += $v
        }
    }
    $LblFileCount.Text = "FILES: $($GridFiles.Rows.Count)"
    $LblFileSel.Text   = "SELECTED: $n"
    $LblFileSize.Text  = "TOTAL SIZE: $($sz.ToString('N2')) MB"
}
function Get-SelectedTargets {
    $script:Grid.EndEdit()
    $list = @()
    foreach ($Row in $script:Grid.Rows) {
        if ($Row.Cells[0].Value -eq $true) {
            $sz = 0.0; if ($Row.Cells[5].Value -is [double]) { $sz = $Row.Cells[5].Value }
            $list += [PSCustomObject]@{
                Row = $Row; Upn = "$($Row.Cells[2].Value)"; Name = "$($Row.Cells[1].Value)"
                Status = "$($Row.Cells[3].Value)"; Url = "$($Row.Cells[4].Value)".Trim().TrimEnd('/')
                SizeGB = $sz
            }
        }
    }
    return $list
}
function Set-PreflightCell {
    param($Row, [string]$Text, $Color)
    $Row.Cells[6].Value = $Text
    $Row.Cells[6].Style.ForeColor = $Color
}

# ======================================================================================
# 9. CONNECT / DISCONNECT / DETECT
# ======================================================================================
function Invoke-Detect {
    if (-not (Require-Services -Purview)) { return }
    if (-not (Show-Confirm -Title 'Detect Policies')) { return }
    Write-Log 'Detecting retention policies that cover OneDrive...' 'Blue'
    $all = @(Get-RetentionCompliancePolicy -DistributionDetail -ErrorAction Stop)
    $hits = @()
    foreach ($p in $all) {
        if (@($p.OneDriveLocation).Count -gt 0 -and $p.Enabled -ne $false) {
            $hits += $p
            Write-Log ("  Found: '{0}'  (exclusions: {1}/{2})" -f $p.Name, @($p.OneDriveLocationException).Count, $script:ExclLimit) 'Subtext'
        }
    }
    if ($hits.Count -eq 0) { Write-Log 'No enabled retention policy with a OneDrive location was found.' 'Yellow'; return }
    $TxtPolicies.Text = (($hits | ForEach-Object { $_.Name }) -join '; ')
    Write-Log "Policy list set to $($hits.Count) policy/policies." 'Green'
}

$BtnConnectAll.Add_Click({
    if (-not (Show-Confirm -Title 'Connect')) { return }
    Invoke-Guarded -Name 'Connect' -Action {
        if (-not $script:ConnectedGraph) {
            Write-Log 'Connecting to Microsoft Graph...' 'Blue'
            try {
                Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
                Connect-MgGraph -Scopes $script:ReadScopes -NoWelcome -ErrorAction Stop
                $script:AdminUpn = (Get-MgContext).Account
                $org = Invoke-Graph -Uri 'https://graph.microsoft.com/v1.0/organization?$select=verifiedDomains'
                $dom = @(@($org.value)[0].verifiedDomains | Where-Object { $_.isInitial -eq $true } | ForEach-Object { $_.name })[0]
                if ($dom -and -not $TxtUrl.Text) { $TxtUrl.Text = "https://$(($dom -split '\.')[0])-admin.sharepoint.com" }
                $script:ConnectedGraph = $true; $LblGraphStatus.ForeColor = $script:Colors.Green
                Write-Log "Graph connected: $($script:AdminUpn)" 'Green'
            } catch { Write-Log "Graph error: $(Get-ErrText $_)" 'Red' }
        }
        if ($script:Cancel) { return }
        if (-not $script:ConnectedSPO) {
            Write-Log 'Connecting to SharePoint Online...' 'Blue'; Start-Sleep -Seconds 2
            if (-not $TxtUrl.Text) { Write-Log 'SPO admin URL is empty.' 'Red' }
            else {
                try {
                    Connect-SPOService -Url $TxtUrl.Text.Trim() -ErrorAction Stop
                    $script:ConnectedSPO = $true; $LblSPOStatus.ForeColor = $script:Colors.Green
                    Write-Log 'SharePoint connected.' 'Green'
                } catch {
                    Write-Log "Standard login failed. Trying Device Code..." 'Yellow'
                    try {
                        Connect-SPOService -Url $TxtUrl.Text.Trim() -UseDeviceAuthentication -ErrorAction Stop
                        $script:ConnectedSPO = $true; $LblSPOStatus.ForeColor = $script:Colors.Green
                        Write-Log 'SharePoint connected (via Device Auth).' 'Green'
                    } catch { Write-Log "SPO error: $(Get-ErrText $_)" 'Red' }
                }
            }
        }
        if ($script:Cancel) { return }
        if (-not $script:ConnectedExchange) {
            $pu = $TxtPurview.Text.Trim(); if (-not $pu) { $pu = $script:AdminUpn }
            Write-Log "Connecting to Exchange Online as $pu ..." 'Blue'; Start-Sleep -Seconds 2
            try {
                Connect-ExchangeOnline -UserPrincipalName $pu -ShowBanner:$false -ErrorAction Stop
                $script:ConnectedExchange = $true; $LblEXOStatus.ForeColor = $script:Colors.Green
                Write-Log 'Exchange connected.' 'Green'
            } catch { Write-Log "EXO error: $(Get-ErrText $_)" 'Red' }
        }
        if ($script:Cancel) { return }
        if (-not $script:ConnectedPurview) {
            $pu = $TxtPurview.Text.Trim(); if (-not $pu) { $pu = $script:AdminUpn }
            Write-Log "Connecting to Purview as $pu ..." 'Blue'; Start-Sleep -Seconds 2
            try {
                Connect-IPPSSession -UserPrincipalName $pu -ShowBanner:$false -ErrorAction Stop
                $script:ConnectedPurview = $true; $LblPurviewStatus.ForeColor = $script:Colors.Green
                Write-Log "Purview connected as $pu." 'Green'
            } catch { Write-Log "Purview error: $(Get-ErrText $_)" 'Red' }
        }
        if ($script:ConnectedPurview -and -not ($TxtPolicies.Text.Trim())) { Invoke-Detect }
    }
})
$BtnDisconnect.Add_Click({
    Invoke-Guarded -Name 'Disconnect' -Action {
        try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {}
        try { Disconnect-SPOService -ErrorAction SilentlyContinue } catch {}
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch {}
        $script:ConnectedGraph = $false; $script:ConnectedSPO = $false; $script:ConnectedPurview = $false; $script:ConnectedExchange = $false
        foreach ($l in @($LblGraphStatus, $LblSPOStatus, $LblEXOStatus, $LblPurviewStatus)) { $l.ForeColor = $script:Colors.Red }
        Write-Log 'Disconnected from all services.' 'Yellow'
    }
})
$BtnDetect.Add_Click({ Invoke-Guarded -Name 'Detect policies' -Action { Invoke-Detect } })

# ======================================================================================
# 10. IMPORT / SCAN
# ======================================================================================
# ======================================================================================
# 10a. IMPORT / ENRICH ENGINE (v3.2)
#      Sources: (1) usage report  (2) Graph user  (3) SharePoint site  (4) Graph drive
#      Real error reasons are shown instead of a blanket "Not found".
# ======================================================================================
$script:SignInAvailable = $null
$script:GridBulk        = $false
$script:LastUpnColumn   = ''

function Get-UpnFromText {
    param([string]$Text)
    $t = "$Text".Trim().Trim('"').Trim("'")
    if ($t -match '\|([^|\s]+@[^|\s]+)$') { $t = $Matches[1] }
    if ($t -match '^[^\s@,;|]+@[^\s@,;|]+\.[^\s@,;|]+$') { return $t.ToLower() }
    return ''
}

function Get-UpnsFromFile {
    param([string]$Path)
    $rows = @()
    if ($Path -match '\.(csv|txt)$') {
        $first = "$(Get-Content -Path $Path -TotalCount 1 -ErrorAction Stop)"
        $delim = ','
        if (($first -split ';').Count -gt ($first -split ',').Count) { $delim = ';' }
        elseif (($first -split "`t").Count -gt ($first -split ',').Count) { $delim = "`t" }
        if ($first -match '@') { $rows = @(Import-Csv -Path $Path -Delimiter $delim -Header (1..20 | ForEach-Object { "Col$_" })) }
        else { $rows = @(Import-Csv -Path $Path -Delimiter $delim) }
    } else {
        $rows = @(Import-Excel -Path $Path)
        if ($rows.Count -gt 0 -and @($rows[0].PSObject.Properties.Name | Where-Object { $_ -match '@' }).Count -gt 0) { $rows = @(Import-Excel -Path $Path -NoHeader) }
    }
    $script:LastUpnColumn = ''
    if ($rows.Count -eq 0) { return @() }
    $names = @($rows[0].PSObject.Properties.Name)
    $col = $names | Where-Object { $_ -match '^(UserPrincipalName|User ?Principal ?Name|UPN|SPN|Email|E-?mail|Mail|Owner|Owner ?Principal ?Name|Primary ?Owner|User|UserName|Account|Identity)$' } | Select-Object -First 1
    if (-not $col) {
        $best = 0
        foreach ($n in $names) {
            $cnt = @($rows | Select-Object -First 300 | Where-Object { Get-UpnFromText "$($_.$n)" }).Count
            if ($cnt -gt $best) { $best = $cnt; $col = $n }
        }
    }
    $script:LastImportKind = 'Upn'
    if (-not $col) {
        # v3.4.1: findings exports often hold Entra object IDs (GUIDs) instead of UPNs - accept them and resolve later
        $guidRx = '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$'
        $bestG = 0; $gcol = $null
        foreach ($n in $names) {
            $cg = @($rows | Select-Object -First 300 | Where-Object { "$($_.$n)".Trim() -match $guidRx }).Count
            if ($cg -gt $bestG) { $bestG = $cg; $gcol = $n }
        }
        if (-not $gcol) { return @() }
        $script:LastUpnColumn = "$gcol"; $script:LastImportKind = 'ObjectId'
        return @($rows | ForEach-Object { "$($_.$gcol)".Trim().ToLower() } | Where-Object { $_ -match $guidRx } | Select-Object -Unique)
    }
    $script:LastUpnColumn = "$col"
    $seen = @{}; $out = New-Object System.Collections.ArrayList
    foreach ($r in $rows) {
        $u = Get-UpnFromText "$($r.$col)"
        if ($u -and -not $seen.ContainsKey($u)) { $seen[$u] = $true; [void]$out.Add($u) }
    }
    return @($out.ToArray())
}

function Resolve-ObjectIdsToUpns {
    param([string[]]$Ids)
    $out = New-Object System.Collections.ArrayList; $miss = 0
    for ($i = 0; $i -lt $Ids.Count; $i += 20) {
        $chunk = @($Ids | Select-Object -Skip $i -First 20); $reqs = @(); $k = 0
        foreach ($x in $chunk) { $reqs += @{ id = "o$k"; method = 'GET'; url = "/users/$x" + '?$select=userPrincipalName' }; $k++ }
        $res = Invoke-GraphBatch -Requests $reqs; $k = 0
        foreach ($x in $chunk) {
            $r = $res["o$k"]; $k++
            if ($r -and [int]$r.status -eq 200 -and $r.body.userPrincipalName) { [void]$out.Add("$($r.body.userPrincipalName)".ToLower()) } else { $miss++ }
        }
    }
    $script:LastResolveMissing = $miss
    return @($out.ToArray() | Select-Object -Unique)
}

function Get-BatchErrText {
    param($R)
    if ($null -eq $R) { return 'no response' }
    try { $e = $R.body.error; if ($e) { return ("$($e.code): $($e.message)" -replace '\s+', ' ') } } catch {}
    return ''
}

function Get-LatestDateText {
    param([object[]]$Values)
    $best = $null
    foreach ($v in @($Values)) {
        if ($null -eq $v -or "$v" -eq '') { continue }
        try {
            $d = [datetime]::Parse("$v", [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind)
            if ($null -eq $best -or $d -gt $best) { $best = $d }
        } catch {}
    }
    if ($null -eq $best) { return '' }
    return $best.ToLocalTime().ToString('yyyy-MM-dd HH:mm')
}

function Get-PersonalSiteUrl {
    param([string]$Upn, [string]$MyHost)
    $slug = ($Upn.Trim().ToLower() -replace '[^a-z0-9\-]', '_')
    return ($MyHost.TrimEnd('/') + '/personal/' + $slug)
}

function Get-MyHostFromAdminUrl {
    param([string]$AdminUrl)
    $u = "$AdminUrl".Trim().TrimEnd('/')
    if ($u -match '^(https://[^/.]+)-admin\.sharepoint\.com') { return ($Matches[1] + '-my.sharepoint.com') }
    return ''
}

function Get-GraphUserInfoMap {
    # Base lookup WITHOUT signInActivity (that property needs Entra P1 + AuditLog.Read.All and used to make every row look "Not found").
    param([string[]]$Upns, [bool]$WantSignIn = $true)
    $map = @{}
    $script:ProgressBar.Maximum = [math]::Max(1, $Upns.Count); $script:ProgressBar.Value = 0
    for ($i = 0; $i -lt $Upns.Count; $i += 20) {
        if ($script:Cancel) { break }
        $chunk = @($Upns | Select-Object -Skip $i -First 20)
        $reqs = @(); $k = 0
        foreach ($u in $chunk) {
            $reqs += @{ id = "u$k"; method = 'GET'; url = "/users/$([uri]::EscapeDataString($u))" + '?$select=id,displayName,accountEnabled,userPrincipalName,jobTitle,department,createdDateTime,userType,assignedLicenses,lastPasswordChangeDateTime' }
            $k++
        }
        $res = Invoke-GraphBatch -Requests $reqs
        $k = 0
        foreach ($u in $chunk) {
            $r = $res["u$k"]; $k++
            $info = [PSCustomObject]@{ Upn = $u; State = 'Error'; Name = ''; Dept = ''; Title = ''; Created = ''; Id = ''; SignIn = ''; Error = ''; UserType = ''; Licenses = 0; PwdChanged = '' }
            $st = 0; if ($r) { $st = [int]$r.status }
            if ($st -eq 200 -and $r.body) {
                $b = $r.body
                $info.State = $(if ($b.accountEnabled -eq $false) { 'Disabled' } else { 'Active' })
                $info.Name = "$($b.displayName)"; $info.Dept = "$($b.department)"; $info.Title = "$($b.jobTitle)"
                $info.Id = "$($b.id)"; $info.Created = (Format-Date $b.createdDateTime)
                $info.UserType = "$($b.userType)"; $info.Licenses = @($b.assignedLicenses).Count; $info.PwdChanged = (Format-Date $b.lastPasswordChangeDateTime)
            } elseif ($st -eq 404) { $info.State = 'Not found' }
            else { $info.Error = "HTTP $st $(Get-BatchErrText $r)".Trim() }
            $map[$u] = $info
        }
        $script:ProgressBar.Value = [math]::Min($script:ProgressBar.Maximum, $i + $chunk.Count)
    }
    if ($WantSignIn -and $script:SignInAvailable -ne $false) {
        $withId = @($map.Values | Where-Object { $_.Id })
        for ($i = 0; $i -lt $withId.Count; $i += 20) {
            if ($script:Cancel -or $script:SignInAvailable -eq $false) { break }
            $chunk = @($withId | Select-Object -Skip $i -First 20)
            $reqs = @(); $k = 0
            foreach ($x in $chunk) { $reqs += @{ id = "s$k"; method = 'GET'; url = "/users/$($x.Id)" + '?$select=signInActivity' }; $k++ }
            $res = Invoke-GraphBatch -Requests $reqs
            $k = 0
            foreach ($x in $chunk) {
                $r = $res["s$k"]; $k++
                $st = 0; if ($r) { $st = [int]$r.status }
                if ($st -eq 200 -and $r.body) {
                    $script:SignInAvailable = $true
                    $a = $r.body.signInActivity
                    if ($a) { $x.SignIn = Get-LatestDateText @($a.lastSignInDateTime, $a.lastNonInteractiveSignInDateTime, $a.lastSuccessfulSignInDateTime) }
                } elseif ($st -eq 403 -or $st -eq 400) {
                    $script:SignInAvailable = $false
                    Write-Log "Sign-in activity unavailable (HTTP $st $(Get-BatchErrText $r)). It needs Entra ID P1/P2 and AuditLog.Read.All consent - using usage report / SharePoint dates instead." 'Yellow'
                    break
                }
            }
        }
    }
    return $map
}

function Get-UsageReportMap {
    param([hashtable]$Wanted)
    $rows = @(Get-ReportCsv "getOneDriveUsageAccountDetail(period='D180')")
    $res = [PSCustomObject]@{ Map = @{}; Total = $rows.Count; Concealed = $false }
    if ($rows.Count -eq 0) { return $res }
    $r0 = $rows[0]
    $cUpn = Get-ColName $r0 'Owner Principal Name'; $cUrl = Get-ColName $r0 'Site URL'; $cUsed = Get-ColName $r0 'Storage Used'
    $cAct = Get-ColName $r0 'Last Activity Date'; $cDel = Get-ColName $r0 'Is Deleted'; $cFiles = Get-ColName $r0 '^File Count$'
    if (-not $cUpn -or -not $cUrl) { return $res }
    $anyAt = @($rows | Select-Object -First 25 | Where-Object { "$($_.$cUpn)" -match '@' }).Count
    if ($anyAt -eq 0) { $res.Concealed = $true; return $res }
    foreach ($r in $rows) {
        $u = "$($r.$cUpn)".Trim().ToLower()
        if (-not $u) { continue }
        if ($Wanted -and -not $Wanted.ContainsKey($u)) { continue }
        $bytes = 0.0
        if ($cUsed) { [void][double]::TryParse("$($r.$cUsed)", [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$bytes) }
        $last = $null
        if ($cAct -and "$($r.$cAct)") { try { $last = [datetime]::Parse("$($r.$cAct)", [Globalization.CultureInfo]::InvariantCulture) } catch {} }
        $files = $null; if ($cFiles) { $f = 0.0; if ([double]::TryParse("$($r.$cFiles)", [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$f)) { $files = $f } }
        $isDel = ($cDel -and "$($r.$cDel)" -eq 'True')
        $entry = [PSCustomObject]@{ Url = "$($r.$cUrl)"; Bytes = $bytes; Last = $last; Files = $files; Deleted = $isDel }
        if (-not $res.Map.ContainsKey($u) -or ($res.Map[$u].Deleted -and -not $isDel)) { $res.Map[$u] = $entry }
    }
    return $res
}

function Get-SpoSiteInfo {
    param([string]$Url)
    try {
        $s = Get-SPOSite -Identity $Url -ErrorAction Stop
        return [PSCustomObject]@{ Found = $true; Url = "$($s.Url)"; UsedGB = ([double]$s.StorageUsageCurrent / 1024); Modified = $s.LastContentModifiedDate; Lock = "$($s.LockState)"; Status = "$($s.Status)"; Error = '' }
    } catch {
        $m = "$($_.Exception.Message)"
        if ($m -match '(?i)cannot get site|does not exist|not found|unable to find|404') { return [PSCustomObject]@{ Found = $false; Error = '' } }
        return [PSCustomObject]@{ Found = $false; Error = ($m -replace '\s+', ' ') }
    }
}

function Merge-OneDriveInfo {
    param($User, $Rep, $Spo, $Drv, [bool]$HaveReport, [bool]$HaveSpo)
    $url = ''; $size = [double]0; $lastAct = ''; $mod = ''; $files = $null; $lock = ''; $src = @()
    if ($Rep -and $Rep.Url) {
        $url = ConvertTo-RootUrl "$($Rep.Url)"; $size = [double][math]::Round($Rep.Bytes / 1GB, 2)
        if ($Rep.Last) { $lastAct = $Rep.Last.ToString('yyyy-MM-dd') }
        if ($null -ne $Rep.Files) { $files = [double]$Rep.Files }
        $src += 'Report'
    }
    if ($Spo -and $Spo.Found) {
        if (-not $url) { $url = ConvertTo-RootUrl "$($Spo.Url)" }
        $size = [double][math]::Round($Spo.UsedGB, 2)
        if ($Spo.Modified) { $mod = Format-Date $Spo.Modified }
        if (-not $lastAct -and $mod) { $lastAct = $mod.Substring(0, 10) }
        $lock = "$($Spo.Lock)"; $src += 'SPO'
    }
    if ($Drv -and $Drv.Url -and -not $url) { $url = ConvertTo-RootUrl "$($Drv.Url)"; $size = [double][math]::Round($Drv.UsedGB, 2); $src += 'Graph' }
    $hasSite = [bool]$url
    $status = "$($User.State)"
    $note = ''
    switch ($User.State) {
        'Not found' {
            if ($hasSite) { $status = 'Deleted user'; $note = 'Account deleted from Entra ID - OneDrive site still exists' }
            else { $note = 'Not in Entra ID and no OneDrive found' }
        }
        'Error' { $status = 'Error'; $note = "Graph error: $($User.Error)" }
        default {
            if ($hasSite) { $note = 'Details loaded' }
            elseif ($HaveReport -or $HaveSpo) { $note = 'No OneDrive found - use 1. PROVISION' }
            else { $note = 'OneDrive not readable - connect SharePoint to see size/last activity' }
        }
    }
    if ($src.Count -gt 0) { $note += " [$($src -join '+')]" }
    return [PSCustomObject]@{
        Name = "$($User.Name)"; Status = $status; Url = $url; SizeGB = $size; Note = $note
        LastActivity = $lastAct; LastSignIn = "$($User.SignIn)"; Modified = $mod
        Files = $files; Lock = $lock; Source = ($src -join '+')
    }
}

function Set-GridRowInfo {
    param($Row, $Info)
    $Row.Cells[1].Value = $Info.Name
    $Row.Cells[3].Value = $Info.Status
    $Row.Cells[4].Value = $Info.Url
    $Row.Cells[5].Value = [double]$Info.SizeGB
    $Row.Cells[6].Value = $Info.Note
    $Row.Cells[7].Value = $Info.LastActivity
    if ($Row.Cells.Count -gt 12) {
        $Row.Cells[8].Value = $Info.LastSignIn
        $Row.Cells[9].Value = $Info.Modified
        if ($null -ne $Info.Files) { $Row.Cells[10].Value = [double]$Info.Files }
        $Row.Cells[11].Value = $Info.Lock
        $Row.Cells[12].Value = $Info.Source
    }
}

function Invoke-EnrichGrid {
    param([string[]]$Upns)
    $rowOf = @{}
    foreach ($r in $script:Grid.Rows) { $k = "$($r.Cells[2].Value)".Trim().ToLower(); if ($k -and -not $rowOf.ContainsKey($k)) { $rowOf[$k] = $r } }
    $list = @($Upns | ForEach-Object { "$_".Trim().ToLower() } | Where-Object { $_ -and $rowOf.ContainsKey($_) } | Select-Object -Unique)
    if ($list.Count -eq 0) { Write-Log 'Nothing to look up.' 'Yellow'; return }
    $script:GridBulk = $true
    try {
        $wanted = @{}; foreach ($u in $list) { $wanted[$u] = $true }
        # 1) usage report (one call for the whole tenant: size + last activity + files)
        $rep = $null; $haveReport = $false
        try {
            Write-Log 'Step 1/4: downloading OneDrive usage report (size + last activity)...' 'Blue'
            $rep = Get-UsageReportMap -Wanted $wanted
            if ($rep.Concealed) { Write-Log "Report names are concealed (Reports setting 'Display concealed user, group and site names'). Untick it in M365 admin center > Settings > Org settings > Reports. Using SharePoint lookup instead." 'Yellow' }
            else { $haveReport = $true; Write-Log "  Report rows: $($rep.Total); matched $($rep.Map.Count) of $($list.Count) user(s)." 'Subtext' }
        } catch { Write-Log "Usage report unavailable: $(Get-ErrText $_)" 'Yellow' }
        # 2) Graph users (+ sign-in)
        Write-Log 'Step 2/4: reading accounts from Entra ID (status, name, sign-in)...' 'Blue'
        $users = Get-GraphUserInfoMap -Upns $list -WantSignIn $true
        $errs = @($users.Values | Where-Object { $_.State -eq 'Error' })
        if ($errs.Count -gt 0) { Write-Log "Graph returned an error for $($errs.Count) user(s). First: $($errs[0].Error)" 'Red' }
        if ($errs.Count -eq $list.Count) { Write-Log 'Graph could not read ANY user - press DISCONNECT then CONNECT and accept the User.Read.All consent.' 'Red' }
        # 3) SharePoint fallback for users missing from the report
        $spo = @{}; $haveSpo = $false
        $need = @($list | Where-Object { -not ($haveReport -and $rep.Map.ContainsKey($_) -and $rep.Map[$_].Url) })
        if ($script:ConnectedSPO -and $need.Count -gt 0) {
            $haveSpo = $true
            $myHost = Get-MyHostFromAdminUrl $TxtUrl.Text
            if (-not $myHost) { Write-Log 'Cannot build the -my.sharepoint.com host from the SPO admin URL - skipping SharePoint lookup.' 'Yellow'; $haveSpo = $false }
            else {
                Write-Log "Step 3/4: SharePoint lookup for $($need.Count) user(s) not in the report..." 'Blue'
                $script:ProgressBar.Maximum = [math]::Max(1, $need.Count); $script:ProgressBar.Value = 0; $n = 0
                # read ALL personal sites once and match by OWNER (finds renamed/odd-URL sites like the old SCAN ALL SPO SITES did)
                $ownerMap = @{}
                try {
                    Write-Log '  Reading all personal sites from SharePoint (match by owner)...' 'Blue'
                    $allSites = @(Get-SPOSite -IncludePersonalSite $true -Limit All -Filter "Url -like '-my.sharepoint.com/personal/'" -ErrorAction Stop)
                    foreach ($st in $allSites) {
                        $ow = "$($st.Owner)"; if ($ow -match '\|(.+@.+)$') { $ow = $Matches[1] }
                        $ow = $ow.Trim().ToLower(); if (-not $ow) { continue }
                        if (-not $ownerMap.ContainsKey($ow) -or [double]$st.StorageUsageCurrent -gt [double]$ownerMap[$ow].StorageUsageCurrent) { $ownerMap[$ow] = $st }
                    }
                    Write-Log "  $($allSites.Count) personal site(s) read, $($ownerMap.Count) distinct owner(s)." 'Subtext'
                } catch { Write-Log "  Owner scan failed, using URL guess only: $(Get-ErrText $_)" 'Yellow' }
                foreach ($u in $need) {
                    if ($script:Cancel) { Write-Log 'Cancelled.' 'Yellow'; break }
                    $n++
                    if ($ownerMap.ContainsKey($u)) {
                        $st = $ownerMap[$u]
                        $spo[$u] = [PSCustomObject]@{ Found = $true; Url = "$($st.Url)"; UsedGB = ([double]$st.StorageUsageCurrent / 1024); Modified = $st.LastContentModifiedDate; Lock = "$($st.LockState)"; Status = "$($st.Status)"; Error = '' }
                        continue
                    }
                    $spo[$u] = Get-SpoSiteInfo -Url (Get-PersonalSiteUrl -Upn $u -MyHost $myHost)
                    $script:ProgressBar.Value = [math]::Min($script:ProgressBar.Maximum, $n)
                    if ($n % 25 -eq 0) { Write-Log "  SharePoint lookup $n of $($need.Count)..." 'Subtext' } else { [System.Windows.Forms.Application]::DoEvents() }
                }
            }
        } else { Write-Log 'Step 3/4: skipped (SharePoint not connected or every user is in the report).' 'Subtext' }
        # 4) Graph drive fallback (only existing users that still have no site)
        $drv = @{}
        $need2 = @($list | Where-Object { $users[$_] -and $users[$_].Id -and -not ($haveReport -and $rep.Map.ContainsKey($_) -and $rep.Map[$_].Url) -and -not ($spo[$_] -and $spo[$_].Found) })
        if ($need2.Count -gt 0) {
            Write-Log "Step 4/4: Graph drive fallback for $($need2.Count) user(s)..." 'Blue'
            for ($i = 0; $i -lt $need2.Count; $i += 20) {
                if ($script:Cancel) { break }
                $chunk = @($need2 | Select-Object -Skip $i -First 20)
                $reqs = @(); $k = 0
                foreach ($u in $chunk) { $reqs += @{ id = "d$k"; method = 'GET'; url = "/users/$($users[$u].Id)/drive" + '?$select=webUrl,quota' }; $k++ }
                $res = Invoke-GraphBatch -Requests $reqs
                $k = 0
                foreach ($u in $chunk) {
                    $r = $res["d$k"]; $k++
                    if ($r -and [int]$r.status -eq 200 -and $r.body.webUrl) {
                        $used = 0.0; if ($r.body.quota -and $null -ne $r.body.quota.used) { $used = [double]$r.body.quota.used }
                        $drv[$u] = [PSCustomObject]@{ Url = "$($r.body.webUrl)"; UsedGB = ($used / 1GB) }
                    }
                }
            }
        } else { Write-Log 'Step 4/4: skipped.' 'Subtext' }
        # merge into the grid
        $cnt = @{ Active = 0; Disabled = 0; Deleted = 0; NotFound = 0; Error = 0; Site = 0; NoSite = 0 }
        $totalGb = [double]0
        foreach ($u in $list) {
            $repEntry = $null; if ($haveReport -and $rep.Map.ContainsKey($u)) { $repEntry = $rep.Map[$u] }
            $info = Merge-OneDriveInfo -User $users[$u] -Rep $repEntry -Spo $spo[$u] -Drv $drv[$u] -HaveReport $haveReport -HaveSpo $haveSpo
            Set-GridRowInfo -Row $rowOf[$u] -Info $info
            switch ($info.Status) { 'Active' { $cnt.Active++ } 'Disabled' { $cnt.Disabled++ } 'Deleted user' { $cnt.Deleted++ } 'Not found' { $cnt.NotFound++ } default { $cnt.Error++ } }
            if ($info.Url) { $cnt.Site++; $totalGb += $info.SizeGB } else { $cnt.NoSite++ }
        }
        Write-Log ("Lookup complete: {0} user(s) | Active {1}, Disabled {2}, Deleted-from-Entra {3}, Not found {4}, Errors {5} | OneDrive found {6} ({7:N2} GB), none {8}" -f $list.Count, $cnt.Active, $cnt.Disabled, $cnt.Deleted, $cnt.NotFound, $cnt.Error, $cnt.Site, $totalGb, $cnt.NoSite) 'Green'
    } finally { $script:GridBulk = $false }
    Update-Stats
}

$BtnImport.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Filter = 'Excel, CSV or text (*.xlsx;*.xls;*.csv;*.txt)|*.xlsx;*.xls;*.csv;*.txt'
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
    $file = $dlg.FileName
    Invoke-Guarded -Name 'Import' -Action {
        Write-Log "Reading $file ..." 'Blue'
        if ($file -match '\.xlsx?$' -and -not $script:HasExcel) { throw 'ImportExcel module not available - save the sheet as CSV.' }
        $Upns = @(Get-UpnsFromFile -Path $file)
        if ($Upns.Count -eq 0) { throw 'No e-mail / UPN column (or Entra object-ID column) was found. A file with only display names cannot be imported.' }
        if ($script:LastImportKind -eq 'ObjectId') {
            Write-Log "File has object IDs (column '$($script:LastUpnColumn)'): resolving $($Upns.Count) ID(s) to UPNs..." 'Blue'
            $Upns = @(Resolve-ObjectIdsToUpns -Ids $Upns)
            if ($script:LastResolveMissing -gt 0) { Write-Log "$($script:LastResolveMissing) object ID(s) no longer exist in Entra ID and were skipped." 'Yellow' }
            if ($Upns.Count -eq 0) { throw 'None of the object IDs could be resolved to a user.' }
        }
        Write-Log "Found $($Upns.Count) unique UPN(s) (column '$($script:LastUpnColumn)')." 'Blue'
        $script:GridBulk = $true
        try {
            $script:Grid.Rows.Clear()
            foreach ($u in $Upns) { [void]$script:Grid.Rows.Add($false, '', $u, 'Checking...', '', 0.0, 'Waiting for lookup...', '') }
        } finally { $script:GridBulk = $false }
        Update-Stats
        Invoke-EnrichGrid -Upns $Upns
        # auto-select imported users that really have a OneDrive site; untick the rest
        $script:GridBulk = $true; $withSite = 0; $noSite = 0
        try {
            foreach ($r in $script:Grid.Rows) {
                if ("$($r.Cells[4].Value)".Trim()) { $r.Cells[0].Value = $true; $withSite++ } else { $r.Cells[0].Value = $false; $noSite++ }
            }
        } finally { $script:GridBulk = $false }
        Update-Stats
        Write-Log "Import done: $withSite user(s) WITH OneDrive are ticked; $noSite user(s) have no OneDrive (unticked, nothing to delete)." 'Green'
    }
})

$BtnRefresh.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    if ($script:Grid.Rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('The grid is empty. Import a list or run a scan first.', 'Refresh details') | Out-Null; return }
    $script:Grid.EndEdit()
    $ticked = @(); $all = @()
    foreach ($r in $script:Grid.Rows) { $u = "$($r.Cells[2].Value)"; $all += $u; if ($r.Cells[0].Value -eq $true) { $ticked += $u } }
    $targets = if ($ticked.Count -gt 0) { $ticked } else { $all }
    Invoke-Guarded -Name 'Refresh details' -Action {
        Write-Log "Refreshing details for $($targets.Count) row(s)..." 'Blue'
        Invoke-EnrichGrid -Upns $targets
    }
})

function Get-ReportCsv {
    param([string]$ReportName)
    $tmp = Join-Path $env:TEMP ("m365rep_{0}.csv" -f ([guid]::NewGuid().ToString('N')))
    try {
        [void](Invoke-Graph -Uri "https://graph.microsoft.com/v1.0/reports/$ReportName" -OutFile $tmp)
        if (-not (Test-Path $tmp)) { throw 'The report returned no file.' }
        return @(Import-Csv -Path $tmp)
    } finally { Remove-Item $tmp -ErrorAction SilentlyContinue }
}
function Get-ColName {
    param($Row, [string]$Pattern)
    return ($Row.PSObject.Properties.Name | Where-Object { $_ -match $Pattern } | Select-Object -First 1)
}

$BtnScanReport.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    if (-not (Show-Confirm -Title 'Scan Usage Report')) { return }
    Invoke-Guarded -Name 'Scan usage report' -Action {
        $minGb = [double]$NumMinGb.Value; $inactive = [int]$NumInactive.Value
        $disabledOnly = [bool]$ChkDisabledOnly.Checked
        Write-Log 'Downloading OneDrive usage report (180 days)...' 'Blue'
        $rows = Get-ReportCsv "getOneDriveUsageAccountDetail(period='D180')"
        if ($rows.Count -eq 0) { throw 'The usage report is empty.' }
        $cUpn = Get-ColName $rows[0] 'Owner Principal Name'; $cName = Get-ColName $rows[0] 'Owner Display Name'
        $cUrl = Get-ColName $rows[0] 'Site URL'; $cUsed = Get-ColName $rows[0] 'Storage Used'
        $cAct = Get-ColName $rows[0] 'Last Activity Date'; $cDel = Get-ColName $rows[0] 'Is Deleted'
        if (-not $cUpn -or -not $cUrl -or -not $cUsed) { throw "Unexpected report columns." }
        if ("$($rows[0].$cUpn)" -notmatch '@') {
            [System.Windows.Forms.MessageBox]::Show("Report names are concealed. Untick 'Display concealed user, group, and site names' in M365 admin center.", 'Names concealed', 'OK', 'Warning') | Out-Null
            Write-Log 'Scan stopped: report names concealed.' 'Red'; return
        }
        $script:Grid.Rows.Clear(); $cut = (Get-Date).AddDays(-$inactive); $added = 0
        foreach ($r in $rows) {
            if ($cDel -and "$($r.$cDel)" -eq 'True') { continue }
            $bytes = 0.0
            [void][double]::TryParse("$($r.$cUsed)", [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$bytes)
            $gb = [double][math]::Round($bytes / 1GB, 2)
            if ($gb -lt $minGb) { continue }
            $last = $null; $lastTxt = ''
            if ($cAct -and "$($r.$cAct)") {
                try { $last = [datetime]::Parse("$($r.$cAct)", [Globalization.CultureInfo]::InvariantCulture); $lastTxt = $last.ToString('yyyy-MM-dd') } catch {}
            }
            if ($inactive -gt 0 -and $last -and $last -gt $cut) { continue }
            [void]$script:Grid.Rows.Add($false, "$($r.$cName)", "$($r.$cUpn)", 'Unknown', (ConvertTo-RootUrl "$($r.$cUrl)"), $gb, '', $lastTxt)
            $added++
        }
        Write-Log "Scan: $added OneDrive(s) match." 'Green'; Update-Stats
        $upns = @(); foreach ($r in $script:Grid.Rows) { $upns += "$($r.Cells[2].Value)" }
        $script:ProgressBar.Maximum = [math]::Max(1, $upns.Count); $script:ProgressBar.Value = 0
        $statusMap = @{}
        for ($i = 0; $i -lt $upns.Count; $i += 20) {
            if ($script:Cancel) { break }
            $chunk = @($upns[$i..([math]::Min($i + 19, $upns.Count - 1))])
            $reqs = @(); $k = 0
            foreach ($u in $chunk) { $reqs += @{ id = "s$k"; method = 'GET'; url = "/users/$([uri]::EscapeDataString($u))" + '?$select=accountEnabled,displayName' }; $k++ }
            $res = Invoke-GraphBatch -Requests $reqs
            $k = 0
            foreach ($u in $chunk) {
                $x = $res["s$k"]; $k++
                if ($x -and [int]$x.status -eq 200) { $statusMap[$u] = $(if ($x.body.accountEnabled -eq $false) { 'Disabled' } else { 'Active' }) }
                elseif ($x -and [int]$x.status -eq 404) { $statusMap[$u] = 'Deleted user' }
            }
            $script:ProgressBar.Value = [math]::Min($script:ProgressBar.Maximum, $i + $chunk.Count)
        }
        $toRemove = @()
        foreach ($r in $script:Grid.Rows) {
            $u = "$($r.Cells[2].Value)"
            if ($statusMap.ContainsKey($u)) { $r.Cells[3].Value = $statusMap[$u] }
            if ($disabledOnly -and $r.Cells[3].Value -notin @('Disabled', 'Deleted user')) { $toRemove += $r }
        }
        foreach ($r in $toRemove) { $script:Grid.Rows.Remove($r) }
        Write-Log "Account status looked up. $($script:Grid.Rows.Count) row(s) shown." 'Green'; Update-Stats
    }
})

# FIX (v4.1): bulk Entra lookup instead of 145 throttled batches; status/name appear within ~1-2 minutes.
$BtnScanSPO.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -SPO -Graph)) { return }
    if (-not (Show-Confirm -Title 'Scan All SPO Sites')) { return }
    Invoke-Guarded -Name 'Scan All SPO Sites' -Action {
        $minGb = [double]$NumMinGb.Value; $disabledOnly = [bool]$ChkDisabledOnly.Checked
        $inactiveDays = [int]$NumInactive.Value; $cutoff = (Get-Date).AddDays(-$inactiveDays)
        Write-Log "Filters: size >= $minGb GB | disabled only = $disabledOnly | last sign-in older than $inactiveDays day(s) (0 = off)" 'Yellow'

        # ---- Step 1: personal sites from SharePoint -------------------------------------
        Write-Log 'Step 1/4: reading OneDrive sites from SharePoint Admin (only sites with storage)...' 'Blue'
        $script:ProgressBar.Style = 'Marquee'
        $sites = @(Get-SPOSite -IncludePersonalSite $true -Limit All -Filter "Url -like '-my.sharepoint.com/personal/'" -ErrorAction Stop | Where-Object { $_.StorageUsageCurrent -gt 0 })
        $script:ProgressBar.Style = 'Continuous'
        Write-Log "  $($sites.Count) personal sites have storage. Applying size filter >= $minGb GB..." 'Subtext'

        $script:GridBulk = $true
        $rowsByUpn = @{}
        try {
            $script:Grid.SuspendLayout()
            $script:Grid.Rows.Clear()
            foreach ($s in $sites) {
                $gb = [double][math]::Round($s.StorageUsageCurrent / 1024, 2)
                if ($gb -lt $minGb) { continue }
                $upn = "$($s.Owner)"
                if ($upn -match '\|(.+@.+)$') { $upn = $Matches[1] }
                $upn = $upn.Trim().ToLower()
                $idx = $script:Grid.Rows.Add($false, '', $upn, 'Checking...', "$($s.Url)", $gb, '', '')
                $row = $script:Grid.Rows[$idx]
                $row.Cells[9].Value = (Format-Date $s.LastContentModifiedDate)
                $row.Cells[11].Value = "$($s.LockState)"
                $row.Cells[12].Value = 'SPO'
                if ($upn) {
                    if (-not $rowsByUpn.ContainsKey($upn)) { $rowsByUpn[$upn] = New-Object System.Collections.ArrayList }
                    [void]$rowsByUpn[$upn].Add($row)
                } else { $row.Cells[3].Value = 'No owner' }
            }
        } finally { $script:Grid.ResumeLayout(); $script:GridBulk = $false }
        Update-Stats
        Write-Log "  $($script:Grid.Rows.Count) site(s) >= $minGb GB, $($rowsByUpn.Count) distinct owner(s)." 'Green'
        if ($script:Grid.Rows.Count -eq 0) { return }

        # ---- Step 2: ONE bulk read of every user in Entra ID ----------------------------
        Write-Log 'Step 2/4: reading ALL users from Entra ID in bulk (a few calls, not hundreds)...' 'Blue'
        $users = Get-GraphPaged -Uri ('https://graph.microsoft.com/v1.0/users?$select=id,displayName,userPrincipalName,mail,accountEnabled,userType&$top=999') -Label 'Users'
        $byUpn = @{}; $byMail = @{}
        foreach ($u in $users) {
            $k = "$($u.userPrincipalName)".Trim().ToLower(); if ($k) { $byUpn[$k] = $u }
            $m = "$($u.mail)".Trim().ToLower();              if ($m -and -not $byMail.ContainsKey($m)) { $byMail[$m] = $u }
        }
        Write-Log "  Loaded $($users.Count) Entra account(s)." 'Green'
        if ($users.Count -eq 0) { throw 'Graph returned 0 users - check the User.Read.All / Directory.Read.All consent.' }

        # ---- Step 3: resolve every row; look up only the few unmatched ones individually -
        Write-Log 'Step 3/4: matching owners to accounts...' 'Blue'
        $unmatched = New-Object System.Collections.ArrayList
        $script:GridBulk = $true
        try {
            foreach ($upn in @($rowsByUpn.Keys)) {
                $u = $null
                if ($byUpn.ContainsKey($upn)) { $u = $byUpn[$upn] } elseif ($byMail.ContainsKey($upn)) { $u = $byMail[$upn] }
                if ($u) {
                    $st = $(if ($u.accountEnabled -eq $false) { 'Disabled' } else { 'Active' })
                    foreach ($row in $rowsByUpn[$upn]) { $row.Cells[3].Value = $st; $row.Cells[1].Value = "$($u.displayName)" }
                } else { [void]$unmatched.Add($upn) }
            }
        } finally { $script:GridBulk = $false }
        Write-Log "  Matched $($rowsByUpn.Count - $unmatched.Count) owner(s); $($unmatched.Count) not in the active user list - checking them individually..." 'Subtext'

        $script:ProgressBar.Maximum = [math]::Max(1, $unmatched.Count); $script:ProgressBar.Value = 0
        $script:GridBulk = $true
        try {
            for ($i = 0; $i -lt $unmatched.Count; $i += 20) {
                if ($script:Cancel) { break }
                $chunk = @($unmatched | Select-Object -Skip $i -First 20)
                $reqs = @(); $k = 0
                foreach ($u in $chunk) { $reqs += @{ id = "s$k"; method = 'GET'; url = "/users/$([uri]::EscapeDataString($u))" + '?$select=accountEnabled,displayName' }; $k++ }
                $res = Invoke-GraphBatch -Requests $reqs
                $k = 0
                foreach ($u in $chunk) {
                    $x = $res["s$k"]; $k++
                    $st = 0; if ($x) { $st = [int]$x.status }
                    foreach ($row in $rowsByUpn[$u]) {
                        if ($st -eq 200) {
                            $row.Cells[3].Value = $(if ($x.body.accountEnabled -eq $false) { 'Disabled' } else { 'Active' })
                            $row.Cells[1].Value = "$($x.body.displayName)"
                        } elseif ($st -eq 404) { $row.Cells[3].Value = 'Deleted user' }
                        else { $row.Cells[3].Value = 'Graph error' }
                    }
                }
                $script:ProgressBar.Value = [math]::Min($script:ProgressBar.Maximum, $i + $chunk.Count)
            }
        } finally { $script:GridBulk = $false }

        # ---- Step 4: filter + sign-in for the survivors ---------------------------------
        $toRemove = @()
        if ($disabledOnly) {
            foreach ($row in $script:Grid.Rows) {
                if ("$($row.Cells[3].Value)" -notin @('Disabled', 'Deleted user')) { $toRemove += $row }
            }
        }
        $script:GridBulk = $true
        try { foreach ($r in $toRemove) { $script:Grid.Rows.Remove($r) } } finally { $script:GridBulk = $false }
        Write-Log "Step 4/4: $($script:Grid.Rows.Count) row(s) left after the status filter." 'Blue'

        $left = @(); foreach ($row in $script:Grid.Rows) { $u = "$($row.Cells[2].Value)"; if ($u -and "$($row.Cells[3].Value)" -ne 'Deleted user') { $left += $u } }
        $left = @($left | Select-Object -Unique)
        if ($left.Count -gt 0 -and $left.Count -le 400 -and -not $script:Cancel) {
            Write-Log "  Reading last sign-in for $($left.Count) account(s)..." 'Blue'
            $info = Get-GraphUserInfoMap -Upns $left -WantSignIn $true
            $dropSignedIn = @()
            $script:GridBulk = $true
            try {
                foreach ($row in $script:Grid.Rows) {
                    $u = "$($row.Cells[2].Value)"
                    if ($info.ContainsKey($u)) {
                        $row.Cells[8].Value = $info[$u].SignIn
                        if ($disabledOnly -and $inactiveDays -gt 0 -and $info[$u].SignIn) {
                            $dt = [datetime]::MinValue
                            if ([datetime]::TryParse($info[$u].SignIn, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$dt) -and $dt -gt $cutoff) { $dropSignedIn += $row }
                        }
                    }
                }
                foreach ($r in $dropSignedIn) { $script:Grid.Rows.Remove($r) }
            } finally { $script:GridBulk = $false }
            if ($dropSignedIn.Count -gt 0) { Write-Log "  Removed $($dropSignedIn.Count) disabled account(s) that signed in within $inactiveDays day(s)." 'Yellow' }
        } elseif ($left.Count -gt 400) { Write-Log '  More than 400 rows - sign-in lookup skipped (use REFRESH DETAILS on the ticked rows).' 'Yellow' }

        $script:GridBulk = $true
        try { foreach ($r in $script:Grid.Rows) { $r.Cells[0].Value = $true } } finally { $script:GridBulk = $false }
        $cDis = 0; $cDel = 0; $cAct = 0
        foreach ($r in $script:Grid.Rows) { switch ("$($r.Cells[3].Value)") { 'Disabled' { $cDis++ } 'Deleted user' { $cDel++ } 'Active' { $cAct++ } } }
        Write-Log "Full SPO scan complete: $($script:Grid.Rows.Count) row(s) (Disabled $cDis, Deleted $cDel, Active $cAct) - all ticked." 'Green'
        Update-Stats
    }
})


# ======================================================================================
# 11. STORAGE CLEANUP - SELECTION + ACTIONS
# ======================================================================================
$ChkSelectAll.Add_CheckedChanged({
    $script:Grid.EndEdit()
    foreach ($Row in $script:Grid.Rows) { if ($Row.Visible) { $Row.Cells[0].Value = $ChkSelectAll.Checked } }
    Update-Stats
})
$script:Grid.Add_CellValueChanged({ param($s, $e) if ($script:GridBulk) { return }; if ($e.ColumnIndex -eq 0) { Update-Stats } })
$script:Grid.Add_CurrentCellDirtyStateChanged({ if ($script:Grid.IsCurrentCellDirty) { [void]$script:Grid.CommitEdit('CurrentCellChange') } })

$BtnSelDisabled.Add_Click({
    $n = 0
    foreach ($Row in $script:Grid.Rows) { if ("$($Row.Cells[3].Value)" -in @('Disabled', 'Deleted user')) { $Row.Cells[0].Value = $true; $n++ } }
    Write-Log "Ticked $n disabled/deleted account row(s)." 'Green'; Update-Stats
})
$BtnRemoveRows.Add_Click({
    $script:Grid.EndEdit()
    $rm = @(); foreach ($Row in $script:Grid.Rows) { if ($Row.Cells[0].Value -eq $true) { $rm += $Row } }
    foreach ($r in $rm) { $script:Grid.Rows.Remove($r) }
    Write-Log "Removed $($rm.Count) row(s) from the grid." 'Yellow'; Update-Stats
})
$BtnCancel.Add_Click({ $script:Cancel = $true; Write-Log 'Cancel requested.' 'Yellow' })
$BtnCopyUrls.Add_Click({
    if ($script:IsProcessing) { return }
    $t = @(Get-SelectedTargets | Where-Object { $_.Url })
    if ($t.Count -gt 0) {
        [System.Windows.Forms.Clipboard]::SetText((($t | ForEach-Object { $_.Url }) -join "`r`n"))
        Write-Log "Copied $($t.Count) URL(s)." 'Green'
    } else { [System.Windows.Forms.MessageBox]::Show('Tick at least one row with a URL.') | Out-Null }
})
$BtnExportCsv.Add_Click({
    if ($script:IsProcessing) { return }
    $data = @(Get-SelectedTargets | ForEach-Object {
        [PSCustomObject]@{
            DisplayName  = $_.Name; UPN = $_.Upn; Status = $_.Status; URL = $_.Url
            SizeGB       = $_.SizeGB; Preflight = $_.Row.Cells[6].Value; LastActivity = $_.Row.Cells[7].Value
            LastSignIn   = $_.Row.Cells[8].Value; SiteModified = $_.Row.Cells[9].Value; Files = $_.Row.Cells[10].Value
            Lock         = $_.Row.Cells[11].Value; Source = $_.Row.Cells[12].Value
        }
    })
    if ($data.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one row first.') | Out-Null; return }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = 'CSV (*.csv)|*.csv'
    $dlg.FileName = "Selected_OneDrives_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    if ($dlg.ShowDialog() -eq 'OK') { $data | Export-Csv $dlg.FileName -NoTypeInformation -Encoding UTF8; Write-Log "Exported $($data.Count) row(s)." 'Green' }
})
$BtnManual1.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -SPO)) { return }
    if (-not (Show-Confirm -Title 'Provision')) { return }
    $t = @(Get-SelectedTargets | Where-Object { -not $_.Url })
    if ($t.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick rows with NO OneDrive (empty URL).') | Out-Null; return }
    Invoke-Guarded -Name 'Provision' -Action {
        Write-Log "Provisioning $($t.Count) OneDrive(s)..." 'Blue'
        $script:ProgressBar.Maximum = $t.Count; $script:ProgressBar.Value = 0
        for ($i = 0; $i -lt $t.Count; $i += 200) {
            $chunk = @($t[$i..([math]::Min($i + 199, $t.Count - 1))])
            try { Request-SPOPersonalSite -UserEmails @($chunk | ForEach-Object { $_.Upn }) -NoWait -ErrorAction Stop; Write-Log "Provisioning requested for $($chunk.Count) user(s)." 'Green' }
            catch { Write-Log "Provision error: $(Get-ErrText $_)" 'Red' }
            $script:ProgressBar.Value = [math]::Min($script:ProgressBar.Maximum, $i + $chunk.Count)
        }
        Write-Log 'Provisioning queued. Wait ~15 min, then re-import.' 'Green'
    }
})
$BtnManual2.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -SPO)) { return }
    if (-not (Show-Confirm -Title 'Grant Admin')) { return }
    $t = @(Get-SelectedTargets | Where-Object { $_.Url })
    if ($t.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one row with a URL.') | Out-Null; return }
    Invoke-Guarded -Name 'Grant admin' -Action {
        Write-Log "Granting site-admin to $($script:AdminUpn) on $($t.Count) site(s)..." 'Blue'
        $script:ProgressBar.Maximum = $t.Count; $script:ProgressBar.Value = 0
        foreach ($x in $t) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            try { Set-SPOUser -Site $x.Url -LoginName $script:AdminUpn -IsSiteCollectionAdmin $true -ErrorAction Stop | Out-Null; Set-PreflightCell $x.Row 'Admin OK' $script:Colors.Green }
            catch { Set-PreflightCell $x.Row ("Admin denied: " + (Get-ErrText $_)) $script:Colors.Red }
        }
        Write-Log 'Grant admin finished.' 'Green'
    }
})

# ======================================================================================
# 11.5 PRESERVATION HOLD LIBRARY (PHL) - SCAN + CLEAN  (Graph API, ticked OneDrives)
# ======================================================================================
function Get-PhlDriveId {
    param([string]$SiteUrl)
    $u = [uri]$SiteUrl
    $site = Invoke-Graph -Uri ("https://graph.microsoft.com/v1.0/sites/{0}:{1}?`$select=id" -f $u.Host, $u.AbsolutePath.TrimEnd('/'))
    $lists = @(Get-GraphPaged -Uri "https://graph.microsoft.com/v1.0/sites/$($site.id)/lists?`$select=id,name,displayName&`$top=200")
    $phl = $lists | Where-Object { "$($_.name)" -eq 'PreservationHoldLibrary' -or "$($_.displayName)" -eq 'Preservation Hold Library' } | Select-Object -First 1
    if (-not $phl) { return '' }
    $d = Invoke-Graph -Uri "https://graph.microsoft.com/v1.0/sites/$($site.id)/lists/$($phl.id)/drive?`$select=id"
    return "$($d.id)"
}
function Get-PhlFiles {
    param([string]$DriveId)
    $all = New-Object System.Collections.ArrayList
    $next = "https://graph.microsoft.com/v1.0/drives/$DriveId/root/delta?`$select=id,name,size,lastModifiedDateTime,file,deleted"
    $page = 0
    while ($next) {
        if ($script:Cancel) { break }
        $r = Invoke-Graph -Uri $next
        $page++
        foreach ($i in @($r.value)) {
            if ($i.file -and -not $i.deleted) {
                $mod = [datetime]::MinValue
                try { $mod = [datetime]"$($i.lastModifiedDateTime)" } catch {}
                [void]$all.Add([PSCustomObject]@{ Id = "$($i.id)"; Name = "$($i.name)"; Size = [double]$i.size; Modified = $mod })
            }
        }
        $next = $r.'@odata.nextLink'
        if ($page % 10 -eq 0) { Write-Log "  ...PHL listing page $page ($($all.Count) files)" 'Subtext' }
        [System.Windows.Forms.Application]::DoEvents()
    }
    return $all
}
function Remove-PhlItems {
    param([string]$DriveId, [object[]]$Items, [bool]$Permanent)
    $ok = 0; $fail = 0; $okBytes = [double]0; $errs = @{}
    for ($i = 0; $i -lt $Items.Count; $i += 20) {
        if ($script:Cancel) { break }
        $chunk = @($Items[$i..([math]::Min($i + 19, $Items.Count - 1))])
        $res = $null
        for ($attempt = 1; $attempt -le 2; $attempt++) {
            $reqs = @(); $n = 0
            foreach ($it in $chunk) {
                $n++
                if ($Permanent) { $reqs += @{ id = "$n"; method = 'POST'; url = "/drives/$DriveId/items/$($it.Id)/permanentDelete"; headers = @{ 'Content-Type' = 'application/json' }; body = @{} } }
                else            { $reqs += @{ id = "$n"; method = 'DELETE'; url = "/drives/$DriveId/items/$($it.Id)" } }
            }
            $res = Invoke-GraphBatch -Requests $reqs
            $good = 0; foreach ($k in $res.Keys) { $st = [int]$res[$k].status; if ($st -ge 200 -and $st -lt 300) { $good++ } }
            if ($Permanent -and $good -eq 0) {
                Write-Log '  permanentDelete not accepted here - falling back to normal delete (recycle bin).' 'Yellow'
                $Permanent = $false; continue
            }
            break
        }
        foreach ($k in $res.Keys) {
            $st = [int]$res[$k].status
            $idx = [int]$k - 1
            if ($st -ge 200 -and $st -lt 300) { $ok++; if ($idx -ge 0 -and $idx -lt $chunk.Count) { $okBytes += [double]$chunk[$idx].Size } }
            else {
                $fail++
                $msg = "HTTP $st"
                try { if ($res[$k].body.error) { $msg = "$($res[$k].body.error.code): $($res[$k].body.error.message)" } } catch {}
                $msg = ($msg -replace '\s+', ' ')
                if ($errs.ContainsKey($msg)) { $errs[$msg]++ } else { $errs[$msg] = 1 }
            }
        }
        $done = [math]::Min($i + 20, $Items.Count)
        if (($i / 20) % 25 -eq 0) { Write-Log "  ...deleted $ok / $($Items.Count) (failed $fail)" 'Subtext' }
        [System.Windows.Forms.Application]::DoEvents()
    }
    $top = ''
    if ($errs.Count -gt 0) { $e = $errs.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 1; $top = "$($e.Key) (x$($e.Value))" }
    return [PSCustomObject]@{ Ok = $ok; Fail = $fail; OkBytes = $okBytes; TopError = $top }
}
function Invoke-PhlRun {
    param([bool]$Delete)
    $sim  = [bool]$ChkSim.Checked
    $days = [int]$NumPhlDays.Value
    $perm = [bool]$ChkPhlPerm.Checked
    $cutoff = (Get-Date).AddDays(-$days)
    $targets = @(Get-SelectedTargets | Where-Object { $_.Url })
    Request-GraphScope -Extra @('Sites.ReadWrite.All', $script:ScopeFilesRW)
    $mode = 'SCAN'; if ($Delete) { if ($sim) { $mode = 'SIMULATION' } else { $mode = 'DELETE' } }
    Write-Log "=== PHL $mode : $($targets.Count) OneDrive(s), preserved copies older than $days day(s) ===" 'Blue'
    $script:ProgressBar.Maximum = [math]::Max(1, $targets.Count); $script:ProgressBar.Value = 0
    $sumAll = [double]0; $sumOld = [double]0; $sumFreed = [double]0
    foreach ($t in $targets) {
        if ($script:Cancel) { break }
        $script:ProgressBar.Value = [math]::Min($script:ProgressBar.Maximum, $script:ProgressBar.Value + 1)
        Write-Log "PHL: $($t.Upn) ..." 'Blue'
        try {
            $driveId = Get-PhlDriveId -SiteUrl $t.Url
            if (-not $driveId) {
                Set-PreflightCell $t.Row 'PHL: library not found / not exposed' $script:Colors.Yellow
                Add-Result -Target $t -Result 'PHL-NOTFOUND' -Detail 'Preservation Hold Library not returned by Graph for this site.'
                continue
            }
            $files = @(Get-PhlFiles -DriveId $driveId)
            $old   = @($files | Where-Object { $_.Modified -lt $cutoff })
            $bAll  = [double](($files | Measure-Object -Property Size -Sum).Sum)
            $bOld  = [double](($old   | Measure-Object -Property Size -Sum).Sum)
            $gbAll = [math]::Round($bAll / 1GB, 2); $gbOld = [math]::Round($bOld / 1GB, 2)
            $sumAll += $gbAll; $sumOld += $gbOld
            $info = "PHL: $($files.Count) files / $gbAll GB ($($old.Count) files / $gbOld GB older than $days d)"
            Write-Log "  $info" 'Subtext'
            if (-not $Delete) {
                Set-PreflightCell $t.Row $info $script:Colors.Yellow
                Add-Result -Target $t -Result 'PHL-SCAN' -Detail $info
                continue
            }
            if ($old.Count -eq 0) {
                Set-PreflightCell $t.Row "PHL: nothing older than $days d" $script:Colors.Green
                Add-Result -Target $t -Result 'PHL-NOTHING' -Detail $info
                continue
            }
            if ($sim) {
                Set-PreflightCell $t.Row "SIM: would delete $($old.Count) files / $gbOld GB from PHL" $script:Colors.Yellow
                Add-Result -Target $t -Result 'PHL-SIMULATED' -Detail "Would delete $($old.Count) files / $gbOld GB"
                continue
            }
            $r = Remove-PhlItems -DriveId $driveId -Items $old -Permanent $perm
            $gbFreed = [math]::Round($r.OkBytes / 1GB, 2)
            $sumFreed += $gbFreed; $script:TotalFreed += $gbFreed
            $txt = "PHL: deleted $($r.Ok) files / $gbFreed GB"
            $col = $script:Colors.Green
            if ($r.Fail -gt 0) {
                $txt += ", $($r.Fail) refused ($($r.TopError))"; $col = $script:Colors.Yellow
                Write-Log "  $($r.Fail) item(s) refused: $($r.TopError) - a hold or retention rule is probably still active on them." 'Yellow'
            }
            Set-PreflightCell $t.Row $txt $col
            Write-Log "  $txt" $(if ($r.Fail -gt 0) { 'Yellow' } else { 'Green' })
            Add-Result -Target $t -Result 'PHL-DELETED' -Detail $txt
        } catch {
            $m = Get-ErrText $_
            $hint = ''
            if ($m -match '(?i)403|forbidden|access denied|accessDenied|unauthorized') { $hint = ' - press 2. GRANT ADMIN for this row first' }
            Set-PreflightCell $t.Row ("PHL error: " + $m + $hint) $script:Colors.Red
            Write-Log "  PHL error for $($t.Upn): $m$hint" 'Red'
            Add-Result -Target $t -Result 'PHL-ERROR' -Detail $m
        }
    }
    $sumFmt = "all PHL: $([math]::Round($sumAll,2)) GB, older than ${days}d: $([math]::Round($sumOld,2)) GB"
    if ($Delete -and -not $sim) { $sumFmt += ", freed: $([math]::Round($sumFreed,2)) GB" }
    Write-Log "=== PHL $mode finished - $sumFmt ===" 'Green'
    if ($Delete -and -not $sim -and -not $perm) { Write-Log 'Items went to the recycle bin - empty first/second-stage bins (or run Tab 6 tools) to release the quota.' 'Yellow' }
    if ($Delete -and -not $sim) { Write-Log 'Storage numbers in SharePoint/Graph can lag several hours behind the deletion.' 'Subtext' }
}
$BtnPhlScan.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $t = @(Get-SelectedTargets | Where-Object { $_.Url })
    if ($t.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one OneDrive row with a URL.') | Out-Null; return }
    Invoke-Guarded -Name 'PHL scan' -Action { Invoke-PhlRun -Delete $false }
})
$BtnPhlClean.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $t = @(Get-SelectedTargets | Where-Object { $_.Url })
    if ($t.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one OneDrive row with a URL.') | Out-Null; return }
    if (-not (Show-Confirm -Title 'PHL Clean')) { return }
    Invoke-Guarded -Name 'PHL clean' -Action { Invoke-PhlRun -Delete $true }
})

# ======================================================================================
# 12. PHASE 1 - EXCLUSION ENGINE
# ======================================================================================
function ConvertTo-LocUrl { param($x)
    if ($null -eq $x) { return '' }
    if ($x -is [string]) { return $x.Trim() }
    if ($x.PSObject.Properties['Name'] -and $x.Name) { return "$($x.Name)".Trim() }
    return "$x".Trim()
}
function Get-PolicyNames { return @("$($TxtPolicies.Text)" -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
function Get-LocCandidates { param($x)
    $c = @()
    if ($null -eq $x) { return @() }
    if ($x -is [string]) { $c += $x }
    else {
        foreach ($p in 'Name', 'DisplayName', 'Url', 'Identity', 'Id') { try { $v = $x.$p; if ($v) { $c += "$v" } } catch {} }
        $c += "$x"
    }
    return @($c | ForEach-Object { "$_".Trim() } | Where-Object { $_ } | Select-Object -Unique)
}
function Get-SlugFromText { param([string]$v)
    if ($v -match '/personal/([^/\s?#]+)') { try { return [uri]::UnescapeDataString($Matches[1]).ToLower() } catch { return $Matches[1].ToLower() } }
    if ($v -match '^[^\s@/]+@[^\s@/]+\.[^\s@/]+$') { return ($v.Trim().ToLower() -replace '[^a-z0-9\-]', '_') }
    return ''
}
$script:ExclSlugs = @{}
$script:ExclInfo  = @{}
function Get-ExclusionMap { param([string[]]$Names)
    $map = [ordered]@{}
    $script:ExclSlugs = @{}; $script:ExclInfo = @{}
    foreach ($n in $Names) {
        if (-not $n) { continue }
        $p = Get-RetentionCompliancePolicy -Identity $n -DistributionDetail -ErrorAction Stop
        $h = @{}; $sl = @{}; $raw = @()
        foreach ($x in @($p.OneDriveLocationException)) {
            $u = ConvertTo-LocUrl $x
            if ($u) { $h[$u.TrimEnd('/').ToLower()] = $u }
            foreach ($c in @(Get-LocCandidates $x)) {
                $sl['k:' + $c.TrimEnd('/').ToLower()] = $true
                $sg = Get-SlugFromText $c
                if ($sg) { $sl['s:' + $sg] = $true }
            }
            if ($raw.Count -lt 3) { $raw += , $x }
        }
        $map[$n] = $h; $script:ExclSlugs[$n] = $sl
        $script:ExclInfo[$n] = [PSCustomObject]@{
            Status = "$($p.DistributionStatus)"; Enabled = "$($p.Enabled)"
            Location = (@($p.OneDriveLocation | ForEach-Object { ConvertTo-LocUrl $_ }) -join ', ')
            Total = @($p.OneDriveLocationException).Count; Raw = $raw
        }
    }
    return $map
}
function Test-InExclusionMap { param($Map, [string]$Policy, [string]$Url)
    $k = "$Url".TrimEnd('/').ToLower()
    if ($null -eq $Map -or $null -eq $Map[$Policy]) { return $false }
    if ($Map[$Policy].ContainsKey($k)) { return $true }
    $sl = $script:ExclSlugs[$Policy]
    if ($sl) {
        if ($sl.ContainsKey('k:' + $k)) { return $true }
        $sg = Get-SlugFromText $Url
        if ($sg -and $sl.ContainsKey('s:' + $sg)) { return $true }
    }
    return $false
}
function Test-FullyExcluded { param($Map, [string]$Url)
    if ($null -eq $Map) { return $false }
    foreach ($n in $Map.Keys) { if (-not (Test-InExclusionMap -Map $Map -Policy $n -Url $Url)) { return $false } }
    return ($Map.Count -gt 0)
}
function Get-ExclusionDiagnostic { param([string[]]$Names, [string[]]$Urls)
    $L = New-Object System.Collections.ArrayList
    $map = Get-ExclusionMap -Names $Names
    $minFree = [int]::MaxValue
    foreach ($n in $map.Keys) {
        $i = $script:ExclInfo[$n]
        [void]$L.Add("Policy '$n': enabled=$($i.Enabled), OneDriveLocation=[$($i.Location)], exclusions=$($i.Total)/$($script:ExclLimit), distribution=$($i.Status)")
        if ($i.Location -notmatch '(?i)\bAll\b') { [void]$L.Add("  WARNING: exclusions only work when the policy's OneDrive location is All. Current: [$($i.Location)].") }
        if ($i.Total -ge $script:ExclLimit) { [void]$L.Add("  WARNING: policy is FULL ($($i.Total)/$($script:ExclLimit)). Microsoft allows 100 OneDrive accounts per policy - run CLEAN EXCLUSIONS before adding more.") }
        if ($i.Status -and $i.Status -notmatch '^(?i)success$') { [void]$L.Add("  WARNING: distribution status is '$($i.Status)'. Wait for Success (or fix the error) - exclusions are not effective until the policy is distributed.") }
        $free = $script:ExclLimit - $i.Total; if ($free -lt $minFree) { $minFree = $free }
        foreach ($r in @($i.Raw)) { [void]$L.Add("  sample entry: type=$($r.GetType().Name) text=[$("$r")]") }
    }
    $exact = 0; $slugOnly = 0; $none = 0; $noneUrls = @()
    foreach ($u in @($Urls)) {
        $k = "$u".TrimEnd('/').ToLower(); $allExact = $true; $allAny = $true
        foreach ($n in $map.Keys) {
            if (-not $map[$n].ContainsKey($k)) { $allExact = $false }
            if (-not (Test-InExclusionMap -Map $map -Policy $n -Url $u)) { $allAny = $false }
        }
        if ($map.Count -gt 0 -and $allExact) { $exact++ } elseif ($map.Count -gt 0 -and $allAny) { $slugOnly++ } else { $none++; $noneUrls += $u }
    }
    [void]$L.Add("Ticked sites: $(@($Urls).Count) | excluded (exact URL) $exact | excluded (matched by account name) $slugOnly | NOT excluded $none")
    if ($slugOnly -gt 0) { [void]$L.Add("  Note: $slugOnly site(s) are excluded but listed in a different format than the grid URL. They are now treated as excluded.") }
    if ($none -gt 0) {
        if ($minFree -eq [int]::MaxValue) { $minFree = 0 }
        [void]$L.Add("  $none site(s) really are not in the exclusion list. PHASE 1 can add at most $([math]::Max(0, $minFree)) now (limit $($script:ExclLimit) per policy); the rest need further waves after purge + CLEAN EXCLUSIONS.")
        foreach ($x in ($noneUrls | Select-Object -First 5)) { [void]$L.Add("  not excluded: $x") }
    }
    return [PSCustomObject]@{ Lines = @($L); Exact = $exact; SlugOnly = $slugOnly; None = $none; NoneUrls = $noneUrls; MinFree = $minFree }
}
function Get-DeletedSiteSafe { param([string]$Url)
    try { return (Get-SPODeletedSite -Identity $Url -IncludePersonalSite -ErrorAction Stop) }
    catch {
        if ("$($_.Exception.Message)" -match 'IncludePersonalSite|parameter') {
            try { return (Get-SPODeletedSite -Identity $Url -ErrorAction Stop) } catch { return $null }
        }
        return $null
    }
}
function Get-PreflightResult { param([string]$Url, $Map)
    if ($null -eq $Map) { $Map = New-Object System.Collections.Specialized.OrderedDictionary }
    $r = [PSCustomObject]@{ Url=$Url; Exists=$false; LockState=''; ArchiveStatus=''; InRecycleBin=$false; Excluded=$false; MissingOn=@(); CanDelete=$false; Reason='' }
    if (-not $Url) { $r.Reason = 'No OneDrive URL'; return $r }
    try { $site = Get-SPOSite -Identity $Url -ErrorAction Stop; if ($site) { $r.Exists = $true; $r.LockState = "$($site.LockState)"; $r.ArchiveStatus = "$($site.ArchiveStatus)" } } catch {}
    if (Get-DeletedSiteSafe $Url) { $r.InRecycleBin = $true }
    $missing = @()
    foreach ($n in $Map.Keys) { if (-not (Test-InExclusionMap -Map $Map -Policy $n -Url $Url)) { $missing += $n } }
    $noPolicies = ($Map.Count -eq 0)
    $r.MissingOn = $missing; $r.Excluded = ($noPolicies -or $missing.Count -eq 0)
    if ($r.InRecycleBin) {
        if ($r.Excluded) { $r.CanDelete = $true; $r.Reason = $(if ($noPolicies) { 'In recycle bin (no OneDrive policy) - can purge' } else { 'In recycle bin + excluded - can purge' }) }
        else { $r.Reason = 'In recycle bin but NOT excluded from: ' + ($missing -join ', ') }
    } elseif ($r.Exists) {
        if ($r.ArchiveStatus -and $r.ArchiveStatus -ne 'None' -and $r.ArchiveStatus -ne 'NotArchived') { $r.Reason = "Site archived ($($r.ArchiveStatus))" }
        elseif ($r.Excluded) { $r.CanDelete = $true; $r.Reason = $(if ($noPolicies) { 'Live (no OneDrive policy) - will soft-delete and purge' } else { 'Live + excluded - will soft-delete and purge' }) }
        else {
            $cnt = (($missing | ForEach-Object { $mm = $Map[$_]; $c0 = 0; if ($mm) { $c0 = $mm.Count }; "$c0/$($script:ExclLimit)" }) -join ',')
            $fullTag = ''; if (@($missing | Where-Object { $Map[$_] -and $Map[$_].Count -ge $script:ExclLimit }).Count -gt 0) { $fullTag = ' FULL' }
            $r.Reason = "NOT excluded [slots $cnt$fullTag] from: " + ($missing -join ', ') + ' (run Phase 1)'
        }
    } else { $r.Reason = 'Site not found in SPO' }
    return $r
}

$BtnAuto1.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Purview)) { return }
    if (-not (Show-Confirm -Title 'Phase 1: Exclude')) { return }
    $targets = @(Get-SelectedTargets | Where-Object { $_.Url })
    if ($targets.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one row with a OneDrive URL.') | Out-Null; return }
    $names = @(Get-PolicyNames)
    if ($names.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Retention policy list is empty. Press DETECT.') | Out-Null; return }
    Invoke-Guarded -Name 'Phase 1' -Action {
        Write-Log '=== PHASE 1: EXCLUSION ENGINE (wave mode) ===' 'Blue'
        $map = Get-ExclusionMap -Names $names; $slots = [int]::MaxValue
        foreach ($n in $map.Keys) {
            $free = $script:ExclLimit - $map[$n].Count
            Write-Log ("Policy '{0}': {1}/{2} exclusions, {3} free slot(s)." -f $n, $map[$n].Count, $script:ExclLimit, $free) 'Yellow'
            if ($free -lt $slots) { $slots = $free }
        }
        $need = @($targets | Where-Object { -not (Test-FullyExcluded -Map $map -Url $_.Url) })
        $already = $targets.Count - $need.Count
        if ($already -gt 0) { Write-Log "$already site(s) already excluded." 'Green' }
        if ($need.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show("All selected sites are already excluded.", 'Nothing to do') | Out-Null; return }
        if ($slots -le 0) { [System.Windows.Forms.MessageBox]::Show("At least one policy is full. Run CLEAN EXCLUSIONS first.", 'No free slots') | Out-Null; return }
        $wave = @($need | Select-Object -First $slots); $later = $need.Count - $wave.Count
        $msg = "Exclude $($wave.Count) site(s) from $($names.Count) polic$(if ($names.Count -eq 1) {'y'} else {'ies'}):`n`n" + (($names | ForEach-Object { " - $_" }) -join "`n")
        if ($later -gt 0) { $msg += "`n`n$later site(s) do not fit in this wave." }
        $msg += "`n`nProceed?"
        if ([System.Windows.Forms.MessageBox]::Show($msg, 'Confirm Phase 1', 'YesNo', 'Question') -ne 'Yes') { Write-Log 'Phase 1 cancelled.' 'Yellow'; return }
        foreach ($n in $names) {
            $toAdd = @($wave | Where-Object { -not (Test-InExclusionMap -Map $map -Policy $n -Url $_.Url) } | ForEach-Object { $_.Url })
            if ($toAdd.Count -eq 0) { continue }
            try { Write-Log "Adding $($toAdd.Count) exclusion(s) to '$n'..." 'Blue'; Set-RetentionCompliancePolicy -Identity $n -AddOneDriveLocationException $toAdd -Force -ErrorAction Stop }
            catch { Write-Log "FAILED on '$n': $(Get-ErrText $_)" 'Red' }
        }
        Start-Sleep -Seconds 3
        $map2 = Get-ExclusionMap -Names $names; $done = 0
        foreach ($x in $wave) {
            if (Test-FullyExcluded -Map $map2 -Url $x.Url) { $done++; Set-PreflightCell $x.Row 'Excluded - wait for lock release' $script:Colors.Yellow }
            else { Set-PreflightCell $x.Row 'Exclusion NOT applied' $script:Colors.Red }
        }
        Write-Log "=== PHASE 1 COMPLETE: $done of $($wave.Count) verified ===" 'Green'
        [System.Windows.Forms.MessageBox]::Show("Phase 1 finished.`nVerified: $done of $($wave.Count)`nWaiting: $later", 'Phase 1') | Out-Null
    }
})

# ======================================================================================
# 13. PREFLIGHT + SAFE PURGE + FORCE SYNC
# ======================================================================================
$BtnDiagExcl.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Purview)) { return }
    $names = @(Get-PolicyNames)
    if ($names.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Retention policy list is empty. Press DETECT.') | Out-Null; return }
    $urls = @(Get-SelectedTargets | Where-Object { $_.Url } | ForEach-Object { $_.Url })
    Invoke-Guarded -Name 'Diagnose exclusions' -Action {
        Write-Log '=== DIAGNOSE EXCLUSIONS (read-only) ===' 'Blue'
        $d = Get-ExclusionDiagnostic -Names $names -Urls $urls
        foreach ($ln in $d.Lines) { Write-Log $ln $(if ($ln -match 'WARNING') { 'Yellow' } elseif ($ln -match 'NOT excluded') { 'Red' } else { 'Subtext' }) }
        $txt = (($d.Lines | Where-Object { $_ -notmatch '^\s+sample entry' }) -join "`n")
        [System.Windows.Forms.MessageBox]::Show($txt, 'Exclusion diagnostic') | Out-Null
    }
})

$BtnPreflight.Add_Click({
    if ($script:IsProcessing) { return }
    $namesChk = @(Get-PolicyNames)
    if ($namesChk.Count -gt 0) { if (-not (Require-Services -SPO -Purview)) { return } }
    else { if (-not (Require-Services -SPO)) { return } }
    if (-not (Show-Confirm -Title 'Check Preflight')) { return }
    $all = @(Get-SelectedTargets)
    if ($all.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one row first.') | Out-Null; return }
    $targets = @($all | Where-Object { $_.Url })
    $noUrl = $all.Count - $targets.Count
    if ($targets.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('None of the ticked rows has a OneDrive URL (nothing to delete).') | Out-Null; return }
    Invoke-Guarded -Name 'Preflight' -Action {
        Write-Log '=== PREFLIGHT: READ-ONLY ===' 'Yellow'
        if ($noUrl -gt 0) { Write-Log "$noUrl ticked row(s) have no OneDrive - skipped." 'Subtext' }
        $names = @(Get-PolicyNames | Where-Object { $_ })
        $map = New-Object System.Collections.Specialized.OrderedDictionary
        if ($names.Count -gt 0) { $mm = Get-ExclusionMap -Names $names; foreach ($k in @($mm.Keys)) { $map[$k] = $mm[$k] } }
        else { Write-Log 'No retention policy listed - exclusion check skipped.' 'Subtext' }
        $script:ProgressBar.Maximum = [math]::Max(1, $targets.Count); $script:ProgressBar.Value = 0
        $ok = 0; $blocked = 0
        foreach ($t in $targets) {
            if ($script:Cancel) { Write-Log 'Preflight cancelled.' 'Yellow'; break }
            $script:ProgressBar.Value = [math]::Min($script:ProgressBar.Maximum, $script:ProgressBar.Value + 1)
            try {
                $pf = Get-PreflightResult -Url $t.Url -Map $map
                Set-PreflightCell $t.Row $pf.Reason $(if ($pf.CanDelete) { $script:Colors.Green } else { $script:Colors.Red })
                if ($pf.CanDelete) { $ok++ } else { $blocked++ }
                Write-Log ("[{0}] {1} -> {2}" -f $(if ($pf.CanDelete) { 'OK   ' } else { 'BLOCK' }), $t.Url, $pf.Reason) $(if ($pf.CanDelete) { 'Green' } else { 'Red' })
            } catch {
                $blocked++
                Set-PreflightCell $t.Row ("Error: " + (Get-ErrText $_)) $script:Colors.Red
                Write-Log ("[ERROR] {0} -> {1}" -f $t.Url, (Get-ErrText $_)) 'Red'
                try { Add-Content -Path $script:LogFile -Value ("   AT: " + $_.InvocationInfo.PositionMessage) -ErrorAction SilentlyContinue } catch {}
            }
        }
        Write-Log "=== PREFLIGHT DONE: $ok deletable, $blocked blocked ===" 'Yellow'
        [System.Windows.Forms.MessageBox]::Show("Deletable: $ok`nBlocked:   $blocked", 'Preflight') | Out-Null
    }
})

function Add-Result {
    param($Target, [string]$Result, [string]$Detail)
    [void]$script:Results.Add([PSCustomObject]@{
        Timestamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); DisplayName = $Target.Name; UPN = $Target.Upn
        AccountStatus = $Target.Status; Url = $Target.Url; SizeGB = $Target.SizeGB
        Result = $Result; Detail = $Detail; Simulation = [bool]$ChkSim.Checked
    })
}

$BtnSafePurge.Add_Click({
    if ($script:IsProcessing) { return }
    $namesChk = @(Get-PolicyNames)
    if ($namesChk.Count -gt 0) { if (-not (Require-Services -SPO -Purview)) { return } }
    else { if (-not (Require-Services -SPO)) { return } }
    if (-not (Show-Confirm -Title 'Safe Purge')) { return }
    $targets = @(Get-SelectedTargets | Where-Object { $_.Url })
    if ($targets.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one row with a URL.') | Out-Null; return }
    $names = @(Get-PolicyNames); $sim = [bool]$ChkSim.Checked
    Invoke-Guarded -Name 'Safe purge' -Action {
        Write-Log $(if ($sim) { '=== SAFE PURGE (SIMULATION) ===' } else { '=== SAFE PURGE STARTED ===' }) 'Red'
        $names = @(Get-PolicyNames | Where-Object { $_ })
$map = New-Object System.Collections.Specialized.OrderedDictionary
        if ($names.Count -gt 0) { $mm = Get-ExclusionMap -Names $names; foreach ($k in @($mm.Keys)) { $map[$k] = $mm[$k] } }
        $deletable = @(); $blocked = @()
        $script:ProgressBar.Maximum = $targets.Count; $script:ProgressBar.Value = 0
        foreach ($t in $targets) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            $pf = Get-PreflightResult -Url $t.Url -Map $map
            Set-PreflightCell $t.Row $pf.Reason $(if ($pf.CanDelete) { $script:Colors.Green } else { $script:Colors.Red })
            if ($pf.CanDelete) { $deletable += [PSCustomObject]@{ Target = $t; Pf = $pf } }
            else { $blocked += [PSCustomObject]@{ Target = $t; Pf = $pf }; Add-Result $t 'Skipped' $pf.Reason }
        }
        Write-Log "Preflight: $($deletable.Count) deletable, $($blocked.Count) blocked." 'Yellow'
        if ($script:Cancel) { Write-Log 'Cancelled during preflight.' 'Yellow'; return }
        if ($deletable.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Nothing is safe to delete.', 'Nothing deletable', 'OK', 'Warning') | Out-Null; return }
        $active = @($deletable | Where-Object { $_.Target.Status -eq 'Active' })
        $totalGb = [double](($deletable | ForEach-Object { $_.Target.SizeGB } | Measure-Object -Sum).Sum)
        $preview = ($deletable | Select-Object -First 8 | ForEach-Object { " - $($_.Target.Upn)  ($($_.Target.SizeGB) GB, $($_.Target.Status))" }) -join "`n"
        if ($deletable.Count -gt 8) { $preview += "`n ... and $($deletable.Count - 8) more" }
        $warn = ''; if ($active.Count -gt 0) { $warn = "`n`nWARNING: $($active.Count) belong to ACTIVE users." }
        $head = if ($sim) { 'SIMULATION - nothing will be changed.' } else { 'This PERMANENTLY deletes data.' }
        $ans = [System.Windows.Forms.MessageBox]::Show("$head`n`n$($deletable.Count) OneDrive(s), about $($totalGb.ToString('N2')) GB:`n`n$preview$warn`n`nProceed?", 'Confirm Safe Purge', 'YesNo', 'Warning')
        if ($ans -ne 'Yes') { Write-Log 'User cancelled.' 'Yellow'; return }
        if (-not $sim) {
            $typed = Show-Input -Title 'Type PURGE to confirm' -Message "Type  PURGE  to permanently delete $($deletable.Count) OneDrive(s)."
            if ($typed -cne 'PURGE') { Write-Log 'Confirmation not entered - aborted.' 'Yellow'; return }
        }
        $script:ProgressBar.Maximum = $deletable.Count; $script:ProgressBar.Value = 0
        $ok = 0; $fail = 0
        foreach ($item in $deletable) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            $t = $item.Target; $pf = $item.Pf; $url = $t.Url
            Write-Log "--- $url ---" 'Blue'
            if ($sim) { Write-Log "[SIMULATION] would purge $url ($($t.SizeGB) GB)" 'Yellow'; Set-PreflightCell $t.Row 'Simulation: would purge' $script:Colors.Yellow; Add-Result $t 'Simulated' 'No change made'; $ok++; continue }
            try {
                if ($pf.LockState -and $pf.LockState -ne 'Unlock') { Set-SPOSite -Identity $url -LockState Unlock -ErrorAction Stop }
               if (-not $pf.InRecycleBin) {
    try { Remove-SPOSite -Identity $url -NoWait -Confirm:$false -ErrorAction Stop }
    catch {
        if ((Get-ErrText $_) -match 'maximum file storage limit') {
            Write-Log "  Quota exceeded - raising quota and retrying: $url" 'Yellow'
            try { Set-SPOSite -Identity $url -StorageQuota 5242880 -StorageQuotaWarningLevel 5000000 -ErrorAction Stop }
            catch { throw ("STEP raise-quota failed: " + (Get-ErrText $_)) }
            Start-Sleep -Seconds 5
            try { Remove-SPOSite -Identity $url -NoWait -Confirm:$false -ErrorAction Stop }
            catch { throw ("STEP delete-after-quota-raise failed: " + (Get-ErrText $_)) }
        } else { throw }
    }
}
$deleted = $null

                $deleted = $null
                for ($i = 1; $i -le 30; $i++) { Sleep-Ui 4; if ($script:Cancel) { break }; $deleted = Get-DeletedSiteSafe $url; if ($deleted) { break } }
                if (-not $deleted) { Set-PreflightCell $t.Row 'Soft-deleted, purge skipped' $script:Colors.Orange; Add-Result $t 'Partial' 'Not in recycle bin'; $fail++; continue }
                Remove-SPODeletedSite -Identity $url -Confirm:$false -ErrorAction Stop; Sleep-Ui 3
                if (Get-DeletedSiteSafe $url) { Set-PreflightCell $t.Row 'Purge unverified' $script:Colors.Orange; Add-Result $t 'Partial' 'Still listed'; $fail++; continue }
                $script:TotalFreed += $t.SizeGB
                Write-Log "SUCCESS: $url purged ($($t.SizeGB) GB)." 'Green'
                Add-Result $t 'Purged' 'Verified gone'; $script:Grid.Rows.Remove($t.Row); $ok++
            } catch {
                $m = Get-ErrText $_
                Write-Log "FAILED on ${url}: $m" 'Red'
                Set-PreflightCell $t.Row "Failed: $m" $script:Colors.Red
                Add-Result $t 'Failed' $m; $fail++
            }
            Update-Stats
        }
        $auditFile = Join-Path $script:LogDir ("PurgeAudit_{0}.csv" -f (Get-Date -Format 'yyyyMMdd'))
        try { $script:Results | Export-Csv -Path $auditFile -NoTypeInformation -Encoding UTF8; Write-Log "Audit saved: $auditFile" 'Green' } catch {}
        Write-Log "=== SAFE PURGE COMPLETE: $ok succeeded, $fail failed, $($blocked.Count) skipped ===" 'Green'
        [System.Windows.Forms.MessageBox]::Show("Succeeded: $ok`nFailed: $fail`nSkipped: $($blocked.Count)`nReclaimed: $($script:TotalFreed.ToString('N2')) GB`nAudit: $auditFile", 'Safe Purge') | Out-Null
    }
})

# ======================================================================================
# 13.5 FORCE SYNC - verify deletion replicated + refresh storage numbers
# ======================================================================================
$BtnForceSync.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -SPO)) { return }
    if (-not (Show-Confirm -Title 'Force Sync')) { return }
    $targets = @(Get-SelectedTargets | Where-Object { $_.Url })
    if ($targets.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one row with a URL first.') | Out-Null; return }
    Invoke-Guarded -Name 'Force Sync' -Action {
        Write-Log '=== FORCE SYNC: verifying deletion replication ===' 'Yellow'
        $results = New-Object System.Collections.ArrayList
        $script:ProgressBar.Maximum = $targets.Count; $script:ProgressBar.Value = 0
        foreach ($t in $targets) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            $url = $t.Url; Write-Log "--- $url ---" 'Blue'
            $active = $false
            try { if (Get-SPOSite -Identity $url -ErrorAction Stop) { $active = $true } } catch {}
            $inBin = $false; if (Get-DeletedSiteSafe $url) { $inBin = $true }
            $state = ''
            if ($active) {
                $state = 'Still active'; Set-PreflightCell $t.Row 'Still active - replication pending' $script:Colors.Orange
                Add-Result $t 'ForceSync-Pending' 'Still active in SPO'; Write-Log '  Still active in SPO' 'Orange'
            } elseif ($inBin) {
                $state = 'In recycle bin'; Set-PreflightCell $t.Row 'In recycle bin - purge pending' $script:Colors.Orange
                Add-Result $t 'ForceSync-Pending' 'Still in recycle bin'; Write-Log '  Still in recycle bin' 'Orange'
            } else {
                $state = 'Replicated'; Set-PreflightCell $t.Row 'Replication confirmed - gone' $script:Colors.Green
                Add-Result $t 'ForceSync-Replicated' 'Gone from SPO + recycle bin'; Write-Log '  Replication confirmed: site gone' 'Green'
            }
            [void]$results.Add([PSCustomObject]@{ UPN = $t.Upn; Url = $url; Active = $active; InRecycleBin = $inBin; State = $state; GB = $t.SizeGB })
        }
        if ($script:ConnectedGraph) {
            Write-Log 'Refreshing OneDrive storage report from Graph...' 'Blue'
            try {
                $rows = @(Get-ReportCsv "getOneDriveUsageStorage(period='D7')")
                if ($rows.Count -gt 0) {
                    $cB = Get-ColName $rows[0] 'Storage Used'; $cD = Get-ColName $rows[0] '^Report Date$'
                    $sorted = @($rows | Sort-Object { [datetime]::Parse($_.$cD, [Globalization.CultureInfo]::InvariantCulture) })
                    $last = $sorted[-1]; $gb = [double]$last.$cB / 1GB
                    Write-Log ("Graph OneDrive storage now: {0:N2} GB (report date {1})" -f $gb, $last.$cD) 'Green'
                }
            } catch { Write-Log "Storage refresh failed: $(Get-ErrText $_)" 'Yellow' }
        }
        $repFile = Join-Path $script:LogDir ("ForceSync_{0}.csv" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
        try { $results | Export-Csv $repFile -NoTypeInformation -Encoding UTF8; Write-Log "Force Sync report saved: $repFile" 'Green' } catch {}
        $rep = @($results | Where-Object { $_.State -eq 'Replicated' }).Count
        $pend = @($results | Where-Object { $_.State -ne 'Replicated' }).Count
        Write-Log "=== FORCE SYNC DONE: $rep replicated, $pend pending ===" 'Green'
        [System.Windows.Forms.MessageBox]::Show("Replication confirmed: $rep`nStill pending: $pend`n`nNote: Microsoft report lag can be up to 4 hours. Re-run later for any 'pending' rows.`n`nReport: $repFile", 'Force Sync') | Out-Null
    }
})

# ======================================================================================
# 14. CLEAN EXCLUSIONS
# ======================================================================================
$BtnCleanExcl.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Purview)) { return }
    $names = @(Get-PolicyNames)
    if ($names.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Policy list is empty.') | Out-Null; return }
    if (-not (Show-Confirm -Title 'Clean Exclusions')) { return }
    Invoke-Guarded -Name 'Clean exclusions' -Action {
        Write-Log '=== CLEAN EXCLUSIONS ===' 'Purple'
        $map = Get-ExclusionMap -Names $names; $total = 0
        foreach ($n in $map.Keys) { Write-Log ("Policy '{0}': {1} exclusion(s)." -f $n, $map[$n].Count) 'Yellow'; $total += $map[$n].Count }
        if ($total -eq 0) { [System.Windows.Forms.MessageBox]::Show('All listed policies are already clean.') | Out-Null; return }
        $ans = [System.Windows.Forms.MessageBox]::Show("$total exclusion(s) found.`n`nYES    = remove only exclusions of sites that NO LONGER EXIST`nNO     = remove ALL exclusions`nCANCEL = do nothing", 'Clean exclusions', 'YesNoCancel', 'Question')
        if ($ans -eq 'Cancel') { return }
        $onlyGone = ($ans -eq 'Yes'); $gone = @{}
        if ($onlyGone) {
            $all = @{}; foreach ($n in $map.Keys) { foreach ($k in $map[$n].Keys) { $all[$k] = $map[$n][$k] } }
            $script:ProgressBar.Maximum = [math]::Max(1, $all.Count); $script:ProgressBar.Value = 0; $i = 0
            foreach ($k in @($all.Keys)) {
                $i++; $script:ProgressBar.Value = [math]::Min($script:ProgressBar.Maximum, $i)
                if ($script:Cancel) { return }
                if (-not $script:ConnectedSPO) { Write-Log 'SPO not connected.' 'Red'; return }
                $exists = $false
                try { if (Get-SPOSite -Identity $all[$k] -ErrorAction Stop) { $exists = $true } } catch {}
                if (-not $exists -and (Get-DeletedSiteSafe $all[$k])) { $exists = $true }
                if (-not $exists) { $gone[$k] = $true }
            }
            if ($gone.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('No excluded site is gone.') | Out-Null; return }
        }
        foreach ($n in $map.Keys) {
            $rm = @(); foreach ($k in $map[$n].Keys) { if (-not $onlyGone -or $gone.ContainsKey($k)) { $rm += $map[$n][$k] } }
            if ($rm.Count -eq 0) { continue }
            try {
                for ($i = 0; $i -lt $rm.Count; $i += 100) {
                    $chunk = @($rm[$i..([math]::Min($i + 99, $rm.Count - 1))])
                    Set-RetentionCompliancePolicy -Identity $n -RemoveOneDriveLocationException $chunk -Force -ErrorAction Stop
                }
                Write-Log "Removed from '$n'." 'Green'
            } catch { Write-Log "Failed to clean '${n}': $(Get-ErrText $_)" 'Red' }
        }
        Start-Sleep -Seconds 5
        $map2 = Get-ExclusionMap -Names $names
        foreach ($n in $map2.Keys) { Write-Log ("Verify '{0}': {1} remaining." -f $n, $map2[$n].Count) 'Green' }
        Write-Log '=== CLEAN EXCLUSIONS COMPLETE ===' 'Green'
    }
})

# ======================================================================================
# 15. PROOF REPORT + TENANT STORAGE
# ======================================================================================
$BtnReport.Add_Click({
    if ($script:IsProcessing) { return }
    if ($script:Results.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('No purge activity recorded yet.') | Out-Null; return }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = $(if ($script:HasExcel) { 'Excel (*.xlsx)|*.xlsx|CSV (*.csv)|*.csv' } else { 'CSV (*.csv)|*.csv' })
    $dlg.FileName = "Storage_Reclamation_Proof_$(Get-Date -Format 'yyyyMMdd')"
    if ($dlg.ShowDialog() -ne 'OK') { return }
    try {
        $purged = @($script:Results | Where-Object { $_.Result -eq 'Purged' })
        $gb = [double](($purged | Measure-Object -Property SizeGB -Sum).Sum)
        if ($dlg.FileName -like '*.xlsx') {
            $summary = @(
                [PSCustomObject]@{ Metric = 'Sites purged'; Value = $purged.Count },
                [PSCustomObject]@{ Metric = 'Storage reclaimed (GB)'; Value = $gb.ToString('N2') },
                [PSCustomObject]@{ Metric = 'Generated'; Value = (Get-Date).ToString('yyyy-MM-dd HH:mm') }
            )
            if (Test-Path $dlg.FileName) { Remove-Item $dlg.FileName -Force }
            $summary | Export-Excel -Path $dlg.FileName -WorksheetName 'Summary' -AutoSize
            $script:Results | Export-Excel -Path $dlg.FileName -WorksheetName 'Details' -AutoSize -FreezeTopRow -AutoFilter
        } else { $script:Results | Export-Csv $dlg.FileName -NoTypeInformation -Encoding UTF8 }
        Write-Log "Report saved: $($dlg.FileName)" 'Green'
    } catch { Write-Log "Report failed: $(Get-ErrText $_)" 'Red' }
})
$BtnStorage.Add_Click({
    if ($script:IsProcessing) { return }
    Invoke-Guarded -Name 'Tenant storage' -Action {
        $lines = @('TENANT STORAGE', '==============')
        if ($script:ConnectedSPO) {
            try {
                $t = Get-SPOTenant
                foreach ($p in ($t.PSObject.Properties | Where-Object { $_.Name -match '.*StorageQuota.*' })) { $lines += ("{0,-34}: {1}" -f $p.Name, $p.Value) }
            } catch { $lines += "SPO info unavailable: $(Get-ErrText $_)" }
        } else { $lines += 'SPO not connected.' }
        $lines += ''
        if ($script:ConnectedGraph) {
            foreach ($rep in @(@('OneDrive', "getOneDriveUsageStorage(period='D30')"), @('SharePoint', "getSharePointSiteUsageStorage(period='D30')"))) {
                try {
                    $rows = @(Get-ReportCsv $rep[1])
                    if ($rows.Count -gt 0) {
                        $cB = Get-ColName $rows[0] 'Storage Used'; $cD = Get-ColName $rows[0] '^Report Date$'
                        $sorted = @($rows | Sort-Object { [datetime]::Parse($_.$cD, [Globalization.CultureInfo]::InvariantCulture) })
                        $first = $sorted[0]; $last = $sorted[-1]
                        $f = [double]$first.$cB / 1GB; $l = [double]$last.$cB / 1GB
                        $lines += ("{0,-11} used on {1}: {2} GB (30d earlier: {3} GB, change {4} GB)" -f $rep[0], $last.$cD, $l.ToString('N2'), $f.ToString('N2'), ($l - $f).ToString('N2'))
                    }
                } catch { $lines += "$($rep[0]) report unavailable." }
            }
        } else { $lines += 'Graph not connected.' }
        $lines += ''; $lines += ("Reclaimed this session: {0} GB" -f $script:TotalFreed.ToString('N2'))
        [System.Windows.Forms.MessageBox]::Show(($lines -join "`n"), 'Tenant storage') | Out-Null
    }
})

# ======================================================================================
# 16. ENTRA SECURITY HERO
# ======================================================================================
$script:dt = New-Object System.Data.DataTable 'Findings'
foreach ($dtCol in 'Source','Severity','Title','Entity','Status','Account','Risk','Created','Description','Recommendation','Plan','Id','UserId','Link') {
    [void]$script:dt.Columns.Add($dtCol, [string])
}
[void]$script:dt.Columns.Add('SevRank', [int])
$pkCol = New-Object System.Data.DataColumn('Pick', [bool]); $pkCol.DefaultValue = $false; [void]$script:dt.Columns.Add($pkCol)
$script:dv = New-Object System.Data.DataView($script:dt)
$script:dv.Sort = 'SevRank DESC, Created DESC'
$GridSec.DataSource = $script:dv
foreach ($hide in @('Description','Recommendation','Plan','Id','UserId','Link','SevRank')) {
    if ($GridSec.Columns[$hide]) { $GridSec.Columns[$hide].Visible = $false }
}
$GridSec.ReadOnly = $false
foreach ($gcol in $GridSec.Columns) { $gcol.ReadOnly = $true }
if ($GridSec.Columns['Pick']) { $pc = $GridSec.Columns['Pick']; $pc.ReadOnly = $false; $pc.HeaderText = 'Select'; $pc.DisplayIndex = 0; $pc.FillWeight = 35 }
if ($GridSec.Columns['Recommendation']) { $GridSec.Columns['Recommendation'].Visible = $true; $GridSec.Columns['Recommendation'].HeaderText = 'Recommended action'; $GridSec.Columns['Recommendation'].FillWeight = 160 }
if ($GridSec.Columns['Account']) { $GridSec.Columns['Account'].FillWeight = 45 }
if ($GridSec.Columns['Risk'])    { $GridSec.Columns['Risk'].FillWeight = 60 }
$GridSec.Add_CellFormatting({
    param($sender, $e)
    try {
        $cn = $GridSec.Columns[$e.ColumnIndex].Name; $v = "$($e.Value)"
        if ($cn -eq 'Risk') {
            if ($v -match '^high|confirmedCompromised') { $e.CellStyle.ForeColor = $C.Red }
            elseif ($v -match '^medium') { $e.CellStyle.ForeColor = $C.Orange }
            elseif ($v -match '^low') { $e.CellStyle.ForeColor = $C.Purple }
        } elseif ($cn -eq 'Account' -and $v -ne 'Enabled' -and $v -ne '') { $e.CellStyle.ForeColor = $C.Orange }
    } catch {}
})
function Set-SecFilter { $script:dv.RowFilter = ('SevRank >= {0}' -f (3 - [int]$CmbSev.SelectedIndex)) }
Set-SecFilter

function Get-SevName {
    param($s)
    switch -regex ("$s".ToLower()) {
        '^(high|critical)$' { return 'High' }
        '^medium$'          { return 'Medium' }
        '^low$'             { return 'Low' }
        default             { return 'Info' }
    }
}
function Get-SevRank { param([string]$Name) switch ($Name) { 'High' { return 3 } 'Medium' { return 2 } 'Low' { return 1 } default { return 0 } } }
function Format-Date {
    param($Value)
    if ($null -eq $Value -or "$Value" -eq '') { return '' }
    try {
        $d = [datetime]::Parse("$Value", [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind)
        return $d.ToLocalTime().ToString('yyyy-MM-dd HH:mm')
    } catch { return "$Value" }
}
function Get-UserLink { param([string]$Id) if ($Id) { return "https://entra.microsoft.com/#view/Microsoft_AAD_UsersAndTenants/UserProfileMenuBlade/~/overview/userId/$Id" } return 'https://entra.microsoft.com/' }

$script:RiskRec = @{
    'unlikelyTravel'             = 'Confirm with the user. If not them: revoke sessions, reset password, require MFA.'
    'impossibleTravel'           = 'Confirm with the user. If not them: revoke sessions, reset password, require MFA.'
    'anonymizedIPAddress'        = 'Sign-in from anonymous IP. Verify with the user and require MFA.'
    'maliciousIPAddress'         = 'Known malicious IP. Treat as compromise: revoke sessions and reset password.'
    'unfamiliarFeatures'         = 'Unfamiliar sign-in properties. Verify with the user, require MFA.'
    'leakedCredentials'          = 'Credentials in a leak. Force password reset immediately and revoke sessions.'
    'passwordSpray'              = 'Password spray. Reset password, block legacy auth, review lockouts.'
    'anomalousToken'             = 'Anomalous token. Revoke sessions and investigate the device / app.'
    'tokenIssuerAnomaly'         = 'SAML token issuer anomaly. Review federation trust and certificates.'
    'suspiciousBrowser'          = 'Suspicious browser. Verify with the user, require MFA.'
    'investigationsThreatIntelligence' = 'Threat intelligence flagged this account. Investigate and reset credentials.'
    'adminConfirmedUserCompromised'    = 'Admin confirmed compromise. Reset password, revoke sessions, review mailbox rules and OAuth grants.'
    'mcasSuspiciousInboxManipulationRules' = 'Suspicious inbox rules. Review/delete forwarding rules, reset password.'
}

function Add-Finding {
    param(
        [string]$Source, $Severity, [string]$Title, [string]$Entity = '', [string]$Status = '',
        [string]$When = '', [string]$Desc = '', [string]$Rec = '', [string]$Plan = '',
        [string]$Id = '', [string]$UserId = '', [string]$Link = '', [string]$Account = '', [string]$Risk = ''
    )
    $sev = Get-SevName $Severity
    $row = $script:dt.NewRow()
    $row['Source'] = $Source; $row['Severity'] = $sev; $row['SevRank'] = (Get-SevRank $sev)
    $row['Title'] = $Title; $row['Entity'] = $Entity; $row['Status'] = $Status
    $row['Created'] = $When; $row['Description'] = $Desc
    $row['Recommendation'] = $Rec; $row['Plan'] = $Plan
    $row['Id'] = $Id; $row['UserId'] = $UserId; $row['Link'] = $Link; $row['Account'] = $Account; $row['Risk'] = $Risk
    [void]$script:dt.Rows.Add($row)
}

function Collect-Alerts {
    if ($script:Cancel) { $script:SourceStatus['Security alerts'] = 'CANCELLED'; return }
    try {
        $f = [uri]::EscapeDataString("status ne 'resolved'")
        $items = @(Get-GraphPaged -Uri ('https://graph.microsoft.com/v1.0/security/alerts_v2?$filter=' + $f + '&$top=200') -Label 'alerts')
        foreach ($a in $items) {
            if ("$($a.status)" -eq 'resolved') { continue }
            $sev = Get-SevName $a.severity
            if ((Get-SevRank $sev) -lt (Get-SevRank $CmbSev.SelectedItem)) { continue }
            $ent = ''; $uid = ''
            foreach ($e in @($a.evidence)) {
                if ("$($e.'@odata.type')" -like '*userEvidence' -and $e.userAccount.userPrincipalName) {
                    $ent = "$($e.userAccount.userPrincipalName)"; $uid = "$($e.userAccount.azureAdUserId)"; break
                }
            }
            Add-Finding -Source 'Security Alert' -Severity $sev -Title "$($a.title)" -Entity $ent -Status "$($a.status)" `
                -When (Format-Date $a.createdDateTime) `
                -Desc ("{0} | {1} | {2}" -f $a.description, $a.category, $a.serviceSource) `
                -Rec $(if ($a.recommendedActions) { "$($a.recommendedActions)" } else { 'Triage and remediate in Defender XDR.' }) `
                -Plan 'Step 1: Open in Defender XDR. Step 2: Identify affected accounts/devices. Step 3: Contain. Step 4: Document.' `
                -Id "$($a.id)" -UserId $uid -Link $(if ($a.alertWebUrl) { "$($a.alertWebUrl)" } else { 'https://security.microsoft.com/alerts' })
        }
        $script:SourceStatus['Security alerts'] = 'OK'
    } catch { $ei = Get-GraphErrorInfo $_; $script:SourceStatus['Security alerts'] = "FAILED - $($ei.Message)"; Write-Log "Alerts: $($ei.Message)" 'Red' }
}

function Collect-Incidents {
    if ($script:Cancel) { $script:SourceStatus['Defender incidents'] = 'CANCELLED'; return }
    try {
        $f = [uri]::EscapeDataString("status ne 'resolved'")
        try { $items = @(Get-GraphPaged -Uri ('https://graph.microsoft.com/v1.0/security/incidents?$filter=' + $f + '&$top=50') -Label 'incidents') }
        catch { if ($script:LastErr -and $script:LastErr.Status -eq 400) { $items = @(Get-GraphPaged -Uri 'https://graph.microsoft.com/v1.0/security/incidents?$top=50' -Label 'incidents') } else { throw } }
        foreach ($i in $items) {
            if ("$($i.status)" -eq 'resolved') { continue }
            $sev = Get-SevName $i.severity
            if ((Get-SevRank $sev) -lt (Get-SevRank $CmbSev.SelectedItem)) { continue }
            $tags = (@($i.systemTags) + @($i.customTags) | Where-Object { $_ }) -join ', '
            Add-Finding -Source 'Incident' -Severity $sev -Title "$($i.displayName)" -Entity "$($i.assignedTo)" -Status "$($i.status)" `
                -When (Format-Date $i.createdDateTime) `
                -Desc ("{0} | tags: {1} | classification: {2}" -f $i.description, $tags, $i.classification) `
                -Rec 'Triage incident in Defender XDR: assign owner, contain affected identities/devices, then resolve with classification.' `
                -Plan 'Step 1: Investigate alerts in incident. Step 2: Contain. Step 3: Eradicate. Step 4: Recover. Step 5: Post-incident review.' `
                -Id "$($i.id)" -UserId '' -Link 'https://security.microsoft.com/incidents'
        }
        $script:SourceStatus['Defender incidents'] = 'OK'
    } catch { $ei = Get-GraphErrorInfo $_; $script:SourceStatus['Defender incidents'] = "FAILED - $($ei.Message)"; Write-Log "Incidents: $($ei.Message)" 'Red' }
}

function Collect-RiskyUsers {
    if ($script:Cancel) { $script:SourceStatus['Risky users'] = 'CANCELLED'; return }
    try {
        $uri = "https://graph.microsoft.com/v1.0/identityProtection/riskyUsers?`$filter=riskState ne 'remediated' and riskState ne 'dismissed'&`$top=500"
        $items = @(Get-GraphPaged -Uri $uri -Label 'risky users')
        foreach ($u in $items) {
            $sev = 'Info'
            switch -regex ("$($u.riskLevel)".ToLower()) { '^high$' { $sev = 'High' } '^medium$' { $sev = 'Medium' } '^low$' { $sev = 'Low' } }
            if ((Get-SevRank $sev) -lt (Get-SevRank $CmbSev.SelectedItem)) { continue }
            $detail = "$($u.riskDetail)"
            $rec = 'Confirm with the user. If compromise suspected: revoke sessions, reset password, require MFA.'
            if ($detail -and $script:RiskRec.ContainsKey($detail)) { $rec = $script:RiskRec[$detail] }
            Add-Finding -Source 'Risky User' -Severity $sev -Title "Risky user: $($u.userPrincipalName)" -Entity "$($u.userPrincipalName)" -Status "$($u.riskState)" `
                -When (Format-Date $u.riskLastUpdatedDateTime) `
                -Desc ("Risk level: {0} | State: {1} | Detail: {2}" -f $u.riskLevel, $u.riskState, $detail) `
                -Rec $rec `
                -Plan 'Step 1: Contact user. Step 2: If compromised, revoke sessions + reset password. Step 3: Dismiss or confirm risk.' `
                -Id "$($u.id)" -UserId "$($u.id)" -Link (Get-UserLink $u.id)
        }
        $script:SourceStatus['Risky users'] = 'OK'
    } catch { $ei = Get-GraphErrorInfo $_; $script:SourceStatus['Risky users'] = "FAILED - $($ei.Message)"; Write-Log "Risky users: $($ei.Message)" 'Red' }
}

function Collect-RiskDetections {
    if ($script:Cancel) { $script:SourceStatus['Risk detections'] = 'CANCELLED'; return }
    try {
        $uri = "https://graph.microsoft.com/v1.0/identityProtection/riskDetections?`$top=500&`$orderby=detectedDateTime desc"
        $items = @(Get-GraphPaged -Uri $uri -Label 'detections')
        foreach ($d in $items) {
            $sev = 'Info'
            switch -regex ("$($d.riskLevel)".ToLower()) { '^high$' { $sev = 'High' } '^medium$' { $sev = 'Medium' } '^low$' { $sev = 'Low' } }
            if ((Get-SevRank $sev) -lt (Get-SevRank $CmbSev.SelectedItem)) { continue }
            $detail = "$($d.riskDetail)"
            $rec = 'Confirm with the user. If compromise suspected: revoke sessions, reset password, require MFA.'
            if ($detail -and $script:RiskRec.ContainsKey($detail)) { $rec = $script:RiskRec[$detail] }
            Add-Finding -Source 'Risk Detection' -Severity $sev -Title "$($d.riskEventType)" -Entity "$($d.userPrincipalName)" -Status "$($d.riskState)" `
                -When (Format-Date $d.detectedDateTime) `
                -Desc ("Type: {0} | IP: {1} | Location: {2}, {3}" -f $d.riskEventType, $d.ipAddress, $d.location.city, $d.location.countryOrRegion) `
                -Rec $rec `
                -Plan 'Correlate with user activity. Escalate to Risk User if multiple detections.' `
                -Id "$($d.id)" -UserId "$($d.userId)" -Link (Get-UserLink $d.userId)
        }
        $script:SourceStatus['Risk detections'] = 'OK'
    } catch { $ei = Get-GraphErrorInfo $_; $script:SourceStatus['Risk detections'] = "FAILED - $($ei.Message)"; Write-Log "Detections: $($ei.Message)" 'Red' }
}

function Collect-RiskySPs {
    if ($script:Cancel) { $script:SourceStatus['Risky service principals'] = 'CANCELLED'; return }
    try {
        $uri = "https://graph.microsoft.com/v1.0/identityProtection/riskyServicePrincipals?`$filter=riskState ne 'remediated' and riskState ne 'dismissed'&`$top=100"
        $items = @(Get-GraphPaged -Uri $uri -Label 'risky SPs')
        foreach ($s in $items) {
            $sev = 'Medium'
            switch -regex ("$($s.riskLevel)".ToLower()) { '^high$' { $sev = 'High' } '^low$' { $sev = 'Low' } }
            if ((Get-SevRank $sev) -lt (Get-SevRank $CmbSev.SelectedItem)) { continue }
            Add-Finding -Source 'Risky SP' -Severity $sev -Title "Risky SP: $($s.displayName)" -Entity "$($s.appId)" -Status "$($s.riskState)" `
                -When (Format-Date $s.riskLastUpdatedDateTime) `
                -Desc ("Risk: {0} | AppId: {1}" -f $s.riskLevel, $s.appId) `
                -Rec 'Rotate app credentials, review OAuth permissions, disable if not needed.' `
                -Plan 'Step 1: Identify owner. Step 2: Rotate secrets. Step 3: Review API permissions. Step 4: Document.' `
                -Id "$($s.id)" -UserId '' -Link 'https://entra.microsoft.com/#view/Microsoft_AAD_IAM/ManagedAppMenuBlade/~/Overview/objectId'
        }
        $script:SourceStatus['Risky service principals'] = 'OK'
    } catch { $ei = Get-GraphErrorInfo $_; $script:SourceStatus['Risky service principals'] = "FAILED - $($ei.Message)"; Write-Log "Risky SPs: $($ei.Message)" 'Red' }
}

function Collect-SecureScore {
    if ($script:Cancel) { $script:SourceStatus['Secure Score'] = 'CANCELLED'; return }
    try {
        $latest = Invoke-Graph -Uri 'https://graph.microsoft.com/v1.0/security/secureScores?$top=1'
        if ($latest.value -and @($latest.value).Count -gt 0) {
            $s = @($latest.value)[0]
            $script:SecureScore = [PSCustomObject]@{
                Current = [math]::Round([double]$s.currentScore, 2)
                Max     = [math]::Round([double]$s.maxScore, 2)
                Pct     = if ($s.maxScore -gt 0) { [math]::Round(([double]$s.currentScore / [double]$s.maxScore) * 100, 1) } else { 0 }
                Date    = (Format-Date $s.createdDateTime)
            }
            $sev = if ($script:SecureScore.Pct -lt 50) { 'High' } elseif ($script:SecureScore.Pct -lt 70) { 'Medium' } else { 'Low' }
            Add-Finding -Source 'Secure Score' -Severity $sev -Title ("Secure Score: {0}/{1} ({2}%)" -f $script:SecureScore.Current, $script:SecureScore.Max, $script:SecureScore.Pct) `
                -Entity 'Tenant' -Status 'Measured' -When $script:SecureScore.Date `
                -Desc "Microsoft Secure Score snapshot for the tenant." `
                -Rec 'Review recommended actions in the Microsoft 365 Defender portal.' `
                -Plan 'Open https://security.microsoft.com/securescore and implement top recommended actions.' `
                -Link 'https://security.microsoft.com/securescore'
        }
        $script:SourceStatus['Secure Score'] = 'OK'
    } catch { $ei = Get-GraphErrorInfo $_; $script:SourceStatus['Secure Score'] = "FAILED - $($ei.Message)"; Write-Log "Secure Score: $($ei.Message)" 'Red' }
}

function Collect-CA {
    if ($script:Cancel) { $script:SourceStatus['Conditional Access'] = 'CANCELLED'; return }
    try {
        $policies = @(Get-GraphPaged -Uri 'https://graph.microsoft.com/v1.0/identity/conditionalAccess/policies' -Label 'CA policies')
        $enabled = @($policies | Where-Object { "$($_.state)" -eq 'enabled' })
        $report  = @($policies | Where-Object { "$($_.state)" -eq 'enabledForReportingButNotEnforced' })
        $mfa = @($enabled | Where-Object { @($_.grantControls.builtInControls) -contains 'mfa' }).Count
        Add-Finding -Source 'CA Posture' -Severity $(if ($enabled.Count -eq 0) { 'High' } elseif ($report.Count -gt 0) { 'Medium' } else { 'Info' }) `
            -Title ("Conditional Access: {0} enabled, {1} report-only, {2} enforce MFA" -f $enabled.Count, $report.Count, $mfa) `
            -Entity 'Tenant' -Status 'Measured' -When (Get-Date -Format 'yyyy-MM-dd HH:mm') `
            -Desc ("Total: {0} | Enabled: {1} | Report-only: {2} | Disabled: {3} | MFA-enforcing: {4}" -f $policies.Count, $enabled.Count, $report.Count, ($policies.Count - $enabled.Count - $report.Count), $mfa) `
            -Rec 'Ensure MFA is enforced for all users and admins; enable report-only policies that have proven safe.' `
            -Plan 'Open https://entra.microsoft.com/#view/Microsoft_AAD_ConditionalAccess/ConditionalAccessBlade and review policies.' `
            -Link 'https://entra.microsoft.com/#view/Microsoft_AAD_ConditionalAccess/ConditionalAccessBlade'
        $script:SourceStatus['Conditional Access'] = 'OK'
    } catch { $ei = Get-GraphErrorInfo $_; $script:SourceStatus['Conditional Access'] = "FAILED - $($ei.Message)"; Write-Log "CA: $($ei.Message)" 'Red' }
}

# ======================================================================================
# 9a. IMPORTED-LIST SCAN (v3.4): per-user assessment + recommended action
# ======================================================================================
$script:ActionText = @{
    RevokeSessions = 'Revoke all sign-in sessions (tool: REVOKE SESSIONS)'
    ResetPassword  = 'Force a password change at next sign-in (tool: FORCE PWD CHANGE)'
    RequireMFA     = 'Enforce MFA on the account (tool: ENABLE MFA)'
    DisableAccount = 'Disable the account (tool: DISABLE SELECTED)'
    RemoveLicenses = 'Remove the assigned licenses (admin center) to stop paying for them'
    OneDrivePurge  = 'Exclude from retention and purge the OneDrive (Tab 1: PHASE 1 -> SAFE PURGE)'
    Investigate    = 'Review the related alerts / sign-in logs in Defender and Entra'
}

function Get-DaysAgo {
    param([string]$Text)
    if (-not $Text) { return $null }
    $d = [datetime]::MinValue
    if ([datetime]::TryParse($Text, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) { return [int][math]::Floor(((Get-Date) - $d).TotalDays) }
    return $null
}

function Get-UserAssessment {
    param($User, $Risk, $Od, $Other, [int]$InactiveDays = 90)
    $reasons = New-Object System.Collections.ArrayList
    function Add-Reason { param([int]$Rank, [string]$Text, [string[]]$Plan) [void]$reasons.Add([PSCustomObject]@{ Rank = $Rank; Text = $Text; Plan = @($Plan) }) }
    $signDays = Get-DaysAgo $User.SignIn
    $pwdDays = Get-DaysAgo $User.PwdChanged
    $odGb = 0.0; if ($Od -and $null -ne $Od.Size) { $odGb = [double]$Od.Size }
    if ($User.State -eq 'Error') { Add-Reason 2 "Account could not be read from Entra ID ($($User.Error))" @('Investigate') }
    if ($Risk) {
        $lvl = "$($Risk.Level)".ToLower(); $st = "$($Risk.State)"
        if ($st -eq 'confirmedCompromised' -or ($st -eq 'atRisk' -and $lvl -eq 'high')) { Add-Reason 3 "Identity Protection: HIGH risk ($st, $($Risk.Detail))" @('RevokeSessions', 'ResetPassword', 'RequireMFA') }
        elseif ($st -eq 'atRisk' -and $lvl -eq 'medium') { Add-Reason 2 "Identity Protection: medium risk ($($Risk.Detail))" @('RevokeSessions', 'RequireMFA') }
        elseif ($st -eq 'atRisk') { Add-Reason 1 "Identity Protection: low risk ($($Risk.Detail))" @('RequireMFA') }
    }
    if ($Other -and $Other.Count -gt 0 -and $Other.TopRank -ge 2) { Add-Reason $Other.TopRank "$($Other.Count) related security finding(s) already collected" @('Investigate', 'RevokeSessions') }
    if ($User.State -eq 'Active') {
        if ($null -ne $signDays -and $signDays -ge $InactiveDays) { Add-Reason 2 "Inactive: last sign-in $signDays day(s) ago (limit $InactiveDays)" @('DisableAccount') }
        elseif (-not $User.SignIn -and $script:SignInAvailable -eq $true) { Add-Reason 2 'Active account that has never signed in' @('DisableAccount') }
        if ($null -ne $pwdDays -and $pwdDays -ge 365) { Add-Reason 1 "Password unchanged for $pwdDays day(s)" @('ResetPassword') }
    }
    if ($User.State -eq 'Disabled' -and $User.Licenses -gt 0) { Add-Reason 2 "Account is disabled but still holds $($User.Licenses) license(s)" @('RemoveLicenses') }
    if (($User.State -in @('Disabled', 'Not found', 'Deleted user')) -and $odGb -ge 5) { Add-Reason 1 ("OneDrive of a {0} account still stores {1:N2} GB" -f $User.State.ToLower(), $odGb) @('OneDrivePurge') }
    $names = @{ 3 = 'High'; 2 = 'Medium'; 1 = 'Low'; 0 = 'Info' }
    $top = 0; foreach ($r in $reasons) { if ($r.Rank -gt $top) { $top = $r.Rank } }
    $plan = @(); foreach ($r in ($reasons | Sort-Object Rank -Descending)) { foreach ($p in $r.Plan) { if ($plan -notcontains $p) { $plan += $p } } }
    $d = New-Object System.Collections.ArrayList
    [void]$d.Add("User         : $($User.Name) ($($User.Upn))   Dept: $($User.Dept)   Title: $($User.Title)")
    [void]$d.Add("Account      : $($User.State)   Type: $($User.UserType)   Created: $($User.Created)   Licenses: $($User.Licenses)")
    [void]$d.Add("Password     : last changed $($User.PwdChanged)$(if ($null -ne $pwdDays) { " ($pwdDays day(s) ago)" })")
    [void]$d.Add("Last sign-in : $(if ($User.SignIn) { "$($User.SignIn) ($signDays day(s) ago)" } elseif ($script:SignInAvailable -eq $false) { 'not available (needs Entra ID P1/P2)' } else { 'none recorded' })")
    [void]$d.Add("Identity risk: $(if ($Risk) { "level=$($Risk.Level) state=$($Risk.State) detail=$($Risk.Detail)" } else { 'none recorded' })")
    [void]$d.Add("OneDrive     : $(if ($Od) { "{0:N2} GB, last activity {1}, status {2}" -f $odGb, $Od.LastActivity, $Od.Status } else { 'not in the imported grid' })")
    [void]$d.Add("Other findings: $(if ($Other -and $Other.Count -gt 0) { "$($Other.Count) (highest $($names[[int]$Other.TopRank])): $($Other.Titles)" } else { 'none (run COLLECT FINDINGS to include tenant alerts)' })")
    [void]$d.Add(''); [void]$d.Add('WHY IT WAS FLAGGED:')
    if ($reasons.Count -eq 0) { [void]$d.Add('  Nothing found - no action needed.') }
    $i = 0; foreach ($r in ($reasons | Sort-Object Rank -Descending)) { $i++; [void]$d.Add("  $i. [$($names[$r.Rank])] $($r.Text)") }
    [void]$d.Add(''); [void]$d.Add('RECOMMENDED STEPS (in order):')
    $i = 0; foreach ($p in $plan) { $i++; [void]$d.Add("  $i. $($script:ActionText[$p])") }
    $first = $reasons | Sort-Object Rank -Descending | Select-Object -First 1
    return [PSCustomObject]@{
        Rank = $top; Severity = $names[$top]; Count = $reasons.Count
        Title = $(if ($first) { $first.Text } else { 'No issue found' })
        Rec = $(if ($plan.Count -gt 0) { (($plan | ForEach-Object { $script:ActionText[$_] -replace ' \(.*$', '' }) -join ' > ') } else { 'No action needed' })
        Plan = ($plan -join ';'); Detail = ($d -join "`n")
    }
}

function Get-RiskMap {
    param($Users)
    $map = @{}; $script:RiskAvailable = $true
    $withId = @($Users | Where-Object { $_.Id })
    for ($i = 0; $i -lt $withId.Count; $i += 20) {
        if ($script:Cancel) { break }
        $chunk = @($withId | Select-Object -Skip $i -First 20)
        $reqs = @(); $k = 0
        foreach ($x in $chunk) { $reqs += @{ id = "r$k"; method = 'GET'; url = "/identityProtection/riskyUsers/$($x.Id)" }; $k++ }
        $res = Invoke-GraphBatch -Requests $reqs
        $k = 0
        foreach ($x in $chunk) {
            $r = $res["r$k"]; $k++
            $st = 0; if ($r) { $st = [int]$r.status }
            if ($st -eq 200 -and $r.body) { $map["$($x.Upn)"] = [PSCustomObject]@{ Level = "$($r.body.riskLevel)"; State = "$($r.body.riskState)"; Detail = "$($r.body.riskDetail)" } }
            elseif ($st -in 401, 403) { Write-Log "Identity Protection risk data unavailable (HTTP $st $(Get-BatchErrText $r)) - needs Entra ID P2 and IdentityRiskyUser.Read.All. Skipping risk." 'Yellow'; $script:RiskAvailable = $false; return $map }
        }
    }
    return $map
}

function Invoke-ImportedListScan {
    param([string[]]$Upns, [int]$InactiveDays = 90)
    $Upns = @($Upns | ForEach-Object { "$_".Trim().ToLower() } | Where-Object { $_ } | Select-Object -Unique)
    Write-Log "=== SCAN IMPORTED LIST: $($Upns.Count) user(s), inactivity limit $InactiveDays day(s) ===" 'Purple'
    Write-Log 'Step 1/3: reading accounts from Entra ID...' 'Blue'
    $users = Get-GraphUserInfoMap -Upns $Upns -WantSignIn $true
    Write-Log 'Step 2/3: reading Identity Protection risk...' 'Blue'
    $risk = Get-RiskMap -Users @($users.Values)
    $odOf = @{}
    foreach ($r in $script:Grid.Rows) {
        $u = "$($r.Cells[2].Value)".Trim().ToLower(); if (-not $u) { continue }
        $sz = 0.0; [void][double]::TryParse("$($r.Cells[5].Value)", [ref]$sz)
        $odOf[$u] = [PSCustomObject]@{ Size = $sz; LastActivity = "$($r.Cells[7].Value)"; Status = "$($r.Cells[3].Value)" }
    }
    for ($ri = $script:dt.Rows.Count - 1; $ri -ge 0; $ri--) { if ($script:dt.Rows[$ri]['Source'] -eq 'Imported List') { $script:dt.Rows[$ri].Delete() } }
    $script:dt.AcceptChanges()
    Write-Log 'Step 3/3: assessing users...' 'Blue'
    $cnt = @{ 3 = 0; 2 = 0; 1 = 0; 0 = 0 }
    foreach ($upn in $Upns) {
        $u = $users[$upn]; if (-not $u) { continue }
        $other = $null
        $rel = @($script:dt.Rows | Where-Object { $_['Source'] -ne 'Imported List' -and ("$($_['Entity'])".ToLower() -eq $upn -or ($u.Id -and "$($_['UserId'])" -eq $u.Id)) })
        if ($rel.Count -gt 0) {
            $top = 0; foreach ($x in $rel) { if ([int]$x['SevRank'] -gt $top) { $top = [int]$x['SevRank'] } }
            $other = [PSCustomObject]@{ Count = $rel.Count; TopRank = $top; Titles = (($rel | Select-Object -First 3 | ForEach-Object { "$($_['Title'])" }) -join '; ') }
        }
        $a = Get-UserAssessment -User $u -Risk $risk[$upn] -Od $odOf[$upn] -Other $other -InactiveDays $InactiveDays
        $cnt[[int]$a.Rank]++
        $when = $u.SignIn; if (-not $when) { $when = $u.Created }
        $acct = switch ("$($u.State)") { 'Active' { 'Enabled' } 'Disabled' { 'Disabled' } default { "$($u.State)" } }
        $rk = $risk[$upn]
        $riskTxt = $(if ($rk) { "$($rk.Level) ($($rk.State))" } elseif ($script:RiskAvailable -eq $false) { 'n/a (needs Entra ID P2)' } else { 'none' })
        Add-Finding -Source 'Imported List' -Severity $a.Severity -Title $a.Title -Entity $upn -Status "$($u.State)" -When $when -Desc $a.Detail -Rec $a.Rec -Plan $a.Plan -Id $upn -UserId $u.Id -Link (Get-UserLink $u.Id) -Account $acct -Risk $riskTxt
    }
    $CmbSev.SelectedIndex = 3   # show every scanned user (also 'no issue') with Account + Risk
    Set-SecFilter
    $shown = $script:dv.Count
    $script:LblSecStatus.Text = "Imported list: $($Upns.Count) user(s) | High $($cnt[3]) | Medium $($cnt[2]) | Low $($cnt[1]) | No issue $($cnt[0]) | Shown after filter: $shown"
    Write-Log ("=== SCAN COMPLETE: High {0}, Medium {1}, Low {2}, no issue {3}. Showing {4} finding(s) for the selected minimum severity. ===" -f $cnt[3], $cnt[2], $cnt[1], $cnt[0], $shown) 'Green'
    return $cnt
}

function Show-SecDetail {
    $t = ''
    try {
        $cr = $GridSec.CurrentRow
        if ($cr -and $cr.DataBoundItem) {
            $r = $cr.DataBoundItem
            $t = "[$($r['Severity'])] $($r['Title'])`n" + "Source: $($r['Source'])   Entity: $($r['Entity'])   Status: $($r['Status'])   Account: $($r['Account'])   Risk: $($r['Risk'])   When: $($r['Created'])`n`n" + "$($r['Description'])`n`n" + "RECOMMENDED: $($r['Recommendation'])`n" + "ACTION CODES: $($r['Plan'])`n" + "LINK: $($r['Link'])"
        }
    } catch {}
    if ($t) { $TxtSecDetail.Text = ($t -replace "`r?`n", "`r`n") }
}

function Get-SecTargets {
    $rows = @($script:dv | Where-Object { $_['Pick'] -eq $true })
    if ($rows.Count -eq 0) { $cr = $GridSec.CurrentRow; if ($cr -and $cr.DataBoundItem) { $rows = @($cr.DataBoundItem) } }
    return @($rows | Where-Object { "$($_['UserId'])" -or "$($_['Entity'])" })
}

function Invoke-UserAction {
    param([string]$Action, [string]$UserId)
    switch ($Action) {
        'RevokeSessions' { Invoke-Graph -Method POST -Uri "https://graph.microsoft.com/v1.0/users/$UserId/revokeSignInSessions" | Out-Null }
        'DisableAccount' { Invoke-Graph -Method PATCH -Uri "https://graph.microsoft.com/v1.0/users/$UserId" -Body @{ accountEnabled = $false } | Out-Null }
        'ForcePwdChange' { Invoke-Graph -Method PATCH -Uri "https://graph.microsoft.com/v1.0/users/$UserId" -Body @{ passwordProfile = @{ forceChangePasswordNextSignIn = $true } } | Out-Null }
        'EnableMFA' {
            Invoke-Graph -Method PATCH -Uri "https://graph.microsoft.com/beta/users/$UserId/authentication/requirements" -Body @{ perUserMfaState = 'enforced' } | Out-Null
            $st = 'unverified'; try { $st = "$((Invoke-Graph -Uri "https://graph.microsoft.com/beta/users/$UserId/authentication/requirements").perUserMfaState)" } catch {}
            return $st
        }
        default { throw "Unknown action '$Action'" }
    }
}

$CmbSev.Add_SelectedIndexChanged({ Set-SecFilter })
$GridSec.Add_SelectionChanged({ Show-SecDetail })
$GridSec.Add_CurrentCellDirtyStateChanged({ if ($GridSec.IsCurrentCellDirty) { [void]$GridSec.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit) } })
$BtnSelAllSec.Add_Click({ foreach ($x in $script:dv) { $x['Pick'] = $true } })
$BtnSelNoneSec.Add_Click({ foreach ($x in $script:dt.Rows) { $x['Pick'] = $false } })

$BtnScanList.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    if ($script:Grid.Rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Import a list in Tab 1 first (IMPORT CSV/XLSX).', 'Scan imported list') | Out-Null; return }
    $script:Grid.EndEdit()
    $ticked = @(); $all = @()
    foreach ($r in $script:Grid.Rows) { $u = "$($r.Cells[2].Value)".Trim(); if ($u) { $all += $u; if ($r.Cells[0].Value -eq $true) { $ticked += $u } } }
    $targets = $(if ($ticked.Count -gt 0) { $ticked } else { $all })
    $days = [int]$NumLookback.Value
    Invoke-Guarded -Name 'Scan imported list' -Action { Invoke-ImportedListScan -Upns $targets -InactiveDays $days | Out-Null }
})

$BtnCollect.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    Invoke-Guarded -Name 'Collect findings' -Action {
        Write-Log '=== COLLECTING SECURITY FINDINGS ===' 'Purple'
        for ($ri = $script:dt.Rows.Count - 1; $ri -ge 0; $ri--) { if ($script:dt.Rows[$ri]['Source'] -ne 'Imported List') { $script:dt.Rows[$ri].Delete() } }; $script:dt.AcceptChanges(); $script:SourceStatus = [ordered]@{}
        $script:LblSecStatus.Text = 'Collecting...'
        $script:ProgressBar.Style = 'Marquee'
        Collect-Alerts
        Collect-Incidents
        Collect-RiskyUsers
        Collect-RiskDetections
        Collect-RiskySPs
        Collect-SecureScore
        Collect-CA
        $script:ProgressBar.Style = 'Continuous'
        $ok = @($script:SourceStatus.Values | Where-Object { $_ -eq 'OK' }).Count
        $fail = @($script:SourceStatus.Values | Where-Object { "$_" -match 'FAILED' }).Count
        $script:LblSecStatus.Text = "Findings: $($script:dt.Rows.Count) | Sources OK: $ok | Failed: $fail | Secure Score: $(if ($script:SecureScore) { "$($script:SecureScore.Pct)%" } else { 'n/a' })"
        Write-Log "=== COLLECT COMPLETE: $($script:dt.Rows.Count) finding(s), $ok source(s) OK, $fail failed ===" 'Green'
        foreach ($k in $script:SourceStatus.Keys) { Write-Log ("  {0}: {1}" -f $k, $script:SourceStatus[$k]) $(if ("$($script:SourceStatus[$k])" -match 'FAILED') { 'Red' } else { 'Green' }) }
    }
})

$BtnRemediate.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $GridSec.EndEdit()
    $rows = @(Get-SecTargets)
    if ($rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick (or select) at least one finding that has a user.') | Out-Null; return }
    $list = (($rows | Select-Object -First 15 | ForEach-Object { " - $($_['Entity'])  [$($_['Severity'])]  $($_['Recommendation'])" }) -join "`n")
    if ($rows.Count -gt 15) { $list += "`n ... and $($rows.Count - 15) more" }
    $msg = "Revoke all sign-in sessions for $($rows.Count) user(s)?`n`n$list`n`nUsers are signed out everywhere (they can sign in again). Passwords are NOT changed. Needs the write scope User.RevokeSessions.All."
    if ([System.Windows.Forms.MessageBox]::Show($msg, 'Remediate - Revoke Sessions', 'YesNo', 'Warning') -ne 'Yes') { return }
    Invoke-Guarded -Name 'Remediate' -Action {
        Request-GraphScope $script:ScopeRevoke
        $ok = 0; $bad = 0
        foreach ($r in $rows) {
            if ($script:Cancel) { break }
            $upn = "$($r['Entity'])"; $uid = "$($r['UserId'])"
            try {
                if (-not $uid) { $u = Invoke-Graph -Uri ('https://graph.microsoft.com/v1.0/users/' + [uri]::EscapeDataString($upn) + '?$select=id'); $uid = "$($u.id)" }
                if (-not $uid) { throw 'Could not resolve ObjectId.' }
                Invoke-UserAction -Action 'RevokeSessions' -UserId $uid
                $r['Status'] = 'Sessions revoked'; $ok++
                Write-Log "SUCCESS: sessions revoked for $upn" 'Green'
            } catch { $bad++; Write-Log "FAILED for ${upn}: $(Get-ErrText $_)" 'Red' }
        }
        [System.Windows.Forms.MessageBox]::Show("Sessions revoked: $ok`nFailed: $bad", 'Remediate') | Out-Null
    }
})

$BtnDisable.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $GridSec.EndEdit()
    $self = ''; try { $self = "$((Get-MgContext).Account)".ToLower() } catch {}
    $rows = @(Get-SecTargets | Where-Object { "$($_['UserId'])" -and "$($_['Status'])" -notmatch 'Disabled|Not found|Deleted' -and "$($_['Entity'])".ToLower() -ne $self })
    if ($rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Nothing to disable. Tick active accounts (already disabled / missing accounts and your own account are skipped).', 'Disable selected') | Out-Null; return }
    $list = (($rows | Select-Object -First 15 | ForEach-Object { " - $($_['Entity'])  [$($_['Severity'])]" }) -join "`n")
    if ($rows.Count -gt 15) { $list += "`n ... and $($rows.Count - 15) more" }
    $ans = Show-Input -Title 'Disable accounts' -Message "DISABLE $($rows.Count) account(s)? They cannot sign in until re-enabled.`n`n$list`n`nType DISABLE to confirm:"
    if ("$ans".Trim() -cne 'DISABLE') { Write-Log 'Disable cancelled.' 'Yellow'; return }
    Invoke-Guarded -Name 'Disable accounts' -Action {
        Request-GraphScope $script:ScopeUserRW
        $ok = 0; $bad = 0
        foreach ($r in $rows) {
            if ($script:Cancel) { break }
            $upn = "$($r['Entity'])"
            try { Invoke-UserAction -Action 'DisableAccount' -UserId "$($r['UserId'])"; $r['Status'] = 'Disabled (by tool)'; $ok++; Write-Log "DISABLED: $upn" 'Green' }
            catch { $bad++; Write-Log "FAILED to disable ${upn}: $(Get-ErrText $_)" 'Red' }
        }
        [System.Windows.Forms.MessageBox]::Show("Disabled: $ok`nFailed: $bad", 'Disable selected') | Out-Null
    }
})

function Resolve-RowUserId {
    param($Row)
    $uid = "$($Row['UserId'])"
    if (-not $uid) { $u = Invoke-Graph -Uri ('https://graph.microsoft.com/v1.0/users/' + [uri]::EscapeDataString("$($Row['Entity'])") + '?$select=id'); $uid = "$($u.id)" }
    if (-not $uid) { throw 'Could not resolve ObjectId.' }
    return $uid
}

function Get-ActionableRows {
    param([switch]$SkipSelf)
    $rows = @(Get-SecTargets | Where-Object { "$($_['Account'])" -notin @('Not found', 'Deleted user', 'Error') })
    if ($SkipSelf) {
        $selfUpn = ''; try { $selfUpn = "$((Get-MgContext).Account)".ToLower() } catch {}
        $rows = @($rows | Where-Object { "$($_['Entity'])".ToLower() -ne $selfUpn })
    }
    return @($rows)
}

function Invoke-BulkUserAction {
    param([string]$ActCode, [string]$ActLabel, [string]$ActWarn, [string[]]$ActScopes, [string]$ActDone, [switch]$SkipSelf)
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $GridSec.EndEdit()
    $uaRows = @(Get-ActionableRows -SkipSelf:$SkipSelf)
    if ($uaRows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick (or select) at least one existing user. Missing / deleted accounts and your own account are skipped.', $ActLabel) | Out-Null; return }
    $list = (($uaRows | Select-Object -First 15 | ForEach-Object { " - $($_['Entity'])  [$($_['Account'])]  risk: $($_['Risk'])" }) -join "`n")
    if ($uaRows.Count -gt 15) { $list += "`n ... and $($uaRows.Count - 15) more" }
    if ([System.Windows.Forms.MessageBox]::Show("$ActLabel for $($uaRows.Count) user(s)?`n`n$list`n`n$ActWarn", $ActLabel, 'YesNo', 'Warning') -ne 'Yes') { Write-Log "$ActLabel cancelled." 'Yellow'; return }
    Invoke-Guarded -Name $ActLabel -Action {
        Request-GraphScope $ActScopes
        $ok = 0; $bad = 0
        foreach ($r in $uaRows) {
            if ($script:Cancel) { break }
            $upn = "$($r['Entity'])"
            try {
                $uid = Resolve-RowUserId -Row $r
                $res = Invoke-UserAction -Action $ActCode -UserId $uid
                $r['Status'] = $ActDone; $ok++
                Write-Log "SUCCESS: $ActLabel - $upn $(if ($res) { "(result: $res)" })" 'Green'
            } catch { $bad++; Write-Log "FAILED ($ActLabel) for ${upn}: $(Get-ErrText $_)" 'Red' }
        }
        [System.Windows.Forms.MessageBox]::Show("$ActLabel`n`nDone: $ok`nFailed: $bad (see the log)", $ActLabel) | Out-Null
    }
}

function Invoke-ApplyPlan {
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $GridSec.EndEdit()
    $apMap = [ordered]@{ RequireMFA = 'EnableMFA'; ResetPassword = 'ForcePwdChange'; RevokeSessions = 'RevokeSessions' }
    $apName = @{ RequireMFA = 'Enable MFA'; ResetPassword = 'Force password change'; RevokeSessions = 'Revoke sessions' }
    $apJobs = @(); $apManual = 0
    foreach ($r in @(Get-ActionableRows -SkipSelf)) {
        $codes = @("$($r['Plan'])" -split ';' | Where-Object { $_ })
        $auto = @($apMap.Keys | Where-Object { $codes -contains $_ })
        if ($auto.Count -gt 0) { $apJobs += [PSCustomObject]@{ Row = $r; Steps = $auto } } elseif ($codes.Count -gt 0) { $apManual++ }
    }
    if ($apJobs.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show("No automatic steps for the ticked users.`nTick users that have a recommended plan (run SCAN IMPORTED LIST first). Manual-only users: $apManual.", 'Apply recommended') | Out-Null; return }
    $list = (($apJobs | Select-Object -First 15 | ForEach-Object { " - $($_.Row['Entity'])  [$($_.Row['Severity'])]: " + (($_.Steps | ForEach-Object { $apName[$_] }) -join ' > ') }) -join "`n")
    if ($apJobs.Count -gt 15) { $list += "`n ... and $($apJobs.Count - 15) more" }
    $msg = "Apply the automatic recommended steps to $($apJobs.Count) user(s)?`n`n$list`n`nDisable account / remove licenses / OneDrive purge / investigate stay MANUAL (not done here). Your own account is skipped.`nNeeds roles: Authentication Administrator (MFA) and a password/User Administrator."
    if ([System.Windows.Forms.MessageBox]::Show($msg, 'Apply recommended', 'YesNo', 'Warning') -ne 'Yes') { Write-Log 'Apply recommended cancelled.' 'Yellow'; return }
    Invoke-Guarded -Name 'Apply recommended' -Action {
        $need = @(); foreach ($j in $apJobs) { foreach ($st in $j.Steps) { $need += $(switch ($st) { 'RequireMFA' { $script:ScopeMfa } 'ResetPassword' { $script:ScopePwd } default { $script:ScopeRevoke } }) } }
        Request-GraphScope @($need | Select-Object -Unique)
        $okU = 0; $badU = 0
        foreach ($j in $apJobs) {
            if ($script:Cancel) { break }
            $upn = "$($j.Row['Entity'])"; $done = 0
            try { $uid = Resolve-RowUserId -Row $j.Row } catch { $badU++; Write-Log "FAILED for ${upn}: $(Get-ErrText $_)" 'Red'; continue }
            foreach ($st in $j.Steps) {
                try { [void](Invoke-UserAction -Action $apMap[$st] -UserId $uid); $done++; Write-Log "  OK: $($apName[$st]) - $upn" 'Green' }
                catch { Write-Log "  FAILED: $($apName[$st]) - ${upn}: $(Get-ErrText $_)" 'Red' }
            }
            $j.Row['Status'] = "Plan applied ($done/$($j.Steps.Count) steps)"
            if ($done -eq $j.Steps.Count) { $okU++ } else { $badU++ }
        }
        [System.Windows.Forms.MessageBox]::Show("Users fully remediated: $okU`nUsers with failed steps: $badU (see the log)", 'Apply recommended') | Out-Null
    }
}

$BtnForcePwd.Add_Click({ Invoke-BulkUserAction -ActCode 'ForcePwdChange' -ActLabel 'Force password change' -ActScopes @($script:ScopePwd) -ActDone 'Password change forced' -SkipSelf -ActWarn "Users must set a new password at their next sign-in (existing sessions keep working until they expire - use REVOKE SESSIONS too).`nCloud accounts only: accounts synced from on-premises AD must be changed in AD.`nNeeds the User-PasswordProfile.ReadWrite.All permission and a password/User Administrator role." }) | Out-Null
$BtnEnableMfa.Add_Click({ Invoke-BulkUserAction -ActCode 'EnableMFA' -ActLabel 'Enable MFA' -ActScopes @($script:ScopeMfa) -ActDone 'MFA enforced' -SkipSelf -ActWarn "Sets per-user MFA to ENFORCED. Users without an MFA method will be asked to register one at next sign-in; old clients that cannot do MFA (legacy auth / app passwords) stop working.`nRedundant if Security Defaults or a Conditional Access policy already requires MFA for them.`nNeeds UserAuthenticationMethod.ReadWrite.All and the Authentication Administrator role." }) | Out-Null
$BtnApplyPlan.Add_Click({ Invoke-ApplyPlan }) | Out-Null

$BtnUserInsight.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $upn = Show-Input -Title 'User Insight' -Message 'Enter the UPN to inspect (e.g. user@contoso.com):'
    if (-not $upn) { return }
    Invoke-Guarded -Name 'User insight' -Action {
        Write-Log "Loading user profile + sign-in activity for $upn ..." 'Blue'
        $u = Invoke-Graph -Uri "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($upn))?`$select=id,displayName,userPrincipalName,mail,jobTitle,department,accountEnabled,createdDateTime,signInActivity,lastPasswordChangeDateTime"
        $riskyTxt = 'n/a'; $riskState = ''
        try {
            $r = Invoke-Graph -Uri "https://graph.microsoft.com/v1.0/identityProtection/riskyUsers/$($u.id)"
            $riskyTxt = "level=$($r.riskLevel)  state=$($r.riskState)  detail=$($r.riskDetail)"
            $riskState = "$($r.riskState)"
        } catch {}
        $lastSign = ''; $lastNonInt = ''; $lastSucc = ''
        if ($u.signInActivity) {
            if ($u.signInActivity.lastSignInDateTime)           { $lastSign   = (Format-Date $u.signInActivity.lastSignInDateTime) }
            if ($u.signInActivity.lastNonInteractiveSignInDateTime) { $lastNonInt = (Format-Date $u.signInActivity.lastNonInteractiveSignInDateTime) }
            if ($u.signInActivity.lastSuccessfulSignInDateTime) { $lastSucc   = (Format-Date $u.signInActivity.lastSuccessfulSignInDateTime) }
        }
        $msg = @(
            "USER INSIGHT", "============",
            "DisplayName        : $($u.displayName)",
            "UPN                : $($u.userPrincipalName)",
            "Mail               : $($u.mail)",
            "Job Title          : $($u.jobTitle)",
            "Department         : $($u.department)",
            "Account Enabled    : $($u.accountEnabled)",
            "Created            : $(Format-Date $u.createdDateTime)",
            "Last Password Chg  : $(Format-Date $u.lastPasswordChangeDateTime)",
            "Last Sign-In       : $lastSign",
            "Last Non-Interact. : $lastNonInt",
            "Last Successful    : $lastSucc",
            "Risk (Identity)    : $riskyTxt",
            "ObjectId           : $($u.id)"
        ) -join "`n"
        Write-Log "Insight for $upn loaded." 'Green'
        [System.Windows.Forms.MessageBox]::Show($msg, "User Insight - $upn") | Out-Null
    }
})

$BtnExportSec.Add_Click({
    if ($script:IsProcessing) { return }
    if ($script:dt.Rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('No findings to export. Run COLLECT FINDINGS first.') | Out-Null; return }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = 'CSV (*.csv)|*.csv'
    $dlg.FileName = "Security_Findings_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    if ($dlg.ShowDialog() -ne 'OK') { return }
    try {
        $script:dv | Select-Object Source,Severity,Title,Entity,Status,Account,Risk,Created,Description,Recommendation,Plan,Link | Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8
        Write-Log "Security findings saved: $($dlg.FileName)" 'Green'
        [System.Windows.Forms.MessageBox]::Show("Exported $($script:dt.Rows.Count) finding(s) to:`n$($dlg.FileName)", 'Export Report') | Out-Null
    } catch { Write-Log "Export failed: $(Get-ErrText $_)" 'Red' }
})

# ======================================================================================
# 17. NON-WORK FILE SCANNER
# ======================================================================================
function Get-DangerExtensionsFromUi {
    return @("$($TxtExtensions.Text)" -split ',' | ForEach-Object { $_.Trim().TrimStart('.').ToLower() } | Where-Object { $_ })
}
function Get-AllowedExtensionsFromUi {
    return @("$($TxtAllowedExt.Text)" -split ',' | ForEach-Object { $_.Trim().TrimStart('.').ToLower() } | Where-Object { $_ })
}
function Get-DriveIdForUpn { param([string]$Upn)
    try {
        $d = Invoke-Graph -Uri "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($Upn))/drive?`$select=id"
        return "$($d.id)"
    } catch { return '' }
}

$BtnScanFiles.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $targets = @(Get-SelectedTargets | Where-Object { $_.Url })
    if ($targets.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one OneDrive row in the Storage tab first.') | Out-Null; return }
    Invoke-Guarded -Name 'Scan files' -Action {
        $dangers = @(Get-DangerExtensionsFromUi)
        $allowed = @(Get-AllowedExtensionsFromUi)
        if ($dangers.Count -eq 0) { throw 'No dangerous extensions configured.' }
        $dangers = @($dangers | Where-Object { $_ -notin $allowed })
        Write-Log "=== FILE SCAN: $($targets.Count) OneDrive(s), extensions: $($dangers -join ', ') ===" 'Blue'
        $GridFiles.Rows.Clear(); $script:ScanFiles.Clear()
        $script:ProgressBar.Maximum = $targets.Count; $script:ProgressBar.Value = 0
        $totalHits = 0
        foreach ($t in $targets) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            Write-Log "Scanning $($t.Upn) ..." 'Blue'
            $driveId = Get-DriveIdForUpn -Upn $t.Upn
            if (-not $driveId) { Write-Log "  no drive for $($t.Upn)" 'Yellow'; continue }
            $next = "https://graph.microsoft.com/v1.0/drives/$driveId/root/delta?`$top=999"
            $count = 0
            while ($next -and -not $script:Cancel) {
                try { $r = Invoke-Graph -Uri $next } catch { Write-Log "  delta error: $(Get-ErrText $_)" 'Red'; break }
                if ($r.value) {
                    foreach ($item in $r.value) {
                        if (-not $item.file) { continue }
                        $ext = ("$($item.name)" -replace '^.*(\.[^.]*)$','$1').ToLower()
                        if ($ext -notmatch '^\.') { continue }
                        if ($ext.TrimStart('.') -notin $dangers) { continue }
                        $sizeMb = [math]::Round([double]($item.size) / 1MB, 2)
                        $mod = ''
                        if ($item.fileSystemInfo -and $item.fileSystemInfo.lastModifiedDateTime) { $mod = (Format-Date $item.fileSystemInfo.lastModifiedDateTime) }
                        [void]$GridFiles.Rows.Add(
                            $false,
                            $t.Upn,
                            "$($item.name)",
                            "$($item.parentReference.path)",
                            $ext,
                            $sizeMb,
                            $mod,
                            $driveId.Substring(0, [math]::Min(8, $driveId.Length)),
                            "$($item.id)"
                        )
                        $count++
                        [void]$script:ScanFiles.Add([PSCustomObject]@{
                            UPN=$t.Upn; DriveId=$driveId; ItemId="$($item.id)"; Name="$($item.name)"; Path="$($item.parentReference.path)"; Ext=$ext; SizeMB=$sizeMb
                        })
                    }
                }
                $next = $r.'@odata.nextLink'
                [System.Windows.Forms.Application]::DoEvents()
            }
            $totalHits += $count
            Write-Log "  $count hit(s) for $($t.Upn)" 'Green'
            Update-FileStats
        }
        Write-Log "=== FILE SCAN COMPLETE: $totalHits file(s) across $($targets.Count) drive(s) ===" 'Green'
        Update-FileStats
    }
})

$BtnSelAllFiles.Add_Click({ foreach ($r in $GridFiles.Rows) { $r.Cells[0].Value = $true }; Update-FileStats })
$BtnSelNoneFiles.Add_Click({ foreach ($r in $GridFiles.Rows) { $r.Cells[0].Value = $false }; Update-FileStats })
$GridFiles.Add_CellValueChanged({ param($s, $e) if ($e.ColumnIndex -eq 0) { Update-FileStats } })
$GridFiles.Add_CurrentCellDirtyStateChanged({ if ($GridFiles.IsCurrentCellDirty) { [void]$GridFiles.CommitEdit('CurrentCellChange') } })

$BtnExportFiles.Add_Click({
    if ($script:IsProcessing) { return }
    if ($GridFiles.Rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Nothing to export.') | Out-Null; return }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = 'CSV (*.csv)|*.csv'
    $dlg.FileName = "NonWorkFiles_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    if ($dlg.ShowDialog() -ne 'OK') { return }
    try {
        $rows = foreach ($r in $GridFiles.Rows) {
            [PSCustomObject]@{
                User = $r.Cells[1].Value; File = $r.Cells[2].Value; Path = $r.Cells[3].Value
                Ext = $r.Cells[4].Value; SizeMB = $r.Cells[5].Value; Modified = $r.Cells[6].Value
                DriveId = $r.Cells[7].Value; ItemId = $r.Cells[8].Value; Selected = $r.Cells[0].Value
            }
        }
        $rows | Export-Csv $dlg.FileName -NoTypeInformation -Encoding UTF8
        Write-Log "File scan report saved: $($dlg.FileName)" 'Green'
    } catch { Write-Log "Export failed: $(Get-ErrText $_)" 'Red' }
})

$BtnDeleteFiles.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $del = @()
    foreach ($r in $GridFiles.Rows) { if ($r.Cells[0].Value -eq $true) { $del += $r } }
    if ($del.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick files to delete.') | Out-Null; return }
    if (-not (Show-Confirm -Title 'Delete Files')) { return }
    $typed = Show-Input -Title 'Type DELETE to confirm' -Message "Type  DELETE  to permanently remove $($del.Count) file(s)."
    if ($typed -cne 'DELETE') { Write-Log 'Delete aborted - confirmation not entered.' 'Yellow'; return }
    Invoke-Guarded -Name 'Delete files' -Action {
        Request-GraphScope $script:ScopeFilesRW
        Write-Log "=== DELETING $($del.Count) FILE(S) ===" 'Red'
        $script:ProgressBar.Maximum = $del.Count; $script:ProgressBar.Value = 0
        $ok = 0; $fail = 0
        foreach ($r in $del) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            $upn = "$($r.Cells[1].Value)"; $itemId = "$($r.Cells[8].Value)"; $name = "$($r.Cells[2].Value)"
            try {
                Invoke-Graph -Method DELETE -Uri "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($upn))/drive/items/$itemId" | Out-Null
                Write-Log "  deleted: $name" 'Green'
                $GridFiles.Rows.Remove($r); $ok++
            } catch {
                Write-Log "  FAILED $name : $(Get-ErrText $_)" 'Red'; $fail++
            }
            Update-FileStats
        }
        Write-Log "=== DELETE COMPLETE: $ok succeeded, $fail failed ===" 'Green'
        [System.Windows.Forms.MessageBox]::Show("Deleted: $ok`nFailed: $fail", 'Delete Files') | Out-Null
    }
})

# ---------- Policy (sync restriction) ----------
$BtnViewPolicy.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -SPO)) { return }
    Invoke-Guarded -Name 'View sync policy' -Action {
        $t = Get-SPOTenant
        $list = "$($t.ExcludedFileExtensions)"
        Write-Log "Tenant ExcludedFileExtensions: $list" 'Blue'
        [System.Windows.Forms.MessageBox]::Show($(if ($list) { $list } else { '(none set)' }), 'Current sync block list') | Out-Null
    }
})

$BtnAddScanned.Add_Click({
    if ($script:ScanFiles.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Run a scan first.') | Out-Null; return }
    $found = @($script:ScanFiles | ForEach-Object { $_.Ext.TrimStart('.') } | Sort-Object -Unique)
    $cur = @("$($TxtPolicyExt.Text)" -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $merged = @(($cur + $found) | Sort-Object -Unique)
    $TxtPolicyExt.Text = ($merged -join ',')
    Write-Log "Added $($found.Count) scanned extension(s) to the block list." 'Green'
})

$BtnApplyPolicy.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -SPO)) { return }
    if (-not (Show-Confirm -Title 'Apply Sync Policy')) { return }
    Invoke-Guarded -Name 'Apply sync policy' -Action {
        $blocked = @("$($TxtPolicyExt.Text)" -split ',' | ForEach-Object { $_.Trim().TrimStart('.').ToLower() } | Where-Object { $_ } | Sort-Object -Unique)
        $allowed = @(Get-AllowedExtensionsFromUi)
        $effective = @($blocked | Where-Object { $_ -notin $allowed })
        if ($effective.Count -eq 0) { throw 'Nothing to apply after subtracting allowed extensions.' }
        Write-Log "Applying $($effective.Count) blocked extension(s) to tenant..." 'Blue'
        Set-SPOTenant -ExcludedFileExtensions ($effective -join ',') -ErrorAction Stop
        Write-Log "Tenant ExcludedFileExtensions updated." 'Green'
        [System.Windows.Forms.MessageBox]::Show("Applied $($effective.Count) extension(s) to the tenant sync block list.", 'Apply Sync Policy') | Out-Null
    }
})

$BtnExportPolicy.Add_Click({
    if ($script:IsProcessing) { return }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = 'Text (*.txt)|*.txt'
    $dlg.FileName = "OneDriveSyncPolicy_$(Get-Date -Format 'yyyyMMdd_HHmmss').txt"
    if ($dlg.ShowDialog() -ne 'OK') { return }
    $blocked = @("$($TxtPolicyExt.Text)" -split ',' | ForEach-Object { $_.Trim().TrimStart('.').ToLower() } | Where-Object { $_ })
    $allowed = @(Get-AllowedExtensionsFromUi)
    $effective = @($blocked | Where-Object { $_ -notin $allowed })
    $txt = @(
        "M365 Super Hero v$($script:Version) - OneDrive Sync Policy export",
        "Generated: $(Get-Date)",
        "",
        "Blocked extensions ($($effective.Count)):",
        ($effective -join ', '),
        "",
        "Allowed override extensions (never blocked):",
        ($allowed -join ', '),
        "",
        "PowerShell command:",
        "Set-SPOTenant -ExcludedFileExtensions '$($effective -join ',')'"
    ) -join "`r`n"
    Set-Content -Path $dlg.FileName -Value $txt -Encoding UTF8
    Write-Log "Policy exported: $($dlg.FileName)" 'Green'
})

# ---------- Extension Inventory ----------
$BtnExtInventory.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $targets = @(Get-SelectedTargets | Where-Object { $_.Url })
    if ($targets.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick OneDrive rows first.') | Out-Null; return }
    Invoke-Guarded -Name 'Extension inventory' -Action {
        Write-Log "=== EXTENSION INVENTORY: $($targets.Count) drive(s) ===" 'Purple'
        $agg = @{}; $perUser = @{}
        $script:ProgressBar.Maximum = $targets.Count; $script:ProgressBar.Value = 0
        foreach ($t in $targets) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            $driveId = Get-DriveIdForUpn -Upn $t.Upn
            if (-not $driveId) { continue }
            $perUser[$t.Upn] = @{}
            $next = "https://graph.microsoft.com/v1.0/drives/$driveId/root/delta?`$top=999"
            while ($next -and -not $script:Cancel) {
                try { $r = Invoke-Graph -Uri $next } catch { break }
                if ($r.value) {
                    foreach ($item in $r.value) {
                        if (-not $item.file) { continue }
                        $ext = ("$($item.name)" -replace '^.*(\.[^.]*)$','$1').ToLower().TrimStart('.')
                        if (-not $ext) { $ext = '(noext)' }
                        if (-not $agg.ContainsKey($ext)) { $agg[$ext] = [PSCustomObject]@{ Ext=$ext; Files=0; Bytes=[double]0; Users=@{} } }
                        $agg[$ext].Files++; $agg[$ext].Bytes += [double]($item.size)
                        $agg[$ext].Users[$t.Upn] = $true
                        if (-not $perUser[$t.Upn].ContainsKey($ext)) { $perUser[$t.Upn][$ext] = [PSCustomObject]@{ Files=0; Bytes=[double]0 } }
                        $perUser[$t.Upn][$ext].Files++; $perUser[$t.Upn][$ext].Bytes += [double]($item.size)
                    }
                }
                $next = $r.'@odata.nextLink'; [System.Windows.Forms.Application]::DoEvents()
            }
            Write-Log "  inventoried $($t.Upn)" 'Subtext'
        }
        $script:ExtInventory = @()
        foreach ($k in $agg.Keys) {
            $script:ExtInventory += [PSCustomObject]@{
                Ext = $k; Files = $agg[$k].Files
                SizeMB = [math]::Round($agg[$k].Bytes / 1MB, 2)
                Users = @($agg[$k].Users.Keys).Count
            }
        }
        $script:ExtInventory = @($script:ExtInventory | Sort-Object -Property Files -Descending)
        $msg = "Extensions found: $($script:ExtInventory.Count)`nTotal files: $(($script:ExtInventory | Measure-Object Files -Sum).Sum)`n`nTop 15:`n" + (($script:ExtInventory | Select-Object -First 15 | ForEach-Object { "  .$($_.Ext)  $($_.Files) files  $($_.Users) users" }) -join "`n")
        Write-Log "Inventory complete: $($script:ExtInventory.Count) extensions" 'Green'
        [System.Windows.Forms.MessageBox]::Show($msg, 'Extension Inventory') | Out-Null
    }
})

$BtnExportInv.Add_Click({
    if ($script:IsProcessing) { return }
    if ($script:ExtInventory.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Run EXTENSION INVENTORY first.') | Out-Null; return }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = $(if ($script:HasExcel) { 'Excel (*.xlsx)|*.xlsx|CSV (*.csv)|*.csv' } else { 'CSV (*.csv)|*.csv' })
    $dlg.FileName = "ExtensionInventory_$(Get-Date -Format 'yyyyMMdd_HHmmss')"
    if ($dlg.ShowDialog() -ne 'OK') { return }
    try {
        if ($dlg.FileName -like '*.xlsx') {
            if (Test-Path $dlg.FileName) { Remove-Item $dlg.FileName -Force }
            $script:ExtInventory | Export-Excel -Path $dlg.FileName -WorksheetName 'ByExtension' -AutoSize -FreezeTopRow -AutoFilter
        } else { $script:ExtInventory | Export-Csv $dlg.FileName -NoTypeInformation -Encoding UTF8 }
        Write-Log "Inventory saved: $($dlg.FileName)" 'Green'
    } catch { Write-Log "Inventory export failed: $(Get-ErrText $_)" 'Red' }
})

# ======================================================================================
# 17b. TAB 6 - STORAGE SYNC (verify real storage, find soft-deleted sites still counted, purge them, track changes)
# ======================================================================================
$TabSync = New-Object System.Windows.Forms.TabPage
$TabSync.Text = '6. Storage Sync'; $TabSync.BackColor = $C.Base
$TabMain.TabPages.Add($TabSync)
$TblSync = New-Object System.Windows.Forms.TableLayoutPanel
$TblSync.Dock = 'Fill'; $TblSync.ColumnCount = 1; $TblSync.RowCount = 4; $TblSync.BackColor = $C.Base
[void]$TblSync.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', 100)))
[void]$TblSync.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
[void]$TblSync.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
[void]$TblSync.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
[void]$TblSync.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('AutoSize')))
$TabSync.Controls.Add($TblSync)

$FlowSs = New-Object System.Windows.Forms.FlowLayoutPanel
$FlowSs.Dock = 'Fill'; $FlowSs.AutoSize = $true; $FlowSs.WrapContents = $true; $FlowSs.BackColor = $C.Base
$FlowSs.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 4)
$BtnSsCheck  = New-Button 'CHECK STORAGE NOW' 170 $C.Blue   $C.Base 'Reads quota, live used storage, the recycle bin and the Microsoft report, then compares with the last check.'
$BtnSsPurge  = New-Button 'PURGE TICKED FROM RECYCLE BIN' 250 $C.Red $C.Base 'Permanently removes the ticked soft-deleted sites. Storage is only released after the purge.'
$BtnSsTrend  = New-Button 'REPORT TREND' 120 $C.Purple $C.Base 'Daily OneDrive / SharePoint storage from the Microsoft usage report (last 30 days).'
$BtnSsExport = New-Button 'EXPORT BIN CSV' 140 $C.Green $C.Base 'Export the recycle bin list.'
$ChkSsAll = New-Object System.Windows.Forms.CheckBox
$ChkSsAll.Text = 'Select all'; $ChkSsAll.AutoSize = $true; $ChkSsAll.ForeColor = $C.Text
$ChkSsAll.Margin = New-Object System.Windows.Forms.Padding(12, 14, 8, 3)
$ChkSsSim = New-Object System.Windows.Forms.CheckBox
$ChkSsSim.Text = 'SIMULATION (dry-run purge)'; $ChkSsSim.AutoSize = $true; $ChkSsSim.ForeColor = $C.Yellow; $ChkSsSim.Checked = [bool]$ChkSim.Checked
$ChkSsSim.Margin = New-Object System.Windows.Forms.Padding(20, 14, 8, 3)
$ChkSsSim.Add_CheckedChanged({ $ChkSim.Checked = $ChkSsSim.Checked })
$ChkSim.Add_CheckedChanged({ $ChkSsSim.Checked = $ChkSim.Checked })
foreach ($ssCtl in @($BtnSsCheck, $BtnSsPurge, $BtnSsTrend, $BtnSsExport, $ChkSsAll, $ChkSsSim)) { $FlowSs.Controls.Add($ssCtl) }
$TblSync.Controls.Add($FlowSs, 0, 0)

$LblSsSummary = New-Label 'Press CHECK STORAGE NOW.' $C.Yellow $FontBold
$LblSsSummary.MaximumSize = New-Object System.Drawing.Size(1350, 0)
$TblSync.Controls.Add($LblSsSummary, 0, 1)

$GridSync = New-Object System.Windows.Forms.DataGridView
$GridSync.Dock = 'Fill'; $GridSync.BackgroundColor = $C.Base; $GridSync.GridColor = $C.Surface0; $GridSync.BorderStyle = 'None'; $GridSync.CellBorderStyle = 'SingleHorizontal'
$GridSync.DefaultCellStyle.BackColor = $C.Base; $GridSync.DefaultCellStyle.ForeColor = $C.Text
$GridSync.DefaultCellStyle.SelectionBackColor = $C.Surface1; $GridSync.DefaultCellStyle.SelectionForeColor = $C.Text
$GridSync.ColumnHeadersDefaultCellStyle.BackColor = $C.Mantle; $GridSync.ColumnHeadersDefaultCellStyle.ForeColor = $C.Blue
$GridSync.ColumnHeadersDefaultCellStyle.Font = $FontBold
$GridSync.EnableHeadersVisualStyles = $false; $GridSync.RowHeadersVisible = $false
$GridSync.SelectionMode = 'FullRowSelect'; $GridSync.AutoSizeColumnsMode = 'Fill'; $GridSync.AllowUserToAddRows = $false
$GridSync.RowTemplate.Height = 26
$ColSs = New-Object System.Windows.Forms.DataGridViewCheckBoxColumn
$ColSs.HeaderText = 'Purge'; $ColSs.FillWeight = 5; $ColSs.SortMode = 'NotSortable'
[void]$GridSync.Columns.Add($ColSs)
foreach ($def in @(@('Recycle-bin site URL', 55), @('Size (GB)', 10), @('Deleted on', 15), @('Days left', 8), @('Result', 25))) {
    $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $col.HeaderText = $def[0]; $col.FillWeight = $def[1]; $col.ReadOnly = $true; $col.SortMode = 'Automatic'
    if ($def[0] -eq 'Size (GB)') { $col.ValueType = [double]; $col.DefaultCellStyle.Format = 'N2' }
    [void]$GridSync.Columns.Add($col)
}
$TblSync.Controls.Add($GridSync, 0, 2)
$GridSync.Add_CurrentCellDirtyStateChanged({ if ($GridSync.IsCurrentCellDirty) { [void]$GridSync.CommitEdit('CurrentCellChange') } })
$ChkSsAll.Add_CheckedChanged({ $GridSync.EndEdit(); foreach ($r in $GridSync.Rows) { $r.Cells[0].Value = $ChkSsAll.Checked } })

$LblSsHint = New-Label 'Why storage does not drop: a deleted OneDrive keeps counting until it is PURGED from the recycle bin; after the purge Microsoft needs hours (sometimes 24-48h) to recalculate. The Admin Center and the Graph report lag behind. Compare "live" numbers here, not the Admin Center.' $C.Subtext
$LblSsHint.MaximumSize = New-Object System.Drawing.Size(1350, 0)
$TblSync.Controls.Add($LblSsHint, 0, 3)

function Get-DeletedPersonalSitesSafe {
    $sizes = @('All', '500', '100')
    foreach ($lim in $sizes) {
        Write-Log "  Reading recycle bin (limit $lim)..." 'Subtext'
        try {
            $r = @(Get-SPODeletedSite -IncludeOnlyPersonalSite -Limit $lim -ErrorAction Stop)
            if ($lim -ne 'All' -and $r.Count -ge [int]$lim) { Write-Log "  WARNING: list limited to $lim - the bin may hold more." 'Yellow' }
            return $r
        } catch {
            $m = Get-ErrText $_
            if ($m -match '(?i)IncludeOnlyPersonalSite|parameter') {
                try { return @(Get-SPODeletedSite -IncludePersonalSite -Limit $lim -ErrorAction Stop | Where-Object { "$($_.Url)" -match '-my\.sharepoint\.com/personal/' }) }
                catch { $m = Get-ErrText $_ }
            }
            if ($m -match '(?i)timed out|timeout|connection was closed|kept alive|forcibly closed|unexpected end|underlying connection') { Write-Log "  Timed out at limit $lim - retrying smaller..." 'Yellow'; continue }
            throw $m
        }
    }
    # fallback: the full list keeps timing out - check the sites that are in the Storage Cleanup grid one by one (fast)
    Write-Log '  Full recycle-bin list timed out. Checking the Storage Cleanup grid sites one by one instead (list may be incomplete).' 'Yellow'
    $script:BinPartial = $true; $found = @()
    foreach ($row in $script:Grid.Rows) {
        $u = "$($row.Cells[4].Value)".Trim(); if (-not $u) { continue }
        $d = Get-DeletedSiteSafe $u
        if ($d) { $found += [PSCustomObject]@{ Url = $u; StorageUsageCurrent = [double]$d.StorageUsageCurrent; DeletionTime = $d.DeletionTime } }
        [System.Windows.Forms.Application]::DoEvents()
    }
    return $found
}

$BtnSsCheck.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -SPO)) { return }
    Invoke-Guarded -Name 'Storage check' -Action {
        Write-Log '=== STORAGE SYNC CHECK ===' 'Blue'
        $script:ProgressBar.Style = 'Marquee'
        $script:BinPartial = $false; $binOk = $false; $quotaTB = 0.0; $allocTB = 0.0; $binGB = 0.0; $binN = 0; $odGB = 0.0; $spGB = 0.0; $repOd = ''; $repSp = ''
        try { $t = Get-SPOTenant; $quotaTB = [double]$t.StorageQuota / 1048576; $allocTB = [double]$t.StorageQuotaAllocated / 1048576; Write-Log ("Tenant quota: {0:N2} TB (allocated to sites {1:N2} TB)" -f $quotaTB, $allocTB) 'Green' }
        catch { Write-Log "Quota unavailable: $(Get-ErrText $_)" 'Yellow' }
        # recycle bin
        $GridSync.Rows.Clear()
        try {
            Write-Log 'Reading the SharePoint recycle bin (deleted OneDrives still counted)...' 'Blue'
            $bin = @(Get-DeletedPersonalSitesSafe)
            $binN = $bin.Count; $binGB = [double](($bin | Measure-Object -Property StorageUsageCurrent -Sum).Sum) / 1024; $binOk = $true
            foreach ($d in ($bin | Sort-Object { [double]$_.StorageUsageCurrent } -Descending)) {
                $left = ''; $on = ''
                if ($d.DeletionTime) { try { $dt0 = [datetime]$d.DeletionTime; $on = $dt0.ToString('yyyy-MM-dd HH:mm'); $left = [math]::Max(0, [int]($dt0.AddDays(93) - (Get-Date)).TotalDays) } catch {} }
                [void]$GridSync.Rows.Add($false, "$($d.Url)", [double][math]::Round([double]$d.StorageUsageCurrent / 1024, 2), $on, "$left", '')
            }
            if ($script:BinPartial) { Write-Log ("Recycle bin (PARTIAL - only grid sites checked): {0} site(s), {1:N2} GB." -f $binN, $binGB) 'Orange' } else { Write-Log ("Recycle bin: {0} personal site(s), {1:N2} GB still counted until purged." -f $binN, $binGB) $(if ($binN -gt 0) { 'Orange' } else { 'Green' }) }
        } catch { Write-Log "Recycle bin read failed - recycle bin size is UNKNOWN (not zero): $(Get-ErrText $_)" 'Red' }
        # live active storage
        try {
            Write-Log 'Summing live OneDrive storage (can take a few minutes)...' 'Blue'
            $od = @(Get-SPOSite -IncludePersonalSite $true -Limit All -Filter "Url -like '-my.sharepoint.com/personal/'" -ErrorAction Stop)
            $odGB = [double](($od | Measure-Object -Property StorageUsageCurrent -Sum).Sum) / 1024
            Write-Log ("Live OneDrive: {0} site(s), {1:N2} GB" -f $od.Count, $odGB) 'Green'
        } catch { Write-Log "OneDrive sum failed: $(Get-ErrText $_)" 'Red' }
        try {
            Write-Log 'Summing live SharePoint site storage...' 'Blue'
            $sp = @(Get-SPOSite -Limit All -ErrorAction Stop | Where-Object { "$($_.Url)" -notmatch '-my\.sharepoint\.com/personal/' })
            $spGB = [double](($sp | Measure-Object -Property StorageUsageCurrent -Sum).Sum) / 1024
            Write-Log ("Live SharePoint: {0} site(s), {1:N2} GB" -f $sp.Count, $spGB) 'Green'
        } catch { Write-Log "SharePoint sum failed: $(Get-ErrText $_)" 'Red' }
        # Microsoft usage report (lags)
        if ($script:ConnectedGraph) {
            foreach ($rep in @(@('OneDrive', "getOneDriveUsageStorage(period='D30')"), @('SharePoint', "getSharePointSiteUsageStorage(period='D30')"))) {
                try {
                    $rows = @(Get-ReportCsv $rep[1])
                    $cB = Get-ColName $rows[0] 'Storage Used'; $cD = Get-ColName $rows[0] '^Report Date$'
                    $last = @($rows | Sort-Object { [datetime]::Parse($_.$cD, [Globalization.CultureInfo]::InvariantCulture) })[-1]
                    $v = [double]$last.$cB / 1GB
                    if ($rep[0] -eq 'OneDrive') { $repOd = ("{0:N2} GB ({1})" -f $v, $last.$cD) } else { $repSp = ("{0:N2} GB ({1})" -f $v, $last.$cD) }
                } catch { Write-Log "$($rep[0]) report unavailable: $(Get-ErrText $_)" 'Yellow' }
            }
            Write-Log "Microsoft report (lags 24-48h): OneDrive $repOd | SharePoint $repSp" 'Subtext'
        }
        # compare with the previous check
        $snap = Join-Path $script:LogDir 'StorageSnapshots2.csv'; $delta = 'first check - nothing to compare'
        $binKnown = ($binOk -and -not $script:BinPartial)
        try {
            if (Test-Path $snap) {
                $prev = @(Import-Csv $snap)[-1]
                $dOd = $odGB - [double]$prev.LiveOneDriveGB; $dSp = $spGB - [double]$prev.LiveSharePointGB
                $delta = ("since {0}: OneDrive {1:+0.00;-0.00} GB | SharePoint {2:+0.00;-0.00} GB" -f $prev.Time, $dOd, $dSp)
                if ($binKnown -and $prev.BinKnown -eq 'Yes') { $delta += (" | recycle bin {0:+0.00;-0.00} GB" -f ($binGB - [double]$prev.RecycleBinGB)) } else { $delta += ' | recycle bin: not comparable (unknown in one of the checks)' }
            }
            [PSCustomObject]@{ Time = (Get-Date).ToString('yyyy-MM-dd HH:mm'); QuotaTB = [math]::Round($quotaTB, 2); LiveOneDriveGB = [math]::Round($odGB, 2); LiveSharePointGB = [math]::Round($spGB, 2); BinKnown = $(if ($binKnown) { 'Yes' } else { 'No' }); RecycleBinGB = $(if ($binKnown) { [math]::Round($binGB, 2) } else { '' }); RecycleBinSites = $(if ($binKnown) { $binN } else { '' }) } | Export-Csv $snap -NoTypeInformation -Append -Encoding UTF8
        } catch { Write-Log "Snapshot compare failed: $(Get-ErrText $_)" 'Yellow' }
        $usedTB = ($odGB + $spGB + $(if ($binOk) { $binGB } else { 0 })) / 1024
        $binTxt = if (-not $binOk) { 'UNKNOWN (read timed out - not zero)' } elseif ($script:BinPartial) { ("{0:N1} GB in {1} site(s) - PARTIAL, only grid sites checked" -f $binGB, $binN) } else { ("{0:N1} GB in {1} site(s)" -f $binGB, $binN) }
        $LblSsSummary.Text = ("Quota {0:N2} TB | Live used (OneDrive + SharePoint{1}) {2:N2} TB | OneDrive {3:N1} GB | SharePoint {4:N1} GB | Recycle bin {5}`r`nChange {6}" -f $quotaTB, $(if ($binOk) { ' + recycle bin' } else { '; recycle bin not included' }), $usedTB, $odGB, $spGB, $binTxt, $delta)
        Write-Log "Change $delta" 'Yellow'
        if ($binN -gt 0) { Write-Log "Next: tick the recycle-bin sites and press PURGE TICKED - they keep counting until purged." 'Orange' }
        Write-Log '=== STORAGE CHECK DONE ===' 'Green'
    }
})

$BtnSsPurge.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -SPO)) { return }
    $GridSync.EndEdit(); $rows = @(); foreach ($r in $GridSync.Rows) { if ($r.Cells[0].Value -eq $true) { $rows += $r } }
    if ($rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick recycle-bin sites first (run CHECK STORAGE NOW).') | Out-Null; return }
    $sim = [bool]$ChkSim.Checked
    $gb = 0.0; foreach ($r in $rows) { $gb += [double]$r.Cells[2].Value }
    $head = if ($sim) { 'SIMULATION - nothing will be changed.' } else { 'This PERMANENTLY deletes these sites and cannot be undone.' }
    if ([System.Windows.Forms.MessageBox]::Show("$head`n`n$($rows.Count) recycle-bin site(s), about $($gb.ToString('N2')) GB.`n`nProceed?", 'Purge recycle bin', 'YesNo', 'Warning') -ne 'Yes') { return }
    if (-not $sim) { $typed = Show-Input -Title 'Type PURGE to confirm' -Message "Type  PURGE  to permanently delete $($rows.Count) site(s) from the recycle bin."; if ($typed -cne 'PURGE') { Write-Log 'Purge aborted.' 'Yellow'; return } }
    Invoke-Guarded -Name 'Purge recycle bin' -Action {
        Write-Log $(if ($sim) { '=== RECYCLE-BIN PURGE (SIMULATION) ===' } else { '=== RECYCLE-BIN PURGE ===' }) 'Red'
        $script:ProgressBar.Maximum = $rows.Count; $script:ProgressBar.Value = 0; $ok = 0; $fail = 0; $freed = 0.0
        foreach ($r in $rows) {
            if ($script:Cancel) { Write-Log 'Cancelled.' 'Yellow'; break }
            $script:ProgressBar.Value++; $url = "$($r.Cells[1].Value)"; $size = [double]$r.Cells[2].Value
            if ($sim) { $r.Cells[5].Value = 'Simulation: would purge'; Write-Log "[SIMULATION] would purge $url ($size GB)" 'Yellow'; $ok++; continue }
            try {
                Remove-SPODeletedSite -Identity $url -Confirm:$false -ErrorAction Stop
                $r.Cells[5].Value = 'Purged'; $r.Cells[5].Style.ForeColor = $script:Colors.Green; $ok++; $freed += $size
                Write-Log "PURGED $url ($size GB)" 'Green'
            } catch {
                $m = Get-ErrText $_; $r.Cells[5].Value = "Failed: $m"; $r.Cells[5].Style.ForeColor = $script:Colors.Red; $fail++
                Write-Log "FAILED $url : $m" 'Red'
            }
            [System.Windows.Forms.Application]::DoEvents()
        }
        $script:TotalFreed += $freed
        Write-Log "=== PURGE DONE: $ok ok, $fail failed, $($freed.ToString('N2')) GB released (storage numbers update after Microsoft recalculates - re-run CHECK STORAGE NOW in a few hours) ===" 'Green'
        [System.Windows.Forms.MessageBox]::Show("Purged: $ok`nFailed: $fail`nReleased: $($freed.ToString('N2')) GB`n`nRe-run CHECK STORAGE NOW in a few hours to see the drop.", 'Recycle-bin purge') | Out-Null
    }
})

$BtnSsTrend.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    Invoke-Guarded -Name 'Report trend' -Action {
        $lines = @('Daily storage from the Microsoft usage report (GB) - the drop shows here 24-48h after a purge:', '')
        foreach ($rep in @(@('OneDrive', "getOneDriveUsageStorage(period='D30')"), @('SharePoint', "getSharePointSiteUsageStorage(period='D30')"))) {
            try {
                $rows = @(Get-ReportCsv $rep[1]); $cB = Get-ColName $rows[0] 'Storage Used'; $cD = Get-ColName $rows[0] '^Report Date$'
                $sorted = @($rows | Sort-Object { [datetime]::Parse($_.$cD, [Globalization.CultureInfo]::InvariantCulture) })
                $lines += $rep[0]
                foreach ($x in ($sorted | Select-Object -Last 10)) { $lines += ("  {0}  {1,12:N2}" -f $x.$cD, ([double]$x.$cB / 1GB)) }
                $lines += ''
            } catch { $lines += "$($rep[0]) report unavailable: $(Get-ErrText $_)" }
        }
        foreach ($l in $lines) { Write-Log $l 'Subtext' }
        [System.Windows.Forms.MessageBox]::Show(($lines -join "`n"), 'Storage report trend') | Out-Null
    }
})

$BtnSsExport.Add_Click({
    if ($script:IsProcessing) { return }
    if ($GridSync.Rows.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Nothing to export. Run CHECK STORAGE NOW first.') | Out-Null; return }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = 'CSV (*.csv)|*.csv'; $dlg.FileName = "RecycleBin_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    if ($dlg.ShowDialog() -ne 'OK') { return }
    $out = foreach ($r in $GridSync.Rows) { [PSCustomObject]@{ Url = $r.Cells[1].Value; SizeGB = $r.Cells[2].Value; DeletedOn = $r.Cells[3].Value; DaysLeft = $r.Cells[4].Value; Result = $r.Cells[5].Value } }
    $out | Export-Csv $dlg.FileName -NoTypeInformation -Encoding UTF8
    Write-Log "Recycle-bin list saved: $($dlg.FileName)" 'Green'
})

# ======================================================================================
# 17d. TAB 4 + TAB 5 HANDLERS (Tenant Power Admin / Teams Guardian)
# ======================================================================================
$script:SkuById = @{}; $script:SkuByName = @{}
$BtnTickAdmin.Add_Click({
    $GridAdmin.EndEdit(); $new = $true
    if ($GridAdmin.Rows.Count -gt 0 -and $GridAdmin.Rows[0].Cells[0].Value -eq $true) { $new = $false }
    foreach ($r in $GridAdmin.Rows) { $r.Cells[0].Value = $new }
})
$BtnTickTeams.Add_Click({
    $GridTeams.EndEdit(); $new = $true
    if ($GridTeams.Rows.Count -gt 0 -and $GridTeams.Rows[0].Cells[0].Value -eq $true) { $new = $false }
    foreach ($r in $GridTeams.Rows) { $r.Cells[0].Value = $new }
})
function Get-AdminTicked {
    $GridAdmin.EndEdit(); $l = @()
    foreach ($r in $GridAdmin.Rows) { if ($r.Cells[0].Value -eq $true) { $l += [PSCustomObject]@{ Row = $r; Name = "$($r.Cells[1].Value)"; Upn = "$($r.Cells[2].Value)"; Id = "$($r.Cells[6].Value)"; SkuIds = @("$($r.Cells[7].Value)" -split ',' | Where-Object { $_ }) } } }
    return $l
}

$BtnLoadUsers.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    Invoke-Guarded -Name 'Load users' -Action {
        Write-Log 'Reading license catalog (subscribedSkus)...' 'Blue'
        $script:SkuById = @{}; $script:SkuByName = @{}
        $skus = Get-GraphPaged -Uri 'https://graph.microsoft.com/v1.0/subscribedSkus'
        $skuLines = @()
        foreach ($s in $skus) {
            $script:SkuById["$($s.skuId)"] = "$($s.skuPartNumber)"; $script:SkuByName["$($s.skuPartNumber)".ToUpper()] = "$($s.skuId)"
            $free = [int]$s.prepaidUnits.enabled - [int]$s.consumedUnits
            $skuLines += "$($s.skuPartNumber) ($free free)"
        }
        if ($skuLines.Count -gt 0) {
            Write-Log ('Tenant SKUs: ' + ($skuLines -join ' | ')) 'Subtext'
            Write-Log 'Type the SKU part number(s) you want into the SKU box before pressing ASSIGN LICENSE.' 'Yellow'
        }

        Write-Log 'Reading all users from Entra ID...' 'Blue'
        $users = Get-GraphPaged -Uri ('https://graph.microsoft.com/v1.0/users?$select=id,displayName,userPrincipalName,accountEnabled,assignedLicenses&$top=999') -Label 'Users'

        $mbx = @{}
        if ($script:ConnectedExchange) {
            try {
                Write-Log 'Reading mailbox types from Exchange Online...' 'Blue'
                foreach ($m in @(Get-EXOMailbox -ResultSize Unlimited -Properties UserPrincipalName, RecipientTypeDetails -ErrorAction Stop)) {
                    $mbx["$($m.UserPrincipalName)".ToLower()] = "$($m.RecipientTypeDetails)"
                    if ($m.PrimarySmtpAddress) { $mbx["$($m.PrimarySmtpAddress)".ToLower()] = "$($m.RecipientTypeDetails)" }
                }
            } catch { Write-Log "Mailbox types unavailable: $(Get-ErrText $_)" 'Yellow' }
        } else { Write-Log 'Exchange not connected - Mailbox Type left empty.' 'Yellow' }

        $GridAdmin.SuspendLayout(); $GridAdmin.Rows.Clear()
        foreach ($u in $users) {
            $ids = @($u.assignedLicenses | ForEach-Object { "$($_.skuId)" })
            $names = @($ids | ForEach-Object { if ($script:SkuById.ContainsKey($_)) { $script:SkuById[$_] } else { $_ } })
            $upn = "$($u.userPrincipalName)"
            $en = $(if ($u.accountEnabled -eq $false) { 'Disabled' } else { 'Enabled' })
            [void]$GridAdmin.Rows.Add($false, "$($u.displayName)", $upn, $en, ($names -join ', '), $mbx[$upn.ToLower()], "$($u.id)", ($ids -join ','))
        }
        $GridAdmin.ResumeLayout()
        Write-Log "Loaded $($GridAdmin.Rows.Count) user(s)." 'Green'
    }
})

$BtnAssignLic.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $t = @(Get-AdminTicked); if ($t.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one user.') | Out-Null; return }
    $want = @("$($TxtSku.Text)" -split ',' | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ })
    $ids = @(); $bad = @()
    foreach ($w in $want) { if ($script:SkuByName.ContainsKey($w)) { $ids += $script:SkuByName[$w] } else { $bad += $w } }
    if ($bad.Count -gt 0 -or $ids.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show("Unknown SKU(s): $($bad -join ', ')`nPress LOAD ALL USERS first, then type SKU part numbers from the tenant list in the log.") | Out-Null; return }
    if (-not (Show-Confirm -Title 'Assign License' -WhatItDoes "Assign $($want -join ', ') to $($t.Count) user(s)." -Warning 'Users need a Usage Location set, and free seats must exist.' -ConfirmColor 'Green')) { return }
    Invoke-Guarded -Name 'Assign license' -Action {
        $script:ProgressBar.Maximum = $t.Count; $script:ProgressBar.Value = 0; $ok = 0; $fail = 0
        foreach ($x in $t) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            try {
                $add = @(); foreach ($i in $ids) { $add += @{ skuId = $i; disabledPlans = @() } }
                [void](Invoke-Graph -Method POST -Uri "https://graph.microsoft.com/v1.0/users/$($x.Id)/assignLicense" -Body @{ addLicenses = $add; removeLicenses = @() })
                $x.Row.Cells[4].Value = (($x.Row.Cells[4].Value, ($want -join ', ')) | Where-Object { $_ }) -join ', '; $ok++
            } catch { $fail++; Write-Log "  $($x.Upn): $(Get-ErrText $_)" 'Red' }
        }
        Write-Log "Assign license finished: $ok OK, $fail failed." 'Green'
    }
})

$BtnRemoveLic.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $t = @(Get-AdminTicked | Where-Object { $_.Upn -ne $script:AdminUpn -and $_.SkuIds.Count -gt 0 })
    if ($t.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick users that have licenses (your own account is skipped).') | Out-Null; return }
    if (-not (Show-Confirm -Title 'Remove License' -WhatItDoes "Remove ALL licenses from $($t.Count) user(s)." -Warning 'The mailbox and OneDrive enter the 30-day deletion countdown after the license is gone. Convert to Shared first if the mailbox must be kept.' -ConfirmColor 'Red')) { return }
    Invoke-Guarded -Name 'Remove license' -Action {
        $script:ProgressBar.Maximum = $t.Count; $script:ProgressBar.Value = 0; $ok = 0; $fail = 0
        foreach ($x in $t) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            try {
                [void](Invoke-Graph -Method POST -Uri "https://graph.microsoft.com/v1.0/users/$($x.Id)/assignLicense" -Body @{ addLicenses = @(); removeLicenses = @($x.SkuIds) })
                $x.Row.Cells[4].Value = ''; $x.Row.Cells[7].Value = ''; $ok++
            } catch { $fail++; Write-Log "  $($x.Upn): $(Get-ErrText $_)" 'Red' }
        }
        Write-Log "Remove license finished: $ok OK, $fail failed." 'Green'
    }
})

$BtnConvertShared.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Exchange)) { return }
    $t = @(Get-AdminTicked); if ($t.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one user.') | Out-Null; return }
    if (-not (Show-Confirm -Title 'Convert to Shared Mailbox' -WhatItDoes "Convert $($t.Count) mailbox(es) to Shared mailboxes." -Warning 'Mailboxes over 50 GB (or on hold) still need a license. Remove the license only AFTER the conversion shows as SharedMailbox.' -ConfirmColor 'Orange')) { return }
    Invoke-Guarded -Name 'Convert to shared' -Action {
        $script:ProgressBar.Maximum = $t.Count; $script:ProgressBar.Value = 0; $ok = 0; $fail = 0
        foreach ($x in $t) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            try { Set-Mailbox -Identity $x.Upn -Type Shared -ErrorAction Stop; $x.Row.Cells[5].Value = 'SharedMailbox'; $ok++ }
            catch { $fail++; Write-Log "  $($x.Upn): $(Get-ErrText $_)" 'Red' }
        }
        Write-Log "Convert to shared finished: $ok OK, $fail failed." 'Green'
    }
})

$BtnLitHold.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Exchange)) { return }
    $t = @(Get-AdminTicked); if ($t.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one user.') | Out-Null; return }
    $days = Show-Input -Title 'Litigation hold' -Message "Hold duration in days for $($t.Count) mailbox(es).`nLeave EMPTY for an unlimited hold." -Default ''
    if ($null -eq $days) { return }
    $d = 0; if ("$days".Trim() -and -not [int]::TryParse("$days".Trim(), [ref]$d)) { [System.Windows.Forms.MessageBox]::Show('Enter a number or leave empty.') | Out-Null; return }
    if (-not (Show-Confirm -Title 'Enable Litigation Hold' -WhatItDoes "Place $($t.Count) mailbox(es) on Litigation Hold." -Warning 'Needs Exchange Online Plan 2 (or an archive/hold license) per mailbox.' -ConfirmColor 'Purple')) { return }
    Invoke-Guarded -Name 'Litigation hold' -Action {
        $script:ProgressBar.Maximum = $t.Count; $script:ProgressBar.Value = 0; $ok = 0; $fail = 0
        foreach ($x in $t) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            try {
                if ($d -gt 0) { Set-Mailbox -Identity $x.Upn -LitigationHoldEnabled $true -LitigationHoldDuration $d -ErrorAction Stop }
                else { Set-Mailbox -Identity $x.Upn -LitigationHoldEnabled $true -ErrorAction Stop }
                $ok++
            } catch { $fail++; Write-Log "  $($x.Upn): $(Get-ErrText $_)" 'Red' }
        }
        Write-Log "Litigation hold finished: $ok OK, $fail failed." 'Green'
    }
})

# ======================================================================================
# 17e. TAB 5 - TEAMS GUARDIAN (handlers)
# ======================================================================================
$BtnScanTeams.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    Invoke-Guarded -Name 'Scan inactive Teams' -Action {
        Write-Log 'Downloading Teams activity report (90 days)...' 'Blue'
        $rows = @(Get-ReportCsv "getTeamsTeamActivityDetails(period='D90')")
        if ($rows.Count -eq 0) { throw 'The Teams activity report is empty.' }
        $cId = Get-ColName $rows[0] 'Team Id'; $cName = Get-ColName $rows[0] 'Team Name'; $cType = Get-ColName $rows[0] 'Team Type'
        $cAct = Get-ColName $rows[0] 'Last Activity Date'; $cDel = Get-ColName $rows[0] 'Is Deleted'
        if (-not $cId -or -not $cName) { throw 'Unexpected report columns.' }
        $GridTeams.Rows.Clear(); $n = 0
        foreach ($r in $rows) {
            if ($cDel -and "$($r.$cDel)" -eq 'True') { continue }
            $last = $(if ($cAct) { "$($r.$cAct)" } else { '' })
            # The D90 report only fills "Last Activity Date" when something happened in the last 90 days.
            if ($last) { continue }
            [void]$GridTeams.Rows.Add($false, "$($r.$cName)", $(if ($cType) { "$($r.$cType)" } else { '' }), 'No activity in 90 days', "$($r.$cId)")
            $n++
        }
        if ($n -gt 0 -and "$($GridTeams.Rows[0].Cells[1].Value)" -match '^[0-9A-Fa-f]{32}$') { Write-Log 'Team names look concealed - untick "Display concealed user, group and site names" in M365 admin center > Settings > Reports.' 'Yellow' }
        Write-Log "Found $n inactive Team(s) (no activity in 90 days) out of $($rows.Count)." 'Green'
    }
})

function Get-TeamsTicked {
    $GridTeams.EndEdit(); $l = @()
    foreach ($r in $GridTeams.Rows) { if ($r.Cells[0].Value -eq $true) { $l += [PSCustomObject]@{ Row = $r; Name = "$($r.Cells[1].Value)"; Id = "$($r.Cells[4].Value)" } } }
    return $l
}
$BtnArchiveTeams.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $t = @(Get-TeamsTicked); if ($t.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one Team.') | Out-Null; return }
    if (-not (Show-Confirm -Title 'Archive Teams' -WhatItDoes "Archive $($t.Count) Team(s): they become read-only; nothing is deleted." -Warning 'Reversible from the Teams admin center (Unarchive).' -ConfirmColor 'Yellow')) { return }
    Invoke-Guarded -Name 'Archive Teams' -Action {
        $script:ProgressBar.Maximum = $t.Count; $script:ProgressBar.Value = 0; $ok = 0; $fail = 0
        foreach ($x in $t) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            try { [void](Invoke-Graph -Method POST -Uri "https://graph.microsoft.com/v1.0/teams/$($x.Id)/archive" -Body @{}); $x.Row.Cells[3].Value = 'Archive requested'; $ok++ }
            catch { $fail++; Write-Log "  $($x.Name): $(Get-ErrText $_)" 'Red' }
        }
        Write-Log "Archive finished: $ok requested, $fail failed (archiving completes asynchronously)." 'Green'
    }
})
$BtnDeleteTeams.Add_Click({
    if ($script:IsProcessing) { return }
    if (-not (Require-Services -Graph)) { return }
    $t = @(Get-TeamsTicked); if ($t.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show('Tick at least one Team.') | Out-Null; return }
    if (-not (Show-Confirm -Title 'Delete Teams' -WhatItDoes "Delete $($t.Count) Team(s) (Microsoft 365 Group + Team + SharePoint site)." -Warning 'Soft-deleted for 30 days (restorable from Entra deleted groups), then gone for good.' -ConfirmColor 'Red')) { return }
    Invoke-Guarded -Name 'Delete Teams' -Action {
        $script:ProgressBar.Maximum = $t.Count; $script:ProgressBar.Value = 0; $ok = 0; $fail = 0
        foreach ($x in $t) {
            if ($script:Cancel) { break }
            $script:ProgressBar.Value++
            try { [void](Invoke-Graph -Method DELETE -Uri "https://graph.microsoft.com/v1.0/groups/$($x.Id)"); $x.Row.Cells[3].Value = 'Deleted'; $ok++ }
            catch { $fail++; Write-Log "  $($x.Name): $(Get-ErrText $_)" 'Red' }
        }
        Write-Log "Delete finished: $ok deleted, $fail failed." 'Green'
    }
})


# ======================================================================================
# 18. RUN
# ======================================================================================
$Form.Add_Shown({
    Write-Log "M365 God-Tier Admin v$($script:Version) ready. Log: $($script:LogFile)" 'Green'
    Write-Log 'Tip (v4.2): PHL SCAN / PHL CLEAN (tab 1) empty the Preservation Hold Library of the ticked OneDrives. Keep SIMULATION ticked for a dry-run first.' 'Subtext'
    Write-Log 'Tip: use FORCE SYNC after SAFE PURGE to verify replication + refresh storage numbers.' 'Subtext'
    Write-Log 'Tip: SCAN ALL SPO SITES now reads all users in bulk - statuses appear within a minute or two.' 'Subtext'
    $TxtUrl.Focus() | Out-Null
})

[void]$Form.ShowDialog()
