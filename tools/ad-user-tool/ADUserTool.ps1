#requires -Version 5.1
<#
.SYNOPSIS
    Kleine GUI für Active Directory und Exchange:
    Benutzer anlegen, Gruppen zuweisen, Proxyadressen, E-Mail und Telefon setzen,
    Mail-Weiterleitungen für eine bestimmte Zeit (Standard 30 Tage) mit Meldung nach Ablauf.

.DESCRIPTION
    Anmeldung (jeweils interaktiv, Kennwörter werden nie gespeichert):
      - Active Directory: Anmeldedialog (DOMÄNE\Benutzer + Kennwort).
      - Exchange Online:  Microsoft-Anmeldefenster (Modern Auth, MFA möglich).
      - Exchange On-Prem: Anmeldedialog, Remote-PowerShell auf den Exchange-Server.

    Weiterleitungen werden in %APPDATA%\ADUserTool\weiterleitungen.json vermerkt.
    Nach Ablauf erscheint eine Meldung:
      - bei jedem Start des Tools, und
      - über eine geplante Aufgabe in der Windows-Aufgabenplanung (optional, Standard: an),
        auch wenn das Tool nicht offen ist. Die Meldung bietet an, die Weiterleitung
        direkt zu entfernen (dazu wird wieder interaktiv an Exchange angemeldet).

.PARAMETER CheckExpired
    Wird von der geplanten Aufgabe verwendet: zeigt nur die Meldung zu abgelaufenen Weiterleitungen.

.NOTES
    Voraussetzungen:
      - Windows PowerShell 5.1
      - RSAT: Modul ActiveDirectory
      - für Exchange Online: Install-Module ExchangeOnlineManagement -Scope CurrentUser
    Start:  powershell.exe -ExecutionPolicy Bypass -File .\ADUserTool.ps1
#>
[CmdletBinding()]
param([switch]$CheckExpired)

# WinForms braucht STA. Falls nötig, neu starten.
if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    $argsList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-STA', '-File', "`"$PSCommandPath`"")
    if ($CheckExpired) { $argsList += '-CheckExpired' }
    Start-Process powershell.exe -ArgumentList $argsList
    return
}

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# --------------------------------------------------------------------------------------------
# Pfade, Zustand
# --------------------------------------------------------------------------------------------
$script:ScriptPath = $PSCommandPath
$script:DataDir    = Join-Path $env:APPDATA 'ADUserTool'
$script:StateFile  = Join-Path $script:DataDir 'weiterleitungen.json'
$script:ConfigFile = Join-Path $script:DataDir 'config.json'
$script:LogFile    = Join-Path $script:DataDir 'aktionen.log'
if (-not (Test-Path $script:DataDir)) { New-Item -ItemType Directory -Path $script:DataDir -Force | Out-Null }

$script:Inv          = [Globalization.CultureInfo]::InvariantCulture
$script:DateFormat   = 'yyyy-MM-ddTHH:mm:ss'
$script:AdCred       = $null
$script:AdServer     = ''
$script:AdDomain     = $null
$script:ExConnected  = $false
$script:ExType       = ''
$script:ExSession    = $null
$script:CurrentUser  = $null
$script:UserResults  = @()
$script:GroupResults = @()
$script:CurrentGroups = @()
$script:OuDns        = @()
$script:Rng          = [Security.Cryptography.RandomNumberGenerator]::Create()

# --------------------------------------------------------------------------------------------
# Hilfsfunktionen
# --------------------------------------------------------------------------------------------
function Write-Log([string]$Message) {
    $line = '{0}  {1}  {2}' -f (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'), $env:USERNAME, $Message
    Add-Content -Path $script:LogFile -Value $line -Encoding UTF8
}

function Show-Msg([string]$Text, [string]$Title = 'AD User Tool',
                  [string]$Buttons = 'OK', [string]$Icon = 'Information') {
    # Bei der geplanten Aufgabe gibt es kein Fenster: Meldung in den Vordergrund holen.
    if ($CheckExpired) {
        return [System.Windows.Forms.MessageBox]::Show($Text, $Title, $Buttons, $Icon, 'Button1', 'DefaultDesktopOnly')
    }
    return [System.Windows.Forms.MessageBox]::Show($Text, $Title, $Buttons, $Icon)
}
function Show-Info([string]$Text)   { [void](Show-Msg $Text 'AD User Tool' 'OK' 'Information') }
function Show-Error([string]$Text)  { [void](Show-Msg $Text 'Fehler' 'OK' 'Error') }
function Confirm-Action([string]$Text) { (Show-Msg $Text 'Bestätigen' 'YesNo' 'Question') -eq 'Yes' }

function Invoke-Safe([scriptblock]$Action) {
    try {
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
        & $Action
    } catch {
        $msg = $_.Exception.Message
        Write-Log "FEHLER: $msg"
        Show-Error $msg
    } finally {
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default
    }
}

function Get-Config {
    $cfg = [pscustomobject]@{ DomainController = ''; AdUser = ''; ExchangeType = 'Exchange Online'; ExchangeServer = '' }
    if (Test-Path $script:ConfigFile) {
        try {
            $saved = Get-Content $script:ConfigFile -Raw -Encoding UTF8 | ConvertFrom-Json
            foreach ($p in $saved.PSObject.Properties) { $cfg.($p.Name) = $p.Value }
        } catch { }
    }
    $cfg
}
function Save-Config($Cfg) { $Cfg | ConvertTo-Json | Set-Content -Path $script:ConfigFile -Encoding UTF8 }

function ConvertTo-Date($Value) {
    if ($Value -is [datetime]) { return $Value }
    [datetime]::ParseExact([string]$Value, $script:DateFormat, $script:Inv)
}
function Format-Date($Value) { (ConvertTo-Date $Value).ToString('dd.MM.yyyy HH:mm') }

function Get-Forwardings {
    if (-not (Test-Path $script:StateFile)) { return }
    $raw = Get-Content $script:StateFile -Raw -Encoding UTF8
    if ([string]::IsNullOrWhiteSpace($raw)) { return }
    $data = ConvertFrom-Json $raw
    foreach ($item in $data) { $item }      # einzeln ausgeben (PS 5.1 gibt Arrays als ein Objekt zurück)
}
function Save-Forwardings($List) {
    ConvertTo-Json -InputObject @($List) -Depth 3 | Set-Content -Path $script:StateFile -Encoding UTF8
}
function Get-ExpiredForwardings {
    $now = Get-Date
    @(Get-Forwardings | Where-Object { (ConvertTo-Date $_.ExpiresOn) -le $now })
}

function Test-Email([string]$Address) { $Address -match '^[^@\s]+@[^@\s]+\.[^@\s]+$' }

function ConvertTo-LdapValue([string]$Value) {
    $Value -replace '\\', '\5c' -replace '\*', '\2a' -replace '\(', '\28' -replace '\)', '\29' -replace "`0", '\00'
}

function ConvertTo-LoginName([string]$Text) {
    $s = $Text.Trim() -replace 'ä', 'ae' -replace 'ö', 'oe' -replace 'ü', 'ue' -replace 'ß', 'ss'
    $s = ($s.Normalize([Text.NormalizationForm]::FormD) -replace '\p{Mn}', '').ToLowerInvariant()
    $s -replace '\s+', '' -replace '[^a-z0-9\.\-_]', ''
}

function Get-CryptoInt([int]$Max) {
    $bytes = New-Object byte[] 4
    $script:Rng.GetBytes($bytes)
    [int]([BitConverter]::ToUInt32($bytes, 0) % [uint32]$Max)
}
function New-RandomPassword([int]$Length = 16) {
    $sets = @('ABCDEFGHJKLMNPQRSTUVWXYZ', 'abcdefghijkmnopqrstuvwxyz', '23456789', '!$%&*+-=?@#')
    $all = -join $sets
    $chars = New-Object System.Collections.Generic.List[char]
    foreach ($s in $sets) { $chars.Add($s[(Get-CryptoInt $s.Length)]) }
    while ($chars.Count -lt $Length) { $chars.Add($all[(Get-CryptoInt $all.Length)]) }
    -join ($chars | Sort-Object { Get-CryptoInt 1000000 })
}

function Read-Credential([string]$Message, [string]$UserName) {
    try {
        if ($UserName) { Get-Credential -Message $Message -UserName $UserName }
        else           { Get-Credential -Message $Message }
    } catch { $null }
}

# --------------------------------------------------------------------------------------------
# Anmeldung AD / Exchange (interaktiv)
# --------------------------------------------------------------------------------------------
function Get-AdParams {
    $p = @{}
    if ($script:AdServer) { $p.Server = $script:AdServer }
    if ($script:AdCred)   { $p.Credential = $script:AdCred }
    $p
}

function Assert-AD {
    if (-not $script:AdCred) { throw 'Bitte zuerst im Register "Anmeldung" am Active Directory anmelden.' }
}
function Assert-Exchange {
    # Nicht verbunden? Dann automatisch verbinden (Standard: Exchange Online, interaktive Anmeldung).
    if ($script:ExConnected) { return }
    $type = 'Exchange Online'; $server = ''
    if (Get-Variable -Name cbExType -Scope Script -ErrorAction SilentlyContinue) {
        $type = [string]$script:cbExType.SelectedItem; $server = $script:tbExServer.Text.Trim()
    } else {
        $c = Get-Config; if ($c.ExchangeType) { $type = $c.ExchangeType }; $server = $c.ExchangeServer
    }
    if (-not (Connect-ExchangeInteractive $type $server)) { throw 'Keine Verbindung zu Exchange (Anmeldung abgebrochen).' }
    if (Get-Command Update-Status -ErrorAction SilentlyContinue) { Update-Status }
}

function Import-RequiredModule([string]$Name, [switch]$Install) {
    # Lädt ein Modul; mit -Install wird es bei Bedarf aus der PowerShell Gallery installiert (nur für den eigenen Benutzer).
    if (Get-Module -Name $Name) { return }
    if (-not (Get-Module -ListAvailable -Name $Name)) {
        if ($Name -eq 'ActiveDirectory') {
            throw ("Das Modul 'ActiveDirectory' (RSAT) fehlt. Installation als Administrator:`n" +
                   "  Windows 10/11:  Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0`n" +
                   "  Windows Server: Install-WindowsFeature RSAT-AD-PowerShell")
        }
        if (-not $Install) { throw "Das Modul '$Name' fehlt." }
        Write-Log "Installiere Modul $Name"
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $nuget = Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue |
                 Where-Object { $_.Version -ge [version]'2.8.5.201' }
        if (-not $nuget) { Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null }
        Install-Module -Name $Name -Scope CurrentUser -Repository PSGallery -Force -AllowClobber
    }
    Import-Module -Name $Name -Global -DisableNameChecking -ErrorAction Stop
}

function Test-ExoConnected {
    if (-not (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue)) { return $false }
    [bool](Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_.State -eq 'Connected' })
}

function Connect-ADInteractive([string]$Server, [string]$UserName) {
    Import-RequiredModule ActiveDirectory
    $cred = Read-Credential 'Anmeldung am Active Directory (DOMÄNE\Benutzer)' $UserName
    if (-not $cred) { return $false }
    $p = @{ Credential = $cred }
    if ($Server) { $p.Server = $Server }
    $domain = Get-ADDomain @p          # prüft gleichzeitig die Anmeldung
    $script:AdCred   = $cred
    $script:AdServer = if ($Server) { $Server } else { $domain.PDCEmulator }
    $script:AdDomain = $domain
    Write-Log "AD-Anmeldung als $($cred.UserName) an $($script:AdServer)"
    return $true
}

function Disconnect-ExchangeSafe {
    try {
        if ($script:ExType -eq 'Exchange Online' -and (Get-Command Disconnect-ExchangeOnline -ErrorAction SilentlyContinue)) {
            Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
        }
        if ($script:ExSession) { Remove-PSSession $script:ExSession -ErrorAction SilentlyContinue }
    } catch { }
    $script:ExSession   = $null
    $script:ExConnected = $false
}

function Connect-ExchangeInteractive([string]$Type, [string]$Server) {
    if ($Type -ne 'Exchange On-Premises') { $Type = 'Exchange Online' }
    if ($Type -eq 'Exchange Online') {
        if ($script:ExSession) { Disconnect-ExchangeSafe }
        Import-RequiredModule ExchangeOnlineManagement -Install
        # schon verbunden (z. B. in derselben PowerShell)? Dann nicht erneut anmelden.
        if (-not (Test-ExoConnected)) {
            Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop     # Microsoft-Anmeldefenster (MFA möglich)
        }
    } else {
        Disconnect-ExchangeSafe
        if ([string]::IsNullOrWhiteSpace($Server)) { throw 'Bitte den Exchange-Server (FQDN) angeben.' }
        $cred = Read-Credential "Anmeldung an Exchange $Server (DOMÄNE\Benutzer)" ''
        if (-not $cred) { return $false }
        $session = New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri "http://$Server/PowerShell/" `
                                 -Authentication Kerberos -Credential $cred -ErrorAction Stop
        $module = Import-PSSession $session -DisableNameChecking -AllowClobber `
                      -CommandName Get-Mailbox, Set-Mailbox, Get-Recipient, Get-InboxRule, Get-MailboxAutoReplyConfiguration
        Import-Module $module -Global -DisableNameChecking | Out-Null
        $script:ExSession = $session
    }
    if (-not (Get-Command Set-Mailbox -ErrorAction SilentlyContinue)) { throw 'Exchange-Befehle sind nach der Anmeldung nicht verfügbar.' }
    $script:ExType = $Type
    $script:ExConnected = $true
    Write-Log "Exchange-Anmeldung ($Type $Server)"
    return $true
}

# --------------------------------------------------------------------------------------------
# Weiterleitungen und Erinnerung (geplante Aufgabe)
# --------------------------------------------------------------------------------------------
function Get-ReminderTaskName([string]$Mailbox) { 'ADUserTool Weiterleitung ' + ($Mailbox -replace '[\\/:*?"<>|]', '_') }

function Register-Reminder([string]$Mailbox, [datetime]$When) {
    if (-not $script:ScriptPath) { throw 'Das Script muss als .ps1-Datei gespeichert sein, um eine Erinnerung zu planen.' }
    $arg = "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$($script:ScriptPath)`" -CheckExpired"
    $action    = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $arg
    $trigger   = New-ScheduledTaskTrigger -Once -At $When
    $settings  = New-ScheduledTaskSettingsSet -StartWhenAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
    $principal = New-ScheduledTaskPrincipal -UserId ([Security.Principal.WindowsIdentity]::GetCurrent().Name) -LogonType Interactive -RunLevel Limited
    Register-ScheduledTask -TaskName (Get-ReminderTaskName $Mailbox) -Action $action -Trigger $trigger `
        -Settings $settings -Principal $principal -Force `
        -Description "Erinnerung: Weiterleitung von $Mailbox läuft ab." | Out-Null
}
function Unregister-Reminder([string]$Mailbox) {
    try { Unregister-ScheduledTask -TaskName (Get-ReminderTaskName $Mailbox) -Confirm:$false -ErrorAction Stop } catch { }
}

function Set-Forwarding([string]$Mailbox, [string]$Target, [bool]$KeepCopy, [int]$Days, [bool]$Reminder) {
    Assert-Exchange
    if (-not (Test-Email $Target)) { throw "Ungültige Zieladresse: $Target" }
    $mbx = Get-Mailbox -Identity $Mailbox -ErrorAction Stop
    $id  = [string]$mbx.PrimarySmtpAddress
    Set-Mailbox -Identity $id -ForwardingSmtpAddress "smtp:$Target" -DeliverToMailboxAndForward $KeepCopy -ErrorAction Stop

    $now = Get-Date
    $expires = $now.AddDays($Days)
    $list = @(Get-Forwardings | Where-Object { $_.Mailbox -ne $id })
    $list += [pscustomobject]@{
        Mailbox   = $id
        Target    = $Target
        KeepCopy  = $KeepCopy
        SetOn     = $now.ToString($script:DateFormat, $script:Inv)
        ExpiresOn = $expires.ToString($script:DateFormat, $script:Inv)
        SetBy     = $env:USERNAME
    }
    Save-Forwardings $list
    Write-Log "Weiterleitung gesetzt: $id -> $Target (Kopie behalten: $KeepCopy, bis $($expires.ToString('dd.MM.yyyy HH:mm')))"

    $info = "Weiterleitung gesetzt:`n$id  →  $Target`nGültig bis $($expires.ToString('dd.MM.yyyy HH:mm'))."
    if ($Reminder) {
        try { Register-Reminder $id $expires; $info += "`n`nErinnerung in der Aufgabenplanung eingetragen." }
        catch { $info += "`n`nErinnerung konnte nicht geplant werden: $($_.Exception.Message)`nDie Meldung kommt trotzdem beim nächsten Start des Tools." }
    }
    Show-Info $info
}

function Remove-Forwarding([string]$Mailbox) {
    Assert-Exchange
    Set-Mailbox -Identity $Mailbox -ForwardingSmtpAddress $null -DeliverToMailboxAndForward $false -ErrorAction Stop
    Save-Forwardings @(Get-Forwardings | Where-Object { $_.Mailbox -ne $Mailbox })
    Unregister-Reminder $Mailbox
    Write-Log "Weiterleitung entfernt: $Mailbox"
}

function Format-ExpiredText($Expired) {
    ($Expired | ForEach-Object { "•  $($_.Mailbox)  →  $($_.Target)   (abgelaufen am $(Format-Date $_.ExpiresOn))" }) -join "`n"
}

# --------------------------------------------------------------------------------------------
# Modus der geplanten Aufgabe: nur Meldung
# --------------------------------------------------------------------------------------------
if ($CheckExpired) {
    $expired = Get-ExpiredForwardings
    if ($expired.Count -eq 0) { return }
    $text = "Folgende Mail-Weiterleitungen sind abgelaufen:`n`n$(Format-ExpiredText $expired)`n`n" +
            "Jetzt entfernen? (Es folgt die Anmeldung an Exchange.)`n`nNein = morgen erneut erinnern."
    if ((Show-Msg $text 'AD User Tool – Weiterleitungen abgelaufen' 'YesNo' 'Warning') -eq 'Yes') {
        $cfg = Get-Config
        try {
            if (Connect-ExchangeInteractive $cfg.ExchangeType $cfg.ExchangeServer) {
                $failed = @()
                foreach ($f in $expired) {
                    try { Remove-Forwarding $f.Mailbox } catch { $failed += "$($f.Mailbox): $($_.Exception.Message)" }
                }
                if ($failed.Count) { Show-Error ("Nicht entfernt:`n" + ($failed -join "`n")) }
                else { Show-Info 'Alle abgelaufenen Weiterleitungen wurden entfernt.' }
            }
        } catch { Show-Error $_.Exception.Message }
        finally { Disconnect-ExchangeSafe }
    }
    # Was noch offen ist: morgen wieder erinnern
    foreach ($f in (Get-ExpiredForwardings)) {
        try { Register-Reminder $f.Mailbox ((Get-Date).AddDays(1)) } catch { }
    }
    return
}

# --------------------------------------------------------------------------------------------
# GUI-Bausteine
# --------------------------------------------------------------------------------------------
function New-Pt([int]$X, [int]$Y) { New-Object System.Drawing.Point($X, $Y) }
function New-Sz([int]$W, [int]$H) { New-Object System.Drawing.Size($W, $H) }

function Add-Label($Parent, [string]$Text, [int]$X, [int]$Y, [int]$W = 120) {
    $c = New-Object System.Windows.Forms.Label
    $c.Text = $Text; $c.Location = New-Pt $X ($Y + 3); $c.Size = New-Sz $W 20
    $Parent.Controls.Add($c); $c
}
function Add-TextBox($Parent, [int]$X, [int]$Y, [int]$W = 220) {
    $c = New-Object System.Windows.Forms.TextBox
    $c.Location = New-Pt $X $Y; $c.Width = $W
    $Parent.Controls.Add($c); $c
}
function Add-Button($Parent, [string]$Text, [int]$X, [int]$Y, [int]$W = 150, [int]$H = 27) {
    $c = New-Object System.Windows.Forms.Button
    $c.Text = $Text; $c.Location = New-Pt $X $Y; $c.Size = New-Sz $W $H
    $Parent.Controls.Add($c); $c
}
function Add-CheckBox($Parent, [string]$Text, [int]$X, [int]$Y, [int]$W = 250, [bool]$Checked = $false) {
    $c = New-Object System.Windows.Forms.CheckBox
    $c.Text = $Text; $c.Location = New-Pt $X $Y; $c.Size = New-Sz $W 22; $c.Checked = $Checked
    $Parent.Controls.Add($c); $c
}
function Add-ListBox($Parent, [int]$X, [int]$Y, [int]$W, [int]$H, [bool]$Multi = $false) {
    $c = New-Object System.Windows.Forms.ListBox
    $c.Location = New-Pt $X $Y; $c.Size = New-Sz $W $H; $c.IntegralHeight = $false; $c.HorizontalScrollbar = $true
    if ($Multi) { $c.SelectionMode = 'MultiExtended' }
    $Parent.Controls.Add($c); $c
}
function Add-Combo($Parent, [int]$X, [int]$Y, [int]$W = 220) {
    $c = New-Object System.Windows.Forms.ComboBox
    $c.Location = New-Pt $X $Y; $c.Width = $W; $c.DropDownStyle = 'DropDownList'
    $Parent.Controls.Add($c); $c
}
function Add-Group($Parent, [string]$Text, [int]$X, [int]$Y, [int]$W, [int]$H) {
    $c = New-Object System.Windows.Forms.GroupBox
    $c.Text = $Text; $c.Location = New-Pt $X $Y; $c.Size = New-Sz $W $H
    $Parent.Controls.Add($c); $c
}

# --------------------------------------------------------------------------------------------
# Hauptfenster
# --------------------------------------------------------------------------------------------
$cfg = Get-Config

$form = New-Object System.Windows.Forms.Form
$form.Text = 'AD User Tool'
$form.Size = New-Sz 940 660
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'FixedSingle'
$form.MaximizeBox = $false
$form.Font = New-Object System.Drawing.Font('Segoe UI', 9)

$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Location = New-Pt 8 8
$tabs.Size = New-Sz 910 580
$form.Controls.Add($tabs)

$status = New-Object System.Windows.Forms.Label
$status.Location = New-Pt 10 595
$status.Size = New-Sz 900 20
$form.Controls.Add($status)

function Update-Status {
    $ad = if ($script:AdCred) { "AD: $($script:AdCred.UserName) @ $($script:AdServer)" } else { 'AD: nicht angemeldet' }
    $ex = if ($script:ExConnected) { "Exchange: verbunden ($($script:ExType))" } else { 'Exchange: nicht angemeldet' }
    $status.Text = "$ad     |     $ex"
    if ($script:ExConnected -and $lblExState) {
        $lblExState.Text = "verbunden ($($script:ExType))"
        $lblExState.ForeColor = [System.Drawing.Color]::DarkGreen
    }
}

function New-Tab([string]$Title) {
    $t = New-Object System.Windows.Forms.TabPage
    $t.Text = $Title
    $tabs.TabPages.Add($t)
    $t
}

# ============================== Register: Anmeldung =========================================
$tabLogin = New-Tab 'Anmeldung'

$grpAd = Add-Group $tabLogin 'Active Directory' 15 15 860 140
[void](Add-Label $grpAd 'Domänencontroller:' 15 30 140)
$tbDc = Add-TextBox $grpAd 160 30 260; $tbDc.Text = $cfg.DomainController
[void](Add-Label $grpAd '(leer = automatisch)' 430 30 200)
[void](Add-Label $grpAd 'Benutzer (Vorschlag):' 15 62 140)
$tbAdUser = Add-TextBox $grpAd 160 62 260; $tbAdUser.Text = $cfg.AdUser
$btnAdLogin = Add-Button $grpAd 'Am AD anmelden …' 160 96 200
$lblAdState = Add-Label $grpAd 'nicht angemeldet' 380 98 450

$grpEx = Add-Group $tabLogin 'Exchange (für Weiterleitungen)' 15 170 860 140
[void](Add-Label $grpEx 'Umgebung:' 15 30 140)
$cbExType = Add-Combo $grpEx 160 30 260
[void]$cbExType.Items.AddRange(@('Exchange Online', 'Exchange On-Premises'))
$cbExType.SelectedItem = if ($cfg.ExchangeType -eq 'Exchange On-Premises') { 'Exchange On-Premises' } else { 'Exchange Online' }
[void](Add-Label $grpEx 'Exchange-Server (FQDN):' 15 62 145)
$tbExServer = Add-TextBox $grpEx 160 62 260; $tbExServer.Text = $cfg.ExchangeServer
[void](Add-Label $grpEx '(nur On-Premises)' 430 62 200)
$btnExLogin = Add-Button $grpEx 'An Exchange anmelden …' 160 96 200
$lblExState = Add-Label $grpEx 'nicht angemeldet' 380 98 450

$cbExType.Add_SelectedIndexChanged({ $tbExServer.Enabled = ($cbExType.SelectedItem -eq 'Exchange On-Premises') })
$tbExServer.Enabled = ($cbExType.SelectedItem -eq 'Exchange On-Premises')

$lblHint = Add-Label $tabLogin ("Die Anmeldung erfolgt jeweils interaktiv. Kennwörter werden nicht gespeichert.`n" +
    "Protokoll und Weiterleitungsliste: $($script:DataDir)") 15 330 860
$lblHint.Height = 40

# ============================== Register: Benutzer anlegen ==================================
$tabNew = New-Tab 'Benutzer anlegen'
$y = 20; $lx = 20; $tx = 190
[void](Add-Label $tabNew 'Vorname:' $lx $y);            $tbFirst   = Add-TextBox $tabNew $tx $y 280; $y += 32
[void](Add-Label $tabNew 'Nachname:' $lx $y);           $tbLast    = Add-TextBox $tabNew $tx $y 280; $y += 32
[void](Add-Label $tabNew 'Anzeigename:' $lx $y);        $tbDisplay = Add-TextBox $tabNew $tx $y 280; $y += 32
[void](Add-Label $tabNew 'Anmeldename (SAM):' $lx $y 160); $tbSam  = Add-TextBox $tabNew $tx $y 280; $y += 32
[void](Add-Label $tabNew 'UPN-Suffix:' $lx $y);         $cbUpn     = Add-Combo $tabNew $tx $y 280; $y += 32
[void](Add-Label $tabNew 'OU:' $lx $y);                 $cbOu      = Add-Combo $tabNew $tx $y 680; $y += 32
[void](Add-Label $tabNew 'Kennwort:' $lx $y);           $tbPwd     = Add-TextBox $tabNew $tx $y 280
$tbPwd.UseSystemPasswordChar = $true
$btnGenPwd = Add-Button $tabNew 'Generieren' 480 ($y - 1) 110; $y += 32
$cbChangePwd = Add-CheckBox $tabNew 'Kennwort bei nächster Anmeldung ändern' $tx $y 300 $true; $y += 26
$cbEnabled   = Add-CheckBox $tabNew 'Konto aktiviert' $tx $y 300 $true; $y += 36
[void](Add-Label $tabNew 'E-Mail:' $lx $y);             $tbNewMail  = Add-TextBox $tabNew $tx $y 280
[void](Add-Label $tabNew '(wird auch primäre Proxyadresse)' 480 $y 260); $y += 32
[void](Add-Label $tabNew 'Telefon:' $lx $y);            $tbNewPhone = Add-TextBox $tabNew $tx $y 280; $y += 32
[void](Add-Label $tabNew 'Mobil:' $lx $y);              $tbNewMobile = Add-TextBox $tabNew $tx $y 280; $y += 44
$btnCreate = Add-Button $tabNew 'Benutzer anlegen' $tx $y 200 32

$updateNames = {
    $first = $tbFirst.Text.Trim(); $last = $tbLast.Text.Trim()
    $tbDisplay.Text = ("$first $last").Trim()
    $sam = ConvertTo-LoginName ((@($first, $last) | Where-Object { $_ }) -join '.')
    if ($sam.Length -gt 20) { $sam = $sam.Substring(0, 20) }
    $tbSam.Text = $sam
}
$tbFirst.Add_TextChanged($updateNames)
$tbLast.Add_TextChanged($updateNames)

$btnGenPwd.Add_Click({
    $tbPwd.UseSystemPasswordChar = $false
    $tbPwd.Text = New-RandomPassword 16
})

# ============================== Register: Benutzer bearbeiten ===============================
$tabEdit = New-Tab 'Benutzer bearbeiten'

[void](Add-Label $tabEdit 'Benutzer suchen:' 10 10 200)
$tbUserSearch = Add-TextBox $tabEdit 10 34 200
$btnUserSearch = Add-Button $tabEdit 'Suchen' 215 33 75
$lbUsers = Add-ListBox $tabEdit 10 68 280 470
$lblCurrent = Add-Label $tabEdit 'Kein Benutzer ausgewählt' 305 10 590
$lblCurrent.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)

$grpContact = Add-Group $tabEdit 'E-Mail und Telefon' 305 36 290 160
[void](Add-Label $grpContact 'E-Mail:' 10 25 60);  $tbMail   = Add-TextBox $grpContact 75 25 200
[void](Add-Label $grpContact 'Telefon:' 10 57 60); $tbPhone  = Add-TextBox $grpContact 75 57 200
[void](Add-Label $grpContact 'Mobil:' 10 89 60);   $tbMobile = Add-TextBox $grpContact 75 89 200
$btnSaveContact = Add-Button $grpContact 'Speichern' 75 122 200

$grpProxy = Add-Group $tabEdit 'Proxyadressen (SMTP: = primär)' 305 205 290 333
$lbProxy = Add-ListBox $grpProxy 10 22 270 150
$tbProxyNew = Add-TextBox $grpProxy 10 180 270
[void](Add-Label $grpProxy '(ohne Präfix wird smtp: ergänzt)' 10 203 270)
$btnProxyAdd     = Add-Button $grpProxy 'Hinzufügen' 10 228 130
$btnProxyRemove  = Add-Button $grpProxy 'Entfernen' 150 228 130
$btnProxyPrimary = Add-Button $grpProxy 'Als primär setzen' 10 260 130
$btnProxySave    = Add-Button $grpProxy 'Speichern' 150 260 130
$lblProxyNote = Add-Label $grpProxy 'Speichern setzt auch "mail" = primäre Adresse.' 10 295 270

$grpGroups = Add-Group $tabEdit 'Gruppen' 605 36 290 502
[void](Add-Label $grpGroups 'Mitglied von:' 10 20 200)
$lbGroups = Add-ListBox $grpGroups 10 42 270 170 $true
$btnGroupRemove = Add-Button $grpGroups 'Aus Gruppe(n) entfernen' 10 218 270
[void](Add-Label $grpGroups 'Gruppe suchen:' 10 258 200)
$tbGroupSearch = Add-TextBox $grpGroups 10 282 190
$btnGroupSearch = Add-Button $grpGroups 'Suchen' 205 281 75
$lbGroupResults = Add-ListBox $grpGroups 10 314 270 140 $true
$btnGroupAdd = Add-Button $grpGroups 'Zu Gruppe(n) hinzufügen' 10 462 270

# ============================== Register: Weiterleitung =====================================
$tabFw = New-Tab 'Weiterleitung'

$grpFwSet = Add-Group $tabFw 'Weiterleitung setzen' 10 10 880 175
[void](Add-Label $grpFwSet 'Postfach (E-Mail/UPN):' 15 28 150)
$tbFwMailbox = Add-TextBox $grpFwSet 170 28 300
$btnFwTakeUser = Add-Button $grpFwSet 'Ausgewählten Benutzer übernehmen' 480 27 240
[void](Add-Label $grpFwSet 'Weiterleiten an:' 15 60 150)
$tbFwTarget = Add-TextBox $grpFwSet 170 60 300
[void](Add-Label $grpFwSet 'Dauer (Tage):' 15 92 150)
$numDays = New-Object System.Windows.Forms.NumericUpDown
$numDays.Location = New-Pt 170 92; $numDays.Width = 70
$numDays.Minimum = 1; $numDays.Maximum = 365; $numDays.Value = 30
$grpFwSet.Controls.Add($numDays)
$cbKeepCopy = Add-CheckBox $grpFwSet 'Kopie im Postfach behalten' 260 92 220 $true
$cbReminder = Add-CheckBox $grpFwSet 'Meldung per Windows-Aufgabenplanung' 480 92 300 $true
$btnFwSet = Add-Button $grpFwSet 'Weiterleitung setzen' 170 128 200 32

$grpFwList = Add-Group $tabFw 'Vermerkte Weiterleitungen' 10 195 880 345
$lvFw = New-Object System.Windows.Forms.ListView
$lvFw.Location = New-Pt 10 22; $lvFw.Size = New-Sz 860 270
$lvFw.View = 'Details'; $lvFw.FullRowSelect = $true; $lvFw.GridLines = $true; $lvFw.MultiSelect = $false
foreach ($col in @(@('Postfach', 220), @('Weiterleiten an', 220), @('Kopie', 60), @('Gesetzt am', 115), @('Gültig bis', 115), @('Status', 100))) {
    [void]$lvFw.Columns.Add($col[0], $col[1])
}
$grpFwList.Controls.Add($lvFw)
$btnFwRemove  = Add-Button $grpFwList 'Ausgewählte Weiterleitung entfernen' 10 302 260
$btnFwRefresh = Add-Button $grpFwList 'Aktualisieren' 280 302 130

# ============================== Register: Prüfen ============================================
$tabCheck = New-Tab 'Prüfen'

$grpChkOne = Add-Group $tabCheck 'Postfach prüfen: Weiterleitung, Regeln, automatische Antwort' 10 6 880 262
[void](Add-Label $grpChkOne 'Postfach (E-Mail/UPN):' 15 24 150)
$tbChkMailbox = Add-TextBox $grpChkOne 170 24 300
$btnChkTakeUser = Add-Button $grpChkOne 'Ausgewählten Benutzer übernehmen' 480 23 240
$btnChkOne = Add-Button $grpChkOne 'Prüfen' 730 23 135
$tbChkResult = New-Object System.Windows.Forms.TextBox
$tbChkResult.Location = New-Pt 15 56; $tbChkResult.Size = New-Sz 850 196
$tbChkResult.Multiline = $true; $tbChkResult.ReadOnly = $true; $tbChkResult.ScrollBars = 'Vertical'
$tbChkResult.BackColor = [System.Drawing.Color]::White
$tbChkResult.Font = New-Object System.Drawing.Font('Consolas', 9)
$grpChkOne.Controls.Add($tbChkResult)

$grpChkAll = Add-Group $tabCheck 'Alle Postfächer prüfen (zeigt nur Treffer)' 10 274 880 268
$cbChkRules = Add-CheckBox $grpChkAll 'Posteingangsregeln mitprüfen (langsam)' 15 22 270 $false
$btnChkAll    = Add-Button $grpChkAll 'Alle prüfen' 290 20 120
$btnChkCancel = Add-Button $grpChkAll 'Abbrechen' 415 20 100
$btnChkCancel.Enabled = $false
$btnChkCsv    = Add-Button $grpChkAll 'Als CSV speichern …' 520 20 150
$lblChkState  = Add-Label $grpChkAll '' 680 20 190
$pbChk = New-Object System.Windows.Forms.ProgressBar
$pbChk.Location = New-Pt 15 52; $pbChk.Size = New-Sz 850 10
$grpChkAll.Controls.Add($pbChk)
$lvChk = New-Object System.Windows.Forms.ListView
$lvChk.Location = New-Pt 15 68; $lvChk.Size = New-Sz 850 190
$lvChk.View = 'Details'; $lvChk.FullRowSelect = $true; $lvChk.GridLines = $true; $lvChk.MultiSelect = $false
foreach ($col in @(@('Postfach', 200), @('Weiterleitung an', 190), @('Kopie', 50), @('Regeln mit Weiterleitung', 160), @('Auto-Antwort', 110), @('Bis', 120))) {
    [void]$lvChk.Columns.Add($col[0], $col[1])
}
$grpChkAll.Controls.Add($lvChk)

# --------------------------------------------------------------------------------------------
# Logik: Anmeldung
# --------------------------------------------------------------------------------------------
function Initialize-AdLists {
    $p = Get-AdParams
    $cbUpn.Items.Clear()
    $suffixes = @($script:AdDomain.DNSRoot)
    try { $suffixes += @((Get-ADForest @p).UPNSuffixes) } catch { }
    foreach ($s in ($suffixes | Where-Object { $_ } | Select-Object -Unique)) { [void]$cbUpn.Items.Add($s) }
    if ($cbUpn.Items.Count) { $cbUpn.SelectedIndex = 0 }

    $cbOu.Items.Clear()
    $ous = @(Get-ADOrganizationalUnit @p -Filter * -Properties CanonicalName | Sort-Object CanonicalName)
    $script:OuDns = @($script:AdDomain.UsersContainer) + @($ous | ForEach-Object { $_.DistinguishedName })
    [void]$cbOu.Items.Add("(Standard) $($script:AdDomain.UsersContainer)")
    foreach ($ou in $ous) { [void]$cbOu.Items.Add($ou.CanonicalName) }
    $cbOu.SelectedIndex = 0
}

$btnAdLogin.Add_Click({ Invoke-Safe {
    if (Connect-ADInteractive $tbDc.Text.Trim() $tbAdUser.Text.Trim()) {
        $lblAdState.Text = "angemeldet als $($script:AdCred.UserName) an $($script:AdServer)"
        $lblAdState.ForeColor = [System.Drawing.Color]::DarkGreen
        $cfg.DomainController = $tbDc.Text.Trim()
        $cfg.AdUser = $script:AdCred.UserName
        Save-Config $cfg
        Initialize-AdLists
        Update-Status
    }
} })

$btnExLogin.Add_Click({ Invoke-Safe {
    $type = [string]$cbExType.SelectedItem
    if (Connect-ExchangeInteractive $type $tbExServer.Text.Trim()) {
        $lblExState.Text = "verbunden ($type)"
        $lblExState.ForeColor = [System.Drawing.Color]::DarkGreen
        $cfg.ExchangeType = $type
        $cfg.ExchangeServer = $tbExServer.Text.Trim()
        Save-Config $cfg
        Update-Status
    }
} })

# --------------------------------------------------------------------------------------------
# Logik: Benutzer bearbeiten
# --------------------------------------------------------------------------------------------
function Get-UserLabel($User) { "$($User.Name) ($($User.SamAccountName))" }

function Show-ProxyList([string[]]$Addresses) {
    $lbProxy.Items.Clear()
    # primäre Adresse zuerst
    foreach ($a in ($Addresses | Sort-Object @{ Expression = { -not ($_ -cmatch '^SMTP:') } }, @{ Expression = { $_ } })) {
        [void]$lbProxy.Items.Add($a)
    }
}

function Import-CurrentUser([string]$Identity) {
    $p = Get-AdParams
    $u = Get-ADUser @p -Identity $Identity -Properties mail, telephoneNumber, mobile, proxyAddresses, memberOf, displayName, userPrincipalName
    $script:CurrentUser = $u
    $lblCurrent.Text = "Ausgewählt: $(Get-UserLabel $u)   –   $($u.UserPrincipalName)"
    $tbMail.Text   = [string]$u.mail
    $tbPhone.Text  = [string]$u.telephoneNumber
    $tbMobile.Text = [string]$u.mobile
    Show-ProxyList @($u.proxyAddresses | Where-Object { $_ })

    $groups = foreach ($dn in @($u.memberOf | Where-Object { $_ })) {
        try { Get-ADGroup @p -Identity $dn } catch { [pscustomobject]@{ Name = $dn; DistinguishedName = $dn } }
    }
    $script:CurrentGroups = @($groups | Sort-Object Name)
    $lbGroups.Items.Clear()
    foreach ($g in $script:CurrentGroups) { [void]$lbGroups.Items.Add($g.Name) }
}

function Assert-User { if (-not $script:CurrentUser) { throw 'Bitte zuerst links einen Benutzer auswählen.' } }

$doUserSearch = { Invoke-Safe {
    Assert-AD
    $q = $tbUserSearch.Text.Trim()
    if (-not $q) { throw 'Bitte einen Suchbegriff eingeben.' }
    $p = Get-AdParams
    $filter = "(&(objectCategory=person)(objectClass=user)(anr=$(ConvertTo-LdapValue $q)))"
    $script:UserResults = @(Get-ADUser @p -LDAPFilter $filter -Properties mail -ResultSetSize 200 | Sort-Object Name)
    $lbUsers.Items.Clear()
    foreach ($u in $script:UserResults) {
        $label = Get-UserLabel $u
        if ($u.mail) { $label += "  –  $($u.mail)" }
        [void]$lbUsers.Items.Add($label)
    }
    if ($script:UserResults.Count -eq 0) { Show-Info 'Keine Benutzer gefunden.' }
} }
$btnUserSearch.Add_Click($doUserSearch)
$tbUserSearch.Add_KeyDown({ if ($_.KeyCode -eq 'Enter') { $_.SuppressKeyPress = $true; & $doUserSearch } })

$lbUsers.Add_SelectedIndexChanged({ Invoke-Safe {
    $i = $lbUsers.SelectedIndex
    if ($i -ge 0) { Import-CurrentUser $script:UserResults[$i].DistinguishedName }
} })

# --- Proxyadressen -------------------------------------------------------------------------
function Get-ProxyItems { @($lbProxy.Items | ForEach-Object { [string]$_ }) }

function Set-PrimarySmtp([string[]]$Items, [string]$Address) {
    # alle SMTP: zu smtp: machen, Adresse als SMTP: setzen (hinzufügen, falls nicht vorhanden)
    $result = @()
    $found = $false
    foreach ($a in $Items) {
        if ($a -match '^smtp:(.+)$') {
            if ($Matches[1] -ieq $Address) { $result += "SMTP:$Address"; $found = $true }
            else { $result += 'smtp:' + $Matches[1] }
        } else { $result += $a }
    }
    if (-not $found) { $result += "SMTP:$Address" }
    $result
}

$btnProxyAdd.Add_Click({ Invoke-Safe {
    Assert-User
    $v = $tbProxyNew.Text.Trim()
    if (-not $v) { return }
    if ($v -notmatch '^[A-Za-z0-9]+:') { $v = "smtp:$v" }
    if ($v -match '^smtp:(.+)$' -and -not (Test-Email $Matches[1])) { throw "Ungültige E-Mail-Adresse: $($Matches[1])" }
    $items = Get-ProxyItems
    if ($items | Where-Object { $_ -ieq $v }) { throw 'Diese Adresse ist schon vorhanden.' }
    # erste SMTP-Adresse wird automatisch primär
    if ($v -match '^smtp:' -and -not ($items | Where-Object { $_ -cmatch '^SMTP:' })) { $v = 'SMTP:' + $v.Substring(5) }
    Show-ProxyList ($items + $v)
    $tbProxyNew.Clear()
} })
$tbProxyNew.Add_KeyDown({ if ($_.KeyCode -eq 'Enter') { $_.SuppressKeyPress = $true; $btnProxyAdd.PerformClick() } })

$btnProxyRemove.Add_Click({ Invoke-Safe {
    $sel = [string]$lbProxy.SelectedItem
    if (-not $sel) { throw 'Bitte eine Adresse auswählen.' }
    Show-ProxyList @(Get-ProxyItems | Where-Object { $_ -cne $sel })
} })

$btnProxyPrimary.Add_Click({ Invoke-Safe {
    $sel = [string]$lbProxy.SelectedItem
    if ($sel -notmatch '^smtp:(.+)$') { throw 'Bitte eine SMTP-Adresse auswählen.' }
    Show-ProxyList (Set-PrimarySmtp (Get-ProxyItems) $Matches[1])
} })

$btnProxySave.Add_Click({ Invoke-Safe {
    Assert-AD; Assert-User
    $items = Get-ProxyItems
    $primary = @($items | Where-Object { $_ -cmatch '^SMTP:' })
    if (($items | Where-Object { $_ -match '^smtp:' }) -and $primary.Count -ne 1) {
        throw 'Es muss genau eine primäre Adresse (SMTP:) geben.'
    }
    $p = Get-AdParams
    $dn = $script:CurrentUser.DistinguishedName
    if ($items.Count) {
        $replace = @{ proxyAddresses = [string[]]$items }
        if ($primary.Count -eq 1) { $replace.mail = $primary[0].Substring(5) }
        Set-ADUser @p -Identity $dn -Replace $replace
    } else {
        Set-ADUser @p -Identity $dn -Clear proxyAddresses
    }
    Write-Log "Proxyadressen gesetzt für $($script:CurrentUser.SamAccountName): $($items -join ', ')"
    Import-CurrentUser $dn
    Show-Info 'Proxyadressen gespeichert.'
} })

# --- Kontakt -------------------------------------------------------------------------------
$btnSaveContact.Add_Click({ Invoke-Safe {
    Assert-AD; Assert-User
    $mail = $tbMail.Text.Trim()
    if ($mail -and -not (Test-Email $mail)) { throw "Ungültige E-Mail-Adresse: $mail" }
    $fields = [ordered]@{ mail = $mail; telephoneNumber = $tbPhone.Text.Trim(); mobile = $tbMobile.Text.Trim() }
    $replace = @{}; $clear = @()
    foreach ($k in $fields.Keys) { if ($fields[$k]) { $replace[$k] = $fields[$k] } else { $clear += $k } }

    # E-Mail geändert? Auf Wunsch auch als primäre Proxyadresse setzen.
    $items = Get-ProxyItems
    $isPrimary = [bool]($items | Where-Object { $_ -ieq "SMTP:$mail" -and $_ -cmatch '^SMTP:' })
    if ($mail -and -not $isPrimary -and
        (Confirm-Action "Soll $mail auch als primäre Proxyadresse (SMTP:) gesetzt werden?`nDie bisherige primäre Adresse bleibt als zusätzliche Adresse (smtp:) erhalten.")) {
        $replace.proxyAddresses = [string[]](Set-PrimarySmtp $items $mail)
    }

    $sp = @{ Identity = $script:CurrentUser.DistinguishedName }
    if ($replace.Count) { $sp.Replace = $replace }
    if ($clear.Count)   { $sp.Clear = $clear }
    $p = Get-AdParams
    Set-ADUser @p @sp
    Write-Log "Kontaktdaten gesetzt für $($script:CurrentUser.SamAccountName): mail=$mail tel=$($fields.telephoneNumber) mobil=$($fields.mobile)"
    Import-CurrentUser $script:CurrentUser.DistinguishedName
    Show-Info 'E-Mail und Telefon gespeichert.'
} })

# --- Gruppen -------------------------------------------------------------------------------
$doGroupSearch = { Invoke-Safe {
    Assert-AD
    $q = ConvertTo-LdapValue $tbGroupSearch.Text.Trim()
    $p = Get-AdParams
    $script:GroupResults = @(Get-ADGroup @p -LDAPFilter "(|(name=*$q*)(sAMAccountName=*$q*))" -ResultSetSize 300 | Sort-Object Name)
    $lbGroupResults.Items.Clear()
    foreach ($g in $script:GroupResults) { [void]$lbGroupResults.Items.Add($g.Name) }
    if ($script:GroupResults.Count -eq 0) { Show-Info 'Keine Gruppen gefunden.' }
} }
$btnGroupSearch.Add_Click($doGroupSearch)
$tbGroupSearch.Add_KeyDown({ if ($_.KeyCode -eq 'Enter') { $_.SuppressKeyPress = $true; & $doGroupSearch } })

$btnGroupAdd.Add_Click({ Invoke-Safe {
    Assert-AD; Assert-User
    if ($lbGroupResults.SelectedIndices.Count -eq 0) { throw 'Bitte rechts unten Gruppe(n) auswählen.' }
    $p = Get-AdParams
    $done = @()
    foreach ($i in @($lbGroupResults.SelectedIndices)) {
        $g = $script:GroupResults[$i]
        Add-ADGroupMember @p -Identity $g.DistinguishedName -Members $script:CurrentUser.DistinguishedName
        $done += $g.Name
    }
    Write-Log "Gruppen hinzugefügt für $($script:CurrentUser.SamAccountName): $($done -join ', ')"
    Import-CurrentUser $script:CurrentUser.DistinguishedName
} })

$btnGroupRemove.Add_Click({ Invoke-Safe {
    Assert-AD; Assert-User
    if ($lbGroups.SelectedIndices.Count -eq 0) { throw 'Bitte Gruppe(n) unter "Mitglied von" auswählen.' }
    $sel = @($lbGroups.SelectedIndices | ForEach-Object { $script:CurrentGroups[$_] })
    if (-not (Confirm-Action "$(Get-UserLabel $script:CurrentUser) aus folgenden Gruppen entfernen?`n`n$(($sel | ForEach-Object Name) -join "`n")")) { return }
    $p = Get-AdParams
    foreach ($g in $sel) {
        Remove-ADGroupMember @p -Identity $g.DistinguishedName -Members $script:CurrentUser.DistinguishedName -Confirm:$false
    }
    Write-Log "Gruppen entfernt für $($script:CurrentUser.SamAccountName): $(($sel | ForEach-Object Name) -join ', ')"
    Import-CurrentUser $script:CurrentUser.DistinguishedName
} })

# --------------------------------------------------------------------------------------------
# Logik: Benutzer anlegen
# --------------------------------------------------------------------------------------------
$btnCreate.Add_Click({ Invoke-Safe {
    Assert-AD
    $first = $tbFirst.Text.Trim(); $last = $tbLast.Text.Trim()
    $display = $tbDisplay.Text.Trim(); $sam = $tbSam.Text.Trim()
    $mail = $tbNewMail.Text.Trim()
    if (-not $display) { throw 'Bitte Vor- und/oder Nachname angeben.' }
    if (-not $sam)     { throw 'Bitte einen Anmeldenamen angeben.' }
    if ($sam.Length -gt 20) { throw 'Der Anmeldename (SAM) darf höchstens 20 Zeichen lang sein.' }
    if (-not $tbPwd.Text) { throw 'Bitte ein Kennwort angeben oder generieren.' }
    if ($mail -and -not (Test-Email $mail)) { throw "Ungültige E-Mail-Adresse: $mail" }
    if ($cbOu.SelectedIndex -lt 0 -or $cbUpn.SelectedIndex -lt 0) { throw 'Bitte OU und UPN-Suffix wählen.' }

    $p = Get-AdParams
    if (Get-ADUser @p -LDAPFilter "(sAMAccountName=$(ConvertTo-LdapValue $sam))") { throw "Der Anmeldename $sam ist schon vergeben." }

    $upn = "$sam@$($cbUpn.SelectedItem)"
    $new = @{
        Name                  = $display
        DisplayName           = $display
        SamAccountName        = $sam
        UserPrincipalName     = $upn
        Path                  = $script:OuDns[$cbOu.SelectedIndex]
        AccountPassword       = (ConvertTo-SecureString $tbPwd.Text -AsPlainText -Force)
        Enabled               = $cbEnabled.Checked
        ChangePasswordAtLogon = $cbChangePwd.Checked
        PassThru              = $true
    }
    if ($first) { $new.GivenName = $first }
    if ($last)  { $new.Surname = $last }
    if ($tbNewPhone.Text.Trim())  { $new.OfficePhone = $tbNewPhone.Text.Trim() }
    if ($tbNewMobile.Text.Trim()) { $new.MobilePhone = $tbNewMobile.Text.Trim() }
    if ($mail) {
        $new.EmailAddress = $mail
        $new.OtherAttributes = @{ proxyAddresses = [string[]]@("SMTP:$mail") }
    }
    $user = New-ADUser @p @new
    Write-Log "Benutzer angelegt: $sam ($display) in $($new.Path)"

    $pwdInfo = if (-not $tbPwd.UseSystemPasswordChar) { "`nKennwort: $($tbPwd.Text)" } else { '' }
    Show-Info "Benutzer angelegt:`n$display`n$upn$pwdInfo`n`nGruppen und weitere Adressen kannst du jetzt im Register ""Benutzer bearbeiten"" setzen."

    foreach ($tb in @($tbFirst, $tbLast, $tbDisplay, $tbSam, $tbPwd, $tbNewMail, $tbNewPhone, $tbNewMobile)) { $tb.Clear() }
    $tbPwd.UseSystemPasswordChar = $true

    # neuen Benutzer gleich zum Bearbeiten öffnen
    $script:UserResults = @($user)
    $lbUsers.Items.Clear()
    [void]$lbUsers.Items.Add((Get-UserLabel $user))
    $tabs.SelectedTab = $tabEdit
    $lbUsers.SelectedIndex = 0
} })

# --------------------------------------------------------------------------------------------
# Logik: Weiterleitung
# --------------------------------------------------------------------------------------------
function Update-ForwardingList {
    $lvFw.Items.Clear()
    $now = Get-Date
    foreach ($f in (Get-Forwardings | Sort-Object { ConvertTo-Date $_.ExpiresOn })) {
        $expired = (ConvertTo-Date $f.ExpiresOn) -le $now
        $item = New-Object System.Windows.Forms.ListViewItem([string]$f.Mailbox)
        [void]$item.SubItems.Add([string]$f.Target)
        [void]$item.SubItems.Add($(if ($f.KeepCopy) { 'ja' } else { 'nein' }))
        [void]$item.SubItems.Add((Format-Date $f.SetOn))
        [void]$item.SubItems.Add((Format-Date $f.ExpiresOn))
        [void]$item.SubItems.Add($(if ($expired) { 'ABGELAUFEN' } else { 'aktiv' }))
        if ($expired) { $item.ForeColor = [System.Drawing.Color]::Firebrick }
        [void]$lvFw.Items.Add($item)
    }
}

$btnFwTakeUser.Add_Click({ Invoke-Safe {
    Assert-User
    $tbFwMailbox.Text = if ($script:CurrentUser.mail) { [string]$script:CurrentUser.mail } else { [string]$script:CurrentUser.UserPrincipalName }
} })

$btnFwSet.Add_Click({ Invoke-Safe {
    $mbx = $tbFwMailbox.Text.Trim(); $target = $tbFwTarget.Text.Trim()
    if (-not $mbx -or -not $target) { throw 'Bitte Postfach und Zieladresse angeben.' }
    Set-Forwarding $mbx $target $cbKeepCopy.Checked ([int]$numDays.Value) $cbReminder.Checked
    $tbFwTarget.Clear()
    Update-ForwardingList
} })

$btnFwRemove.Add_Click({ Invoke-Safe {
    if ($lvFw.SelectedItems.Count -eq 0) { throw 'Bitte eine Weiterleitung in der Liste auswählen.' }
    $mbx = $lvFw.SelectedItems[0].Text
    if (-not (Confirm-Action "Weiterleitung von $mbx entfernen?")) { return }
    try {
        Remove-Forwarding $mbx
        Show-Info "Weiterleitung von $mbx entfernt."
    } catch {
        if (Confirm-Action "Entfernen in Exchange fehlgeschlagen:`n$($_.Exception.Message)`n`nTrotzdem aus der Liste nehmen (z. B. weil schon anders entfernt)?") {
            Save-Forwardings @(Get-Forwardings | Where-Object { $_.Mailbox -ne $mbx })
            Unregister-Reminder $mbx
            Write-Log "Weiterleitung nur aus Liste entfernt: $mbx"
        }
    }
    Update-ForwardingList
} })

$btnFwRefresh.Add_Click({ Invoke-Safe { Update-ForwardingList } })

# --------------------------------------------------------------------------------------------
# Logik: Prüfen (Weiterleitung, Posteingangsregeln, automatische Antwort)
# --------------------------------------------------------------------------------------------
function Remove-Html([string]$Html) {
    if (-not $Html) { return '' }
    $t = $Html -replace '(?i)<br\s*/?>|</p>|</div>', "`n" -replace '<[^>]+>', '' -replace '&nbsp;', ' ' -replace '&amp;', '&' -replace '&lt;', '<' -replace '&gt;', '>'
    (($t -split "\r?\n" | ForEach-Object { $_.TrimEnd() } | Where-Object { $_ }) -join "`r`n").Trim()
}

function Format-RuleTargets($Rule) {
    (@($Rule.ForwardTo) + @($Rule.ForwardAsAttachmentTo) + @($Rule.RedirectTo) | Where-Object { $_ }) -join ', '
}

function Get-MailboxCheck($Mailbox, [bool]$IncludeRules) {
    # $Mailbox = Objekt aus Get-Mailbox
    $id = [string]$Mailbox.PrimarySmtpAddress
    $fwdObj = ''
    if ($Mailbox.ForwardingAddress) {
        try   { $fwdObj = [string](Get-Recipient -Identity ([string]$Mailbox.ForwardingAddress)).PrimarySmtpAddress }
        catch { $fwdObj = [string]$Mailbox.ForwardingAddress }
    }
    $ar = Get-MailboxAutoReplyConfiguration -Identity $id
    $state = [string]$ar.AutoReplyState
    $now = Get-Date
    $active = $state -eq 'Enabled' -or ($state -eq 'Scheduled' -and $now -ge $ar.StartTime -and $now -le $ar.EndTime)
    $rules = @()
    if ($IncludeRules) {
        try {
            $rules = @(Get-InboxRule -Mailbox $id -ErrorAction Stop |
                       Where-Object { $_.ForwardTo -or $_.ForwardAsAttachmentTo -or $_.RedirectTo })
        } catch { }
    }
    [pscustomobject]@{
        Name                  = [string]$Mailbox.DisplayName
        Postfach              = $id
        WeiterleitungSMTP     = ([string]$Mailbox.ForwardingSmtpAddress) -replace '^smtp:', ''
        WeiterleitungObjekt   = $fwdObj
        KopieBehalten         = [bool]$Mailbox.DeliverToMailboxAndForward
        Regeln                = $rules
        RegelnText            = ($rules | ForEach-Object { "$($_.Name)$(if (-not $_.Enabled) { ' (aus)' }): $(Format-RuleTargets $_)" }) -join ' | '
        AutoAntwortStatus     = $state
        AutoAntwortJetztAktiv = $active
        AutoAntwortVon        = if ($state -eq 'Scheduled') { $ar.StartTime } else { $null }
        AutoAntwortBis        = if ($state -eq 'Scheduled') { $ar.EndTime } else { $null }
        AutoReply             = $ar
    }
}

function Test-CheckHit($R) {
    $R.WeiterleitungSMTP -or $R.WeiterleitungObjekt -or $R.AutoAntwortStatus -ne 'Disabled' -or $R.Regeln.Count
}

function Get-AutoReplyLabel($R) {
    switch ($R.AutoAntwortStatus) {
        'Disabled'  { 'aus' }
        'Enabled'   { 'EIN' }
        'Scheduled' { if ($R.AutoAntwortJetztAktiv) { 'geplant (aktiv)' } else { 'geplant' } }
        default     { $R.AutoAntwortStatus }
    }
}

function Format-MailboxCheck($R) {
    $L = New-Object System.Collections.Generic.List[string]
    $L.Add("Postfach: $($R.Name) <$($R.Postfach)>")
    $L.Add('')
    $L.Add('POSTFACH-WEITERLEITUNG')
    if ($R.WeiterleitungSMTP -or $R.WeiterleitungObjekt) {
        if ($R.WeiterleitungSMTP)   { $L.Add("  an (SMTP):   $($R.WeiterleitungSMTP)") }
        if ($R.WeiterleitungObjekt) { $L.Add("  an (Objekt): $($R.WeiterleitungObjekt)") }
        $L.Add("  Kopie im Postfach behalten: $(if ($R.KopieBehalten) { 'ja' } else { 'nein' })")
        $noted = @(Get-Forwardings | Where-Object { $_.Mailbox -eq $R.Postfach })
        if ($noted.Count) { $L.Add("  Im Tool vermerkt, gültig bis $(Format-Date $noted[0].ExpiresOn)") }
    } else { $L.Add('  keine') }
    $L.Add('')
    $L.Add('POSTEINGANGSREGELN MIT WEITERLEITUNG / UMLEITUNG')
    if ($R.Regeln.Count) {
        foreach ($rule in $R.Regeln) { $L.Add("  [$(if ($rule.Enabled) { 'ein' } else { 'aus' })] $($rule.Name): $(Format-RuleTargets $rule)") }
    } else { $L.Add('  keine') }
    $L.Add('')
    $L.Add('AUTOMATISCHE ANTWORT')
    switch ($R.AutoAntwortStatus) {
        'Disabled'  { $L.Add('  aus') }
        'Enabled'   { $L.Add('  EIN (unbefristet)') }
        'Scheduled' { $L.Add("  GEPLANT: $(([datetime]$R.AutoAntwortVon).ToString('dd.MM.yyyy HH:mm')) bis $(([datetime]$R.AutoAntwortBis).ToString('dd.MM.yyyy HH:mm'))   (jetzt aktiv: $(if ($R.AutoAntwortJetztAktiv) { 'ja' } else { 'nein' }))") }
    }
    if ($R.AutoAntwortStatus -ne 'Disabled') {
        $L.Add("  Extern senden an: $($R.AutoReply.ExternalAudience)")
        $L.Add('')
        $L.Add('  --- Interne Nachricht ---')
        $L.Add((Remove-Html $R.AutoReply.InternalMessage))
        $L.Add('')
        $L.Add('  --- Externe Nachricht ---')
        $L.Add((Remove-Html $R.AutoReply.ExternalMessage))
    }
    $L -join "`r`n"
}

$doCheckOne = { Invoke-Safe {
    $mbx = $tbChkMailbox.Text.Trim()
    if (-not $mbx) { throw 'Bitte ein Postfach angeben.' }
    Assert-Exchange
    $tbChkResult.Text = 'Prüfe …'
    $tbChkResult.Refresh()
    $m = Get-Mailbox -Identity $mbx -ErrorAction Stop
    $tbChkResult.Text = Format-MailboxCheck (Get-MailboxCheck $m $true)
} }
$btnChkOne.Add_Click($doCheckOne)
$tbChkMailbox.Add_KeyDown({ if ($_.KeyCode -eq 'Enter') { $_.SuppressKeyPress = $true; & $doCheckOne } })

$btnChkTakeUser.Add_Click({ Invoke-Safe {
    Assert-User
    $tbChkMailbox.Text = if ($script:CurrentUser.mail) { [string]$script:CurrentUser.mail } else { [string]$script:CurrentUser.UserPrincipalName }
} })

$lvChk.Add_DoubleClick({
    if ($lvChk.SelectedItems.Count) { $tbChkMailbox.Text = $lvChk.SelectedItems[0].Text; & $doCheckOne }
})

$script:CheckResults = @()
$script:CancelCheck = $false
$btnChkCancel.Add_Click({ $script:CancelCheck = $true })

$btnChkAll.Add_Click({ Invoke-Safe {
    Assert-Exchange
    $script:CancelCheck = $false
    $btnChkAll.Enabled = $false; $btnChkCsv.Enabled = $false; $btnChkCancel.Enabled = $true
    try {
        $lvChk.Items.Clear()
        $script:CheckResults = @()
        $lblChkState.Text = 'Lade Postfächer …'
        [System.Windows.Forms.Application]::DoEvents()
        $all = @(Get-Mailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox, SharedMailbox)
        $pbChk.Maximum = [Math]::Max(1, $all.Count); $pbChk.Value = 0
        $errors = 0
        foreach ($m in $all) {
            if ($script:CancelCheck) { break }
            try {
                $r = Get-MailboxCheck $m $cbChkRules.Checked
                if (Test-CheckHit $r) {
                    $script:CheckResults += $r
                    $fw = @($r.WeiterleitungSMTP, $r.WeiterleitungObjekt | Where-Object { $_ }) -join ', '
                    $item = New-Object System.Windows.Forms.ListViewItem($r.Postfach)
                    [void]$item.SubItems.Add($fw)
                    [void]$item.SubItems.Add($(if ($fw) { if ($r.KopieBehalten) { 'ja' } else { 'nein' } } else { '' }))
                    [void]$item.SubItems.Add($r.RegelnText)
                    [void]$item.SubItems.Add((Get-AutoReplyLabel $r))
                    [void]$item.SubItems.Add($(if ($r.AutoAntwortBis) { ([datetime]$r.AutoAntwortBis).ToString('dd.MM.yyyy HH:mm') } else { '' }))
                    if ($fw -or $r.Regeln.Count) { $item.ForeColor = [System.Drawing.Color]::Firebrick }
                    [void]$lvChk.Items.Add($item)
                }
            } catch { $errors++; Write-Log "Prüfen fehlgeschlagen für $($m.PrimarySmtpAddress): $($_.Exception.Message)" }
            $pbChk.Value = [Math]::Min($pbChk.Maximum, $pbChk.Value + 1)
            $lblChkState.Text = "$($pbChk.Value) / $($all.Count) geprüft, $($script:CheckResults.Count) Treffer"
            [System.Windows.Forms.Application]::DoEvents()
        }
        if ($script:CancelCheck) { $lblChkState.Text += ' (abgebrochen)' }
        if ($errors) { Show-Info "$errors Postfächer konnten nicht geprüft werden (Details im Protokoll)." }
        Write-Log "Alle Postfächer geprüft: $($pbChk.Value) von $($all.Count), $($script:CheckResults.Count) Treffer"
    } finally {
        $btnChkAll.Enabled = $true; $btnChkCsv.Enabled = $true; $btnChkCancel.Enabled = $false
    }
} })

$btnChkCsv.Add_Click({ Invoke-Safe {
    if (-not $script:CheckResults.Count) { throw 'Keine Ergebnisse. Bitte zuerst "Alle prüfen".' }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Filter = 'CSV (Semikolon getrennt)|*.csv'
    $dlg.FileName = "Weiterleitungen_$(Get-Date -Format yyyyMMdd_HHmm).csv"
    $dlg.InitialDirectory = [Environment]::GetFolderPath('Desktop')
    if ($dlg.ShowDialog() -ne 'OK') { return }
    $script:CheckResults |
        Select-Object Name, Postfach, WeiterleitungSMTP, WeiterleitungObjekt, KopieBehalten,
                      @{ n = 'RegelnMitWeiterleitung'; e = { $_.RegelnText } },
                      AutoAntwortStatus, AutoAntwortJetztAktiv, AutoAntwortVon, AutoAntwortBis |
        Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    Show-Info "Gespeichert: $($dlg.FileName)"
} })

# --------------------------------------------------------------------------------------------
# Start / Ende
# --------------------------------------------------------------------------------------------
$form.Add_Shown({
    Update-Status
    Update-ForwardingList
    $form.Refresh()

    # Module laden
    try { Import-RequiredModule ActiveDirectory }
    catch { Show-Msg "$($_.Exception.Message)`n`nOhne dieses Modul funktionieren nur die Register ""Weiterleitung"" und ""Prüfen""." 'Modul fehlt' 'OK' 'Warning' | Out-Null }

    # Exchange Online automatisch verbinden (bei On-Premises über den Knopf im Register "Anmeldung")
    if ([string]$cbExType.SelectedItem -eq 'Exchange Online') {
        Invoke-Safe {
            $status.Text = 'Lade Modul ExchangeOnlineManagement und verbinde mit Exchange Online …'
            $form.Refresh()
            if (Connect-ExchangeInteractive 'Exchange Online' '') { Update-Status }
        }
        Update-Status
    }

    $expired = Get-ExpiredForwardings
    if ($expired.Count) {
        Show-Msg ("Folgende Mail-Weiterleitungen sind abgelaufen:`n`n$(Format-ExpiredText $expired)`n`n" +
                  "Entfernen im Register ""Weiterleitung"" (nach der Anmeldung an Exchange).") `
                 'Weiterleitungen abgelaufen' 'OK' 'Warning' | Out-Null
        $tabs.SelectedTab = $tabFw
    }
})
$form.Add_FormClosed({ Disconnect-ExchangeSafe })

[void]$form.ShowDialog()
$form.Dispose()
