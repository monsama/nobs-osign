<#
.SYNOPSIS
    Prüft ein Postfach in Exchange Online: Postfach-Weiterleitung, Posteingangsregeln mit
    Weiterleitung/Umleitung und automatische Antwort (Abwesenheit).
.DESCRIPTION
    Lädt das Modul ExchangeOnlineManagement (installiert es bei Bedarf für den eigenen Benutzer)
    und verbindet sich interaktiv mit Exchange Online, falls noch keine Verbindung besteht.
    Die Verbindung bleibt danach in der PowerShell-Sitzung offen; weitere Aufrufe fragen nicht erneut.
.EXAMPLE
    .\Check-Weiterleitung.ps1 -Identity max.muster@firma.ch
.EXAMPLE
    .\Check-Weiterleitung.ps1 -Identity max.muster@firma.ch -AdminUpn admin@firma.ch
#>
param(
    [Parameter(Mandatory)][string]$Identity,   # E-Mail-Adresse oder UPN des zu prüfenden Postfachs
    [string]$AdminUpn                          # optional: Admin-Konto für das Anmeldefenster vorschlagen
)
$ErrorActionPreference = 'Stop'

# --- Modul laden (bei Bedarf installieren) und mit Exchange Online verbinden -----------------
function Connect-ExoIfNeeded([string]$AdminUpn) {
    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        Write-Host 'Installiere Modul ExchangeOnlineManagement (nur für diesen Benutzer) …' -ForegroundColor Yellow
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $nuget = Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue |
                 Where-Object { $_.Version -ge [version]'2.8.5.201' }
        if (-not $nuget) { Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null }
        Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser -Repository PSGallery -Force -AllowClobber
    }
    Import-Module ExchangeOnlineManagement -Global -ErrorAction Stop

    $connected = $false
    if (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue) {
        $connected = [bool](Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_.State -eq 'Connected' })
    }
    if (-not $connected) {
        Write-Host 'Verbinde mit Exchange Online (Anmeldefenster) …' -ForegroundColor Cyan
        $p = @{ ShowBanner = $false }
        if ($AdminUpn) { $p.UserPrincipalName = $AdminUpn }
        Connect-ExchangeOnline @p
    }
}

function Remove-Html([string]$Html) {
    if (-not $Html) { return '' }
    $t = $Html -replace '(?i)<br\s*/?>|</p>|</div>', "`n" -replace '<[^>]+>', '' -replace '&nbsp;', ' ' -replace '&amp;', '&' -replace '&lt;', '<' -replace '&gt;', '>'
    (($t -split "\r?\n" | ForEach-Object { $_.TrimEnd() } | Where-Object { $_ }) -join "`n").Trim()
}
function Format-RuleTargets($Rule) {
    (@($Rule.ForwardTo) + @($Rule.ForwardAsAttachmentTo) + @($Rule.RedirectTo) | Where-Object { $_ }) -join ', '
}

Connect-ExoIfNeeded $AdminUpn

$m  = Get-Mailbox -Identity $Identity
$id = [string]$m.PrimarySmtpAddress

# --- Postfach-Weiterleitung ---------------------------------------------------------------
Write-Host "`n=== Postfach-Weiterleitung: $($m.DisplayName) <$id> ===" -ForegroundColor Cyan
$fwdObj = if ($m.ForwardingAddress) { (Get-Recipient -Identity ([string]$m.ForwardingAddress)).PrimarySmtpAddress } else { $null }
if ($m.ForwardingSmtpAddress -or $fwdObj) {
    if ($m.ForwardingSmtpAddress) { Write-Host "  an (SMTP):   $(([string]$m.ForwardingSmtpAddress) -replace '^smtp:', '')" -ForegroundColor Yellow }
    if ($fwdObj)                  { Write-Host "  an (Objekt): $fwdObj" -ForegroundColor Yellow }
    Write-Host "  Kopie im Postfach behalten: $(if ($m.DeliverToMailboxAndForward) { 'ja' } else { 'nein' })"
} else { Write-Host '  keine' -ForegroundColor Green }

# --- Posteingangsregeln -------------------------------------------------------------------
Write-Host "`n=== Posteingangsregeln mit Weiterleitung/Umleitung ===" -ForegroundColor Cyan
$rules = @(Get-InboxRule -Mailbox $id | Where-Object { $_.ForwardTo -or $_.ForwardAsAttachmentTo -or $_.RedirectTo })
if ($rules.Count) {
    foreach ($rule in $rules) {
        Write-Host "  [$(if ($rule.Enabled) { 'ein' } else { 'aus' })] $($rule.Name): $(Format-RuleTargets $rule)" -ForegroundColor Yellow
    }
} else { Write-Host '  keine' -ForegroundColor Green }

# --- Automatische Antwort -----------------------------------------------------------------
Write-Host "`n=== Automatische Antwort ===" -ForegroundColor Cyan
$ar = Get-MailboxAutoReplyConfiguration -Identity $id
$state = [string]$ar.AutoReplyState
switch ($state) {
    'Disabled'  { Write-Host '  aus' -ForegroundColor Green }
    'Enabled'   { Write-Host '  EIN (unbefristet)' -ForegroundColor Yellow }
    'Scheduled' {
        $now = Get-Date
        $active = $now -ge $ar.StartTime -and $now -le $ar.EndTime
        Write-Host ("  GEPLANT: {0:dd.MM.yyyy HH:mm} bis {1:dd.MM.yyyy HH:mm}   (jetzt aktiv: {2})" -f
                    $ar.StartTime, $ar.EndTime, $(if ($active) { 'ja' } else { 'nein' })) -ForegroundColor Yellow
    }
}
if ($state -ne 'Disabled') {
    Write-Host "  Extern senden an: $($ar.ExternalAudience)"
    Write-Host "`n--- Interne Nachricht ---`n$(Remove-Html $ar.InternalMessage)"
    Write-Host "`n--- Externe Nachricht ---`n$(Remove-Html $ar.ExternalMessage)"
}
Write-Host ''
