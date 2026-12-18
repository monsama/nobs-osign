<#
.SYNOPSIS
    Prüft alle Benutzer- und freigegebenen Postfächer in Exchange Online auf Weiterleitungen
    und automatische Antworten und speichert die Treffer als CSV.
.DESCRIPTION
    Lädt das Modul ExchangeOnlineManagement (installiert es bei Bedarf für den eigenen Benutzer)
    und verbindet sich interaktiv mit Exchange Online, falls noch keine Verbindung besteht.
.EXAMPLE
    .\Report-Weiterleitungen.ps1
.EXAMPLE
    .\Report-Weiterleitungen.ps1 -IncludeInboxRules -CsvPath C:\temp\bericht.csv
#>
param(
    [string]$CsvPath = (Join-Path ([Environment]::GetFolderPath('Desktop')) "Weiterleitungen_$(Get-Date -Format yyyyMMdd_HHmm).csv"),
    [switch]$IncludeInboxRules,    # langsamer: prüft zusätzlich die Posteingangsregeln jedes Postfachs
    [string]$AdminUpn              # optional: Admin-Konto für das Anmeldefenster vorschlagen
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

Write-Host 'Lade Postfächer …' -ForegroundColor Cyan
$mbx = @(Get-Mailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox, SharedMailbox)
$now = Get-Date
$i = 0
$errors = 0

$result = foreach ($m in $mbx) {
    $i++
    $id = [string]$m.PrimarySmtpAddress
    Write-Progress -Activity 'Prüfe Postfächer' -Status "$i / $($mbx.Count): $id" -PercentComplete ($i / [Math]::Max(1, $mbx.Count) * 100)
    try {
        $ar = Get-MailboxAutoReplyConfiguration -Identity $id
        $state = [string]$ar.AutoReplyState
        $arActive = $state -eq 'Enabled' -or ($state -eq 'Scheduled' -and $now -ge $ar.StartTime -and $now -le $ar.EndTime)

        $rules = @()
        if ($IncludeInboxRules) {
            $rules = @(Get-InboxRule -Mailbox $id -ErrorAction SilentlyContinue |
                       Where-Object { $_.ForwardTo -or $_.ForwardAsAttachmentTo -or $_.RedirectTo })
        }

        $fwdObj = ''
        if ($m.ForwardingAddress) {
            try { $fwdObj = [string](Get-Recipient -Identity ([string]$m.ForwardingAddress)).PrimarySmtpAddress }
            catch { $fwdObj = [string]$m.ForwardingAddress }
        }

        if ($m.ForwardingSmtpAddress -or $fwdObj -or $state -ne 'Disabled' -or $rules.Count) {
            [pscustomobject]@{
                Name                   = $m.DisplayName
                Postfach               = $id
                WeiterleitungSMTP      = ([string]$m.ForwardingSmtpAddress) -replace '^smtp:', ''
                WeiterleitungObjekt    = $fwdObj
                KopieBehalten          = $m.DeliverToMailboxAndForward
                RegelnMitWeiterleitung = ($rules | ForEach-Object { "$($_.Name)$(if (-not $_.Enabled) { ' (aus)' }): $(Format-RuleTargets $_)" }) -join ' | '
                AutoAntwortStatus      = $state
                AutoAntwortJetztAktiv  = $arActive
                AutoAntwortVon         = if ($state -eq 'Scheduled') { $ar.StartTime.ToString('dd.MM.yyyy HH:mm') } else { '' }
                AutoAntwortBis         = if ($state -eq 'Scheduled') { $ar.EndTime.ToString('dd.MM.yyyy HH:mm') } else { '' }
            }
        }
    } catch {
        $errors++
        Write-Warning "$id konnte nicht geprüft werden: $($_.Exception.Message)"
    }
}
Write-Progress -Activity 'Prüfe Postfächer' -Completed

$result = @($result)
$result | Format-Table Postfach, WeiterleitungSMTP, WeiterleitungObjekt, KopieBehalten, AutoAntwortStatus, AutoAntwortBis, RegelnMitWeiterleitung -AutoSize | Out-Host
if ($result.Count) {
    $result | Export-Csv -Path $CsvPath -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    Write-Host "$($result.Count) Treffer von $($mbx.Count) Postfächern, gespeichert in: $CsvPath" -ForegroundColor Cyan
} else {
    Write-Host "Keine Weiterleitungen oder automatischen Antworten in $($mbx.Count) Postfächern gefunden." -ForegroundColor Green
}
if ($errors) { Write-Host "$errors Postfächer konnten nicht geprüft werden (siehe Warnungen oben)." -ForegroundColor Yellow }
