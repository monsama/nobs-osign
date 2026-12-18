# AD User Tool

Kleine PowerShell-GUI (WinForms) für den Alltag im Active Directory / Exchange:

- **Benutzer anlegen** (Vorname, Nachname, Anmeldename wird vorgeschlagen, UPN-Suffix, OU, Kennwort/Generator, E-Mail, Telefon, Mobil)
- **Gruppen zuweisen / entfernen** (Suche, Mehrfachauswahl)
- **Proxyadressen** pflegen (hinzufügen, entfernen, primäre `SMTP:` setzen; `mail` wird mitgezogen)
- **E-Mail und Telefon** setzen
- **Mail-Weiterleitung** für N Tage (Standard 30) mit **Meldung nach Ablauf**
- **Prüfen**: hat ein Postfach eine Weiterleitung, eine Posteingangsregel mit Weiterleitung/Umleitung
  oder eine automatische Antwort? Einzeln oder für alle Postfächer, mit CSV-Export.

Dazu zwei eigenständige Scripts ohne GUI: `Check-Weiterleitung.ps1` und `Report-Weiterleitungen.ps1` (siehe unten).

## Module und Anmeldung

Beim Start lädt das Tool die Module selbst:

- **ExchangeOnlineManagement**: wird bei Bedarf automatisch für den eigenen Benutzer installiert
  (`Install-Module -Scope CurrentUser`, keine Administratorrechte nötig).
- **ActiveDirectory** (RSAT): wird geladen; fehlt es, kommt ein Hinweis, wie man es installiert
  (das geht nur als Administrator, nicht aus der PowerShell Gallery).

Danach verbindet es sich **automatisch mit Exchange Online** (Microsoft-Anmeldefenster). Bricht man die
Anmeldung ab, wird sie beim ersten Exchange-Befehl (Weiterleitung, Prüfen) erneut angeboten.

Die Anmeldung erfolgt jeweils interaktiv, Kennwörter werden nicht gespeichert:

| Ziel | Anmeldung |
|---|---|
| Active Directory | Windows-Anmeldedialog (`DOMÄNE\Benutzer`), optional mit festem DC |
| Exchange Online | Microsoft-Anmeldefenster (Modern Auth, MFA) über `Connect-ExchangeOnline` |
| Exchange On-Premises | Windows-Anmeldedialog, Remote-PowerShell auf `http://<server>/PowerShell/` (Kerberos) |

## Voraussetzungen

- Windows PowerShell 5.1
- RSAT: Modul **ActiveDirectory** (für Benutzer anlegen/bearbeiten)
- Internetzugang zur PowerShell Gallery beim ersten Start (für die Installation von ExchangeOnlineManagement)
- Ein Konto mit Exchange-Adminrechten (z. B. Exchange-Administrator oder „Recipient Management“)

## Start

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\ADUserTool.ps1
```

## Weiterleitungen und Meldung nach Ablauf

- Gesetzt wird `ForwardingSmtpAddress` (optional mit Kopie im Postfach: `DeliverToMailboxAndForward`).
- Jede Weiterleitung wird in `%APPDATA%\ADUserTool\weiterleitungen.json` mit Ablaufdatum vermerkt.
- Nach Ablauf kommt eine Meldung:
  - beim nächsten Start des Tools, und
  - über eine **geplante Aufgabe** (`ADUserTool Weiterleitung <Postfach>`) zum Ablaufzeitpunkt, auch wenn das Tool nicht offen ist.
    Die Meldung bietet an, die Weiterleitung gleich zu entfernen (mit Anmeldung an Exchange).
    Bei „Nein“ kommt die Erinnerung am nächsten Tag wieder.
- Die geplante Aufgabe läuft unter dem eigenen Konto und nur, wenn man angemeldet ist. Lag der PC zum Zeitpunkt aus, kommt sie beim nächsten Mal.
  Das Script darf daher nach dem Setzen nicht verschoben werden (sonst Weiterleitung neu setzen).

Hinweis Exchange Online: Externe Weiterleitungen werden von der Standard-Richtlinie für ausgehenden Spam oft blockiert
(„Automatische Weiterleitung“ in Microsoft Defender muss dafür erlaubt sein).

## Protokoll

Alle Änderungen landen in `%APPDATA%\ADUserTool\aktionen.log`.

## Eigenständige Prüf-Scripts

Beide laden ExchangeOnlineManagement (installieren es bei Bedarf) und verbinden sich selbst mit Exchange Online,
falls noch keine Verbindung besteht. Die Verbindung bleibt in der PowerShell-Sitzung offen, weitere Aufrufe fragen nicht erneut.

Ein Postfach prüfen (Weiterleitung, Posteingangsregeln, automatische Antwort):

```powershell
.\Check-Weiterleitung.ps1 -Identity max.muster@firma.ch
```

Alle Postfächer prüfen, Treffer als CSV (Semikolon, für Excel) auf den Desktop:

```powershell
.\Report-Weiterleitungen.ps1
```

Mit Posteingangsregeln (langsamer) und eigenem Speicherort:

```powershell
.\Report-Weiterleitungen.ps1 -IncludeInboxRules -CsvPath C:\temp\weiterleitungen.csv
```

Mit `-AdminUpn admin@firma.ch` wird das Admin-Konto im Anmeldefenster vorgeschlagen.

Nicht erfasst werden Weiterleitungen über Nachrichtenflussregeln (Transportregeln) des Admins:

```powershell
Get-TransportRule | Where-Object { $_.RedirectMessageTo -or $_.BlindCopyTo -or $_.CopyTo } |
    Format-Table Name, State, RedirectMessageTo, BlindCopyTo, CopyTo
```
