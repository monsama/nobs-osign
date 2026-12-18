# AD User Tool

Kleine PowerShell-GUI (WinForms) für den Alltag im Active Directory / Exchange:

- **Benutzer anlegen** (Vorname, Nachname, Anmeldename wird vorgeschlagen, UPN-Suffix, OU, Kennwort/Generator, E-Mail, Telefon, Mobil)
- **Gruppen zuweisen / entfernen** (Suche, Mehrfachauswahl)
- **Proxyadressen** pflegen (hinzufügen, entfernen, primäre `SMTP:` setzen; `mail` wird mitgezogen)
- **E-Mail und Telefon** setzen
- **Mail-Weiterleitung** für N Tage (Standard 30) mit **Meldung nach Ablauf**

## Anmeldung

Die Anmeldung erfolgt jeweils interaktiv, Kennwörter werden nicht gespeichert:

| Ziel | Anmeldung |
|---|---|
| Active Directory | Windows-Anmeldedialog (`DOMÄNE\Benutzer`), optional mit festem DC |
| Exchange Online | Microsoft-Anmeldefenster (Modern Auth, MFA) über `Connect-ExchangeOnline` |
| Exchange On-Premises | Windows-Anmeldedialog, Remote-PowerShell auf `http://<server>/PowerShell/` (Kerberos) |

## Voraussetzungen

- Windows PowerShell 5.1
- RSAT: Modul **ActiveDirectory**
- Für Exchange Online: `Install-Module ExchangeOnlineManagement -Scope CurrentUser`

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
