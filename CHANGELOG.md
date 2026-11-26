# Changelog

Alle nennenswerten Änderungen an diesem Projekt stehen in dieser Datei.

Das Format folgt [Keep a Changelog](https://keepachangelog.com/de/1.1.0/),
die Versionsnummern folgen [Semantic Versioning](https://semver.org/lang/de/).

## [Unreleased]

## [1.0.0] – 2026-11-26

### Hinzugefügt

- Instanzen (Kunden) über die MailStore SPE Management API laden und filtern.
- Anwendungs-ID und Tenant aus dem Microsoft-365-Credential der Instanz lesen.
- Anmeldung an Microsoft 365 im Browser und Auswahl der App-Registrierung;
  die in MailStore hinterlegte App wird vorausgewählt.
- Redirect-URIs für Desktop-Client, Web Access und Outlook-Add-in in den
  richtigen Plattform-Bereichen eintragen, jeweils für Instanz-ID und Alias.
- Falsch einsortierte URIs (z. B. `/app/login` unter „Web“) in die richtige
  Plattform verschieben.
- Gegenüberstellung der Änderungen mit Bestätigung vor dem Speichern und
  Kontrolle des Ergebnisses danach.
- Optional: alte URI `/oidc/signin` entfernen, „Öffentliche Clientflows
  zulassen“ aktivieren.
- Statusanzeige nach Auswahl der App: zeigt, ob der Fix bereits angewendet,
  unvollständig oder noch offen ist.
- Vorabprüfung ohne Microsoft-365-Anmeldung, für einen einzelnen Kunden oder
  für alle Kunden auf einmal; das Ergebnis steht als Symbol in der Kundenliste.
  Ist schon alles eingetragen, entfällt die Anmeldung.
