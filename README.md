# MailStoreFixer

Windows-Programm für Betreiber einer **MailStore Service Provider Edition (SPE)**:
Es trägt nach dem Update auf MailStore 26.5 die neuen Redirect-URIs in die
Microsoft-365-App-Registrierung (Entra ID) eines Kunden ein – für viele Kunden
nacheinander, ohne Handarbeit im Entra Admin Center.

*English summary: a small Windows GUI tool for MailStore SPE providers. After
updating to MailStore 26.5 it adds the newly required redirect URIs to each
customer's Microsoft Entra app registration. The user interface is German.*

## Hintergrund

Ab MailStore 26.5 verarbeitet nicht mehr der Server, sondern der jeweilige
Client die OIDC-Weiterleitung. Jeder Client braucht deshalb eine eigene
Redirect-URI in der App-Registrierung. Ohne diese Anpassung können sich über
Microsoft 365 synchronisierte Benutzer nicht mehr anmelden. Details:
[Aktualisierung der 3rd-Party Identity Server Integration](https://help.mailstore.com/de/server/Aktualisierung_der_3rd-Party_Identity_Server_Integration).

## Was das Programm einträgt

| Client | Plattform in Entra ID | Redirect-URI |
|---|---|---|
| Desktop-Client | Mobilgerät- und Desktopanwendungen | `ms-appx-web://microsoft.aad.brokerplugin/<Anwendungs-ID>` |
| Web Access | Single-Page-Webanwendung | `https://<fqdn>/<instanz>/app/login` |
| Outlook-Add-in | Web | `https://<fqdn>/<instanz>/app/login/oidc-callback` |

- `<instanz>` wird sowohl mit der **Instanz-ID** als auch mit dem **Alias**
  eingetragen, weil die Redirect-URI den Pfad enthält, den der Benutzer aufruft.
- Vorhandene fremde Einträge bleiben erhalten.
- Eine URI, die in der falschen Plattform steht, wird in die richtige verschoben.
- Die alte URI `…/oidc/signin` bleibt stehen, solange du das Häkchen zum
  Entfernen nicht setzt.

## Voraussetzungen

- Windows 10/11 oder Windows Server, 64 Bit. Eine .NET-Runtime ist nicht nötig.
- Netzwerkzugriff auf die Management API des SPE (Standard-Port 8474) und ein
  SPE-Administrator.
- Im Kunden-Tenant ein Konto, das App-Registrierungen ändern darf (z. B.
  Anwendungsadministrator).

## Download

Die fertige `MailStoreFixer.exe` liegt unter **Releases**. Daneben steht eine
`.sha256`-Datei zur Prüfung. Die EXE ist nicht signiert; Windows SmartScreen
kann deshalb beim ersten Start warnen.

## Benutzung

1. **Kunden vom SPE laden:** Server, Port, Benutzer und Passwort der Management
   API eingeben. Nutzt der SPE das selbstsignierte Standard-Zertifikat, das
   Häkchen „Zertifikatsfehler ignorieren“ setzen.
2. **Kunde laden + Microsoft 365 Anmeldung:** Kunden in der Liste auswählen.
   Das Programm liest Tenant und Anwendungs-ID aus MailStore und prüft ohne
   Anmeldung, ob die URIs schon eingetragen sind. Nur wenn etwas fehlt, öffnet
   es den Browser zur Anmeldung und wählt die passende App-Registrierung vor.
3. **Änderungen anwenden:** Die Gegenüberstellung prüfen (`+` neu, `-` entfernt)
   und bestätigen. Danach liest das Programm die App erneut und meldet, ob der
   gespeicherte Stand dem Soll entspricht.

Mit **Alle Kunden prüfen (ohne Anmeldung)** bekommt jeder Kunde in der Liste
ein Symbol: `✔` erledigt, `⚠` unvollständig, `✘` offen, `–` kein Microsoft 365,
`?` Fehler. Das Filterfeld sucht auch nach diesen Symbolen. Die Prüfung fragt
den öffentlichen Anmelde-Endpunkt von Microsoft, ob er die jeweilige URI
akzeptiert. Sie erkennt, ob eine URI eingetragen ist, aber nicht, in welcher
Plattform; das zeigt erst die Statuszeile nach der Anmeldung. Angenommen wird
dabei die Adresse `https://<SPE-Server>/<Instanz-ID bzw. Alias>`.

Die Felder Tenant, Client-ID und Basis-URLs lassen sich von Hand korrigieren,
etwa wenn ein Kunde über einen eigenen Hostnamen zugreift. Mehrere Basis-URLs
werden mit `;` getrennt.

## Sicherheit und Datenschutz

- **SPE:** Es werden nur lesende Funktionen aufgerufen (`GetInstances`,
  `GetDirectoryServicesConfiguration`, `GetCredentials`). An MailStore selbst
  ändert das Programm nichts.
- **Microsoft 365:** Die Anmeldung läuft über die öffentliche Microsoft-App
  „Microsoft Graph Command Line Tools“ mit der delegierten Berechtigung
  `Application.ReadWrite.All`. Dafür kann im Tenant einmalig eine
  Admin-Zustimmung abgefragt werden. Tokens werden nicht gespeichert; pro
  Kunde wird neu angemeldet.
- **Vorabprüfung:** Sie sendet nur Tenant-ID, Anwendungs-ID und die zu
  prüfende Redirect-URI an `login.microsoftonline.com`, ohne Anmeldung und
  ohne etwas zu ändern.
- **Gespeicherte Daten:** Server, Port und Benutzername liegen unter
  `%AppData%\MailStoreFixer\settings.json`. Das Passwort wird nicht gespeichert.
- **Zertifikatsprüfung:** „Zertifikatsfehler ignorieren“ schaltet die Prüfung
  des SPE-Zertifikats ab. Nur in einem Netz verwenden, dem du vertraust.

## Selbst bauen

Benötigt das [.NET 8 SDK](https://dotnet.microsoft.com/download).

```
dotnet publish MailStoreFixer.csproj -c Release -o publish
```

Das Ergebnis ist `publish\MailStoreFixer.exe`.

## Versionen

Die Versionsnummern folgen [Semantic Versioning](https://semver.org/lang/de/),
alle Änderungen stehen im [CHANGELOG](CHANGELOG.md). Ein Release entsteht, indem
ein Tag der Form `v1.2.3` gepusht wird; GitHub Actions baut dann die EXE und
hängt sie an das Release.

## Mitmachen

Fehlerberichte und Pull Requests sind willkommen. Bitte in Fehlerberichten
keine Passwörter, Zertifikate oder Kundendaten posten – das Protokoll des
Programms kann Tenant- und Anwendungs-IDs enthalten.

## Lizenz und Haftung

[MIT-Lizenz](LICENSE). Die Nutzung erfolgt auf eigene Verantwortung; prüfe die
Gegenüberstellung, bevor du Änderungen anwendest.

Dies ist kein Produkt der MailStore Software GmbH und wird von ihr nicht
unterstützt. MailStore und Microsoft 365 sind Marken ihrer jeweiligen Inhaber.
