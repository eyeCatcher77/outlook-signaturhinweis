# outlook-signaturhinweis

Fügt einen **zeitlich begrenzten Hinweis** – z. B. zu Betriebsferien – automatisch in die
Outlook-Signaturen aller Mitarbeitenden ein und **entfernt ihn nach Ablauf von selbst wieder**.
Ohne Gruppenrichtlinie, ohne Intune, ohne Admin-Rechte: ein Doppelklick pro Arbeitsplatz genügt.

*English summary: PowerShell script that inserts a time-limited notice (e.g. holiday closure)
into classic Outlook signatures at a configurable anchor text and removes it automatically
afterwards. No admin rights or GPO needed. Documentation is in German.*


---

## Was das Skript macht

- Durchsucht die Signaturen unter `%APPDATA%\Microsoft\Signatures` (klassisches Outlook).
- Sucht in jeder Signatur nach einem **Ankertext**, z. B. der Zeile mit dem Firmennamen
  („… PartG mbB“, „… GmbH“), und setzt den Hinweis **direkt darunter** (oder darüber).
- Achtet auf das Datum:
  - vor dem **Start**: nichts
  - zwischen **Start** und **Ende**: Hinweis drin
  - ab **Ende**: Hinweis wird entfernt
- Läuft beliebig oft, ohne den Hinweis doppelt einzufügen. Textänderungen werden beim
  nächsten Lauf übernommen.
- Sichert jede Signatur vor der ersten Änderung und schreibt ein Protokoll.
- Optional: trägt sich in den **Autostart des Benutzers** ein, läuft bei jeder Anmeldung mit
  und **räumt sich nach Ablauf selbst auf**.

## Einschränkungen – bitte vorher lesen

| | |
|---|---|
| ✅ | Klassisches Outlook für Windows (Microsoft 365 / Outlook 2016 ff.) |
| ❌ | Neues Outlook, Outlook im Web, Outlook mobil – diese nutzen die lokalen Signaturdateien nicht |
| ✅ | Nur-Text- (.txt) und Rich-Text-Signaturen (.rtf) – mit dem schlichten Text aus `hinweis.txt` |
| ⚠️ | **Roaming-Signaturen**: Gleicht Outlook die Signaturen mit der Cloud ab, kann es die geänderte Datei wieder überschreiben. Dann `"RoamingAus": true` setzen (schaltet den Abgleich für den Benutzer per Registry ab). |
| ⚠️ | Das Entfernen passiert bei der **Windows-Anmeldung**. Wer den Rechner nur sperrt, behält den Hinweis bis zur nächsten echten Anmeldung. |
| ⚠️ | Unsignierte Skripte können durch Smart App Control, AppLocker o. Ä. blockiert werden. |

## Dateien

| Datei | Zweck |
|---|---|
| `Signaturhinweis.ps1` | Das Skript |
| `config.json` | Alle Einstellungen (Zeitraum, Ankertexte, …) |
| `hinweis.html` | Der Hinweistext als HTML (für normale Mails) |
| `hinweis.txt` | Derselbe Text ohne Formatierung (für Nur-Text- und Rich-Text-Mails) |
| `Signaturhinweis-starten.cmd` | Startdatei zum Doppelklicken für die Mitarbeitenden |

## Schnellstart

1. Repository herunterladen (grüner Button **Code → Download ZIP**) und entpacken.
2. Bei allen Dateien: Rechtsklick → Eigenschaften → **„Zulassen“** anhaken
   (Windows markiert heruntergeladene Dateien als „aus dem Internet“).
3. `hinweis.html` und `hinweis.txt` anpassen (Text, Farben).
4. `config.json` anpassen: mindestens `Start`, `Ende` und `Anker` (siehe unten).
5. **Testlauf** – zeigt nur an, was passieren würde:
   ```powershell
   cd "C:\Pfad\zum\Ordner"
   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
   .\Signaturhinweis.ps1 -WhatIf
   ```
6. Echter Lauf, dann Outlook neu starten und eine neue Mail öffnen:
   ```powershell
   .\Signaturhinweis.ps1
   ```

> **Wichtig beim Bearbeiten:** `Signaturhinweis.ps1` muss als **UTF-8 mit BOM** gespeichert
> bleiben (Editor → Speichern unter → Codierung „UTF-8 mit BOM“), sonst werden Umlaute falsch
> dargestellt. `config.json` und `hinweis.html` sind normales UTF-8.

## Konfiguration (`config.json`)

```json
{
  "Name": "Signaturhinweis",
  "Kennung": "SIGNATURHINWEIS",
  "Start": "2026-12-14",
  "Ende": "2027-01-04",
  "Platzhalter": { "Von": "24.12.2026", "Bis": "03.01.2027", "WiederAb": "04.01.2027" },
  "Anker": ["PartG mbB", "GmbH", "Mit freundlichen Grüßen"],
  "Einfuegen": "Nach",
  "NurMitAnker": true,
  "Position": "Oben",
  "Nur": ["*"],
  "Ohne": [],
  "RoamingAus": false,
  "HinweisDatei": "hinweis.html"
}
```

| Einstellung | Bedeutung |
|---|---|
| `Platzhalter` | Werte für `{{…}}` im Hinweistext, z. B. `"Von": "24.12.2026"` ersetzt `{{Von}}`. Beliebige eigene Namen möglich. So muss im nächsten Jahr nur die `config.json` geändert werden. |
| `Start` | Erster Tag mit Hinweis (`JJJJ-MM-TT`) |
| `Ende` | **Ab** diesem Tag wird der Hinweis entfernt – also i. d. R. der erste Arbeitstag nach der Schließung |
| `Anker` | Liste von Texten, nach denen in der Signatur gesucht wird. **Der erste gefundene gewinnt.** Groß-/Kleinschreibung egal. |
| `Einfuegen` | `Nach` = Hinweis unter den Absatz mit dem Anker, `Vor` = darüber |
| `NurMitAnker` | `true` = Signaturen ohne Anker werden **übersprungen** (empfohlen – so bleiben Textbausteine unberührt und der Dateiname spielt keine Rolle). `false` = Signaturen ohne Anker bekommen den Hinweis an `Position`. |
| `Position` | Rückfall bei `NurMitAnker: false`: `Oben` oder `Unten` in der Signatur |
| `Nur` / `Ohne` | Filter auf den Dateinamen der Signatur, Platzhalter erlaubt, z. B. `"Ohne": ["*privat*"]` |
| `RoamingAus` | `true` = Roaming-Signaturen für den Benutzer abschalten |
| `Name` | Name für Protokoll-/Autostart-Ordner (`%LOCALAPPDATA%\<Name>`) |
| `Kennung` | Markierung im HTML. Nur ändern, wenn mehrere Hinweise parallel laufen sollen. |
| `HinweisDatei` | Pfad zum HTML-Hinweistext, relativ zur `config.json` |
| `HinweisTextDatei` | Pfad zum Nur-Text-Hinweis für .txt- und .rtf-Signaturen. Leer lassen oder Datei löschen, wenn diese Signaturen unverändert bleiben sollen. |

> **Nur-Text und Rich Text:** Outlook speichert jede Signatur dreifach (.htm, .txt, .rtf) und
> nimmt je nach Mailformat die passende. Die Ankersuche funktioniert dort mit einfachen Texten
> wie `PartG mbB` zuverlässig; Anker mit Umlauten werden in .rtf-Dateien nicht gefunden.

Jede Einstellung lässt sich beim Aufruf überschreiben, z. B.
`.\Signaturhinweis.ps1 -Anker "PartG mbB" -Einfuegen Vor`.

### Ankertexte wählen

Der Anker sollte ein Text sein, der **in jeder Signatur gleich** vorkommt – unabhängig vom
Namen der Person. Bewährt hat sich die **Rechtsform in der Firmenzeile**:

| Beispiel | Anker |
|---|---|
| „Steuerberater Müller Schmidt **PartG mbB**“ | `PartG mbB` |
| „Beispiel **GmbH**“ | `GmbH` |
| „Muster **GmbH & Co. KG**“ | `GmbH & Co. KG` |
| Kein Firmenname, nur Gruß | `Mit freundlichen Grüßen` |

Hinweise:

- Es zählt das **erste Vorkommen** nach Beginn der Signatur. Steht der Anker zusätzlich im
  Pflichtangaben-Block weiter unten, ist das egal – solange die Firmenzeile vorher kommt.
- Wählen Sie keinen Text, der in der Firmenzeile **und** davor auftaucht (z. B. im Namen).
- Leerzeichen und Umlaute werden tolerant gesucht (auch wenn Word sie als `&nbsp;`,
  Zeilenumbruch oder `&uuml;` speichert).

### Eigene Konfiguration behalten und jedes Jahr wiederverwenden

Legen Sie Ihre `config.json` und `hinweis.html` in einem **eigenen Ordner** ab (z. B. auf
dem Netzlaufwerk) – getrennt vom heruntergeladenen Tool. Für ein neues Jahr genügt es dann,
in der `config.json` `Start`, `Ende` und die `Platzhalter` anzupassen. Eine neue Version des
Tools tauscht nur `Signaturhinweis.ps1` aus; Ihre Einstellungen bleiben unberührt.

Der Aufruf mit eigener Konfiguration aus einem anderen Ordner:

```powershell
.\Signaturhinweis.ps1 -Konfig "I:\Signaturhinweis\Firma\config.json"
```

## Verteilung an die Mitarbeitenden

### Variante A: Netzlaufwerk + Doppelklick (ohne Admin-Rechte)

1. Alle Dateien gemeinsam in einen Ordner auf einem Netzlaufwerk legen,
   z. B. `I:\Signaturhinweis\`.
2. Den Mitarbeitenden den **Pfad** schicken (nicht die Datei als Anhang):
   „Bitte einmal doppelklicken auf `I:\Signaturhinweis\Signaturhinweis-starten.cmd`
   und danach Outlook neu starten.“

Die Startdatei ruft das Skript mit `-Autostart` auf. Es kopiert sich nach
`%LOCALAPPDATA%\<Name>\app`, trägt sich in den Autostart des Benutzers ein, entfernt den
Hinweis ab `Ende` bei der nächsten Anmeldung und löscht danach Autostart-Eintrag und Kopie.

> Wird die Freigabe mit vollem Servernamen (`\\server.firma.local\…`) angesprochen, zeigt
> Windows ggf. eine Sicherheitswarnung. Kurzname (`\\server\…`) oder Laufwerksbuchstabe
> vermeiden das meist.

> **Textänderungen nach der Verteilung** erreichen nur, wer erneut doppelklickt – der
> Autostart nutzt die lokale Kopie. Text daher vor der Verteilung fertigstellen.

### Variante B: Gruppenrichtlinie (Anmeldeskript)

Benutzerkonfiguration → Richtlinien → Windows-Einstellungen → Skripts → **Anmelden** → Reiter
**„Skripts“**:

- Skriptname: `powershell.exe`
- Parameter: `-NoProfile -ExecutionPolicy Bypass -File \\domäne\NETLOGON\Signaturhinweis\Signaturhinweis.ps1`

`-Autostart` ist hier nicht nötig, weil das Skript ohnehin bei jeder Anmeldung läuft.

### Variante C: Intune

Plattformskripte laufen nur **einmal** je Benutzer. Das automatische Entfernen findet dann
nicht statt – im Januar eine zweite Zuweisung mit `-Entfernen` einplanen oder Variante A nutzen.

## Hinweis vorzeitig entfernen

```powershell
.\Signaturhinweis.ps1 -Entfernen
```

Ein Doppelklick auf die Startdatei **nach** dem Enddatum entfernt den Hinweis ebenfalls.

## Fehlersuche

| Meldung / Symptom | Ursache |
|---|---|
| „0 Signatur(en) angepasst“ | Kein Anker in den Signaturen gefunden, oder `Nur`/`Ohne` filtert alles weg. Protokoll prüfen. |
| Angepasst, aber in Outlook nicht sichtbar | Outlook nicht neu gestartet · neues Outlook aktiv · Roaming überschreibt (→ `RoamingAus`) |
| Umlaute kaputt („fÃ¼r“) | `Signaturhinweis.ps1` nicht als UTF-8 **mit BOM** gespeichert |
| Hinweis an falscher Stelle | Anker kommt früher vor als gedacht → spezifischeren Anker wählen oder `Einfuegen` ändern |
| Fenster schließt sofort / rote Meldung | Skriptausführung blockiert (Smart App Control, AppLocker, Virenschutz) |

- **Protokoll:** `%LOCALAPPDATA%\<Name>\<Name>.log`
- **Sicherungen der Originale:** `%LOCALAPPDATA%\<Name>\Sicherung\` – bei geschlossenem
  Outlook zurück nach `%APPDATA%\Microsoft\Signatures` kopieren.

## Automatische Antworten (Abwesenheitsnotiz)

Nicht Teil dieses Skripts: Abwesenheitsnotizen liegen im Postfach auf dem Server, nicht auf
dem Rechner. Mit Exchange-Online-Adminrechten lassen sie sich zentral per
`Set-MailboxAutoReplyConfiguration` setzen (Achtung: überschreibt vorhandene Notizen,
und `-ExternalAudience All` nicht vergessen).

## Lizenz und Haftung

MIT-Lizenz, siehe [LICENSE](LICENSE). Nutzung auf eigene Verantwortung – vor der Verteilung
bitte immer an einem einzelnen Arbeitsplatz mit `-WhatIf` und einem echten Lauf testen.
