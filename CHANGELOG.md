# Changelog

## 1.2.0 – 2026-12-16

- Nur-Text- (.txt) und Rich-Text-Signaturen (.rtf) erhalten den Hinweis aus der neuen
  Datei `hinweis.txt` (gleiche Platzhalter wie `hinweis.html`).
- Neue Einstellung `HinweisTextDatei`.

## 1.1.0 – 2026-12-16

- Platzhalter im Hinweistext (`{{Von}}`, `{{Bis}}`, …) mit Werten aus `config.json`.
  Für ein neues Jahr muss nur noch die Konfiguration angepasst werden.
- Warnung, wenn im Hinweistext Platzhalter ohne Wert stehen.
- README: Abschnitt zur eigenen, dauerhaften Konfiguration.

## 1.0.0 – 2026-12-16

Erste öffentliche Version.

- Einstellungen in `config.json`, Hinweistext in `hinweis.html`
- Mehrere Ankertexte mit Priorität, Einfügen vor oder nach dem Absatz
- Tolerante Suche (Zeilenumbrüche, `&nbsp;`, Umlaute als Entitäten)
- `NurMitAnker`: Signaturen ohne Anker werden übersprungen, Dateiname egal
- Zeitsteuerung mit automatischem Entfernen ab Enddatum
- Autostart ohne Admin-Rechte, räumt sich nach Ablauf selbst auf
- Erhält die Kodierung der Signaturdatei (Windows-1252, UTF-8, UTF-16)
- Sicherung der Originale und Protokoll unter `%LOCALAPPDATA%`
