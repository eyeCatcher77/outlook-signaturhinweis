# Changelog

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
