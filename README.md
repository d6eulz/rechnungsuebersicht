# Rechnungsübersicht

Fasst Word-Rechnungen (.doc und .docx) pro Patient zusammen. Übernommen werden nur Name, Rechnungsdatum und Rechnungsbetrag. Das Ergebnis ist ein Word-Dokument mit allen ausgewählten Rechnungen, alphabetisch nach Patienten sortiert, mit Anzahl und Summe.

> **Niemals echte Rechnungen oder Patientendaten in dieses Repository hochladen, auch nicht in Issues oder Screenshots.** Das Repository ist öffentlich, und gelöschte Dateien bleiben im Verlauf abrufbar.

## Benutzung

1. Oben auf **Code** und dann auf **Download ZIP** klicken und die ZIP-Datei entpacken.
2. `rechnungsuebersicht.html` per Doppelklick in einem aktuellen Edge, Chrome, Firefox oder Safari öffnen.
3. Rechnungen oder einen ganzen Ordner auswählen.
4. Gelb markierte Zeilen mit der Originalrechnung vergleichen, korrigieren oder ausschließen.
5. Das Word-Dokument für alle ausgewählten oder für einzelne Patienten erstellen.

Eine Installation oder Internetverbindung ist nicht nötig.

## Grenzen der Erkennung

- Name, Datum und Betrag werden anhand üblicher Bezeichnungen erkannt. Unsichere Treffer werden markiert, trotzdem kann auch ein nicht markierter Wert falsch sein. Bei jeder neuen Vorlage zuerst einige Ergebnisse mit den Originalen vergleichen.
- Eine Datei wird als eine Rechnung behandelt.
- In Word eingebettete Excel-Tabellen werden gelesen. Ist eine Tabelle nur als Bild eingefügt, muss der Betrag von Hand eingetragen werden.
- Zwei Patienten mit gleichem Namen lassen sich nur trennen, wenn das Geburtsdatum in den Rechnungen steht.
- Nicht gelesen werden gescannte Bilder, kennwortgeschützte Dateien und Word-Formate vor Word 97.

## Datenschutz

**Was das Tool tut**

- Die Verarbeitung findet nur im Browserfenster auf dem eigenen Computer statt. Es gibt keinen Server, keine Cloud, kein Tracking und keine fremden Programmbibliotheken.
- Eine Sicherheitsrichtlinie in der Datei (Content Security Policy) sperrt Netzwerkanfragen und fremden Code.
- Der Text einer Rechnung liegt beim Einlesen kurz im Arbeitsspeicher und wird danach verworfen. Diagnosen werden nicht angezeigt oder exportiert.
- Das Geburtsdatum dient nur dazu, Patienten mit gleichem Namen zu unterscheiden, und erscheint nur in diesem Fall.
- Das Tool speichert selbst nichts. Nach dem Schließen des Fensters sind die eingelesenen Angaben weg. Die Originaldateien bleiben unverändert.

**Was beim Betreiber liegt**

Das Tool allein macht eine Verarbeitung nicht DSGVO-konform. Auch die fertige Übersicht enthält vertrauliche Patientendaten. Vor dem Einsatz sind insbesondere zu klären:

- Rechtsgrundlage, Schweigepflicht und Eintrag im Verzeichnis der Verarbeitungstätigkeiten
- verschlüsselte Festplatte, persönliches Benutzerkonto und Zugriffsrechte
- Speicherort der Übersichten: Download-Ordner werden manchmal automatisch mit einer Cloud abgeglichen
- Aufbewahrungs- und Löschfristen sowie der sichere Versand
- Browser-Erweiterungen, die Seiteninhalte mitlesen können: am besten ein Browserprofil ohne Erweiterungen verwenden

Bei Übersichten für nur einen Patienten steht dessen Name im Dateinamen, um Verwechslungen zu vermeiden. Dieser Text ist keine Rechtsberatung. Den Einsatz bitte mit dem Datenschutzbeauftragten abstimmen.

## Entwicklung

Nach Änderungen an der HTML-Datei `python tests/csp.py` ausführen, sonst blockiert die Sicherheitsrichtlinie das Skript. `python tests/test_tool.py` prüft das Tool mit erfundenen Rechnungen.
