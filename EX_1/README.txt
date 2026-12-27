EXCEL-ZELLTEST – PWA
1. Excel-Datei auswählen.
2. Inhalt von C3 im ERSTEN Tabellenblatt wird angezeigt.
3. D4 wird auf "Hallo Ralf" gesetzt.
4. Mit dem Download-Button wird eine neue Datei *_geaendert.xlsx erstellt. Das Original bleibt unverändert.

Dateien: index.html (App), manifest.webmanifest (PWA-Daten), sw.js (Offline-Cache), zwei App-Symbole.

WICHTIG:
- Über HTTPS veröffentlichen und öffnen (z.B. GitHub Pages).
- SheetJS wird von jsDelivr geladen; für das Einlesen/Schreiben ist Internet erforderlich.
- Zum Test eine normale .xlsx-Datei verwenden. Makros und komplexe Excel-Spezialfunktionen können beim erneuten Speichern verloren gehen.
- Es wird nur das erste Tabellenblatt bearbeitet.

GitHub Pages: Alle Dateien in dein bestehendes Repository hochladen und Commit changes drücken. Die GitHub-Pages-Adresse bleibt gleich. Nach dem erneuten Deployment Seite neu laden.
