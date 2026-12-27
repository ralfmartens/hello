# Spanisch-Lerntrainer PWA

## Installation auf GitHub Pages
1. Den Inhalt dieses Ordners in einen eigenen Ordner deines GitHub-Repositorys hochladen.
2. Änderungen committen.
3. Die Seite über die GitHub-Pages-Adresse dieses Unterordners öffnen.
4. Auf Android in Chrome über das Menü „Zum Startbildschirm hinzufügen“ installieren.

## Verwendung
- `.xlsm` oder `.xlsx` öffnen.
- Tabellenblatt auswählen.
- Zunächst wird nur Deutsch gezeigt; „Lösung“ zeigt Spanisch und Zusatzinformationen.
- Richtig/Falsch bewertet; Weiter überspringt; Merken setzt Können auf 0.
- „Arbeitsmappe speichern“ erzeugt eine neue Datei mit dem Zusatz `_Lernstand`.

## Technische Hinweise
- Die App bearbeitet die XML-Daten des ausgewählten Tabellenblatts direkt im ZIP-Container der Arbeitsmappe. Andere Bestandteile der Arbeitsmappe, einschließlich `vbaProject.bin`, Zeichnungen und Makrodateien, werden nicht neu aufgebaut und bleiben im Paket enthalten.
- Makros werden im Browser weder ausgeführt noch verändert.
- Die App verwendet JSZip 3.10.1 vom jsDelivr-CDN; nach dem ersten erfolgreichen Laden wird die Bibliothek vom Service Worker zwischengespeichert.
- Bewertungsannahme in dieser ersten Fassung: Richtig = Können +1, Falsch = Können -1; Merken = Können 0. Bei Richtig/Falsch wird außerdem das Datum in Spalte H aktualisiert. Spalte I („Letzte“) bleibt unverändert. Diese Regel kann an die ursprüngliche VBA-Logik angepasst werden, sobald deren genaue Punktelogik vorliegt.
