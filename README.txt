# Hello World – erste PWA

## Was ist enthalten?
- `index.html`: Oberfläche und kleines JavaScript-Verhalten
- `manifest.webmanifest`: Name, Symbol und Installationsdarstellung
- `sw.js`: Service Worker für den Offline-Cache
- `icon-192.png` und `icon-512.png`: App-Symbole

## Wichtig: So wird daraus eine installierbare PWA
Eine PWA muss normalerweise über eine sichere HTTPS-Adresse ausgeliefert werden
(`localhost` ist die Ausnahme). Das bloße Öffnen von `index.html` als lokale
Datei reicht für die Installation als PWA nicht aus.

### Einfacher Testweg
1. Lade den entpackten Ordner auf einen HTTPS-Webhost hoch, z. B. GitHub Pages.
2. Öffne die dort angezeigte HTTPS-Adresse in Chrome auf dem Android-Gerät.
3. Öffne das Chrome-Menü (drei Punkte).
4. Wähle je nach Chrome-Version „App installieren“ oder „Zum Startbildschirm hinzufügen“.
5. Starte die App über das neue Symbol.

Nach dem ersten erfolgreichen Laden kann diese kleine App dank Service Worker
auch ohne Internetverbindung starten.

## Hinweis
Dies ist ein bewusst minimales Lernbeispiel. Es benötigt keine Serverlogik,
kein Java und keine zusätzlichen Bibliotheken.
