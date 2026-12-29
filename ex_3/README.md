# Spanisch-Lerntrainer PWA – überarbeitete Version

## Bereits enthaltene Änderungen
- Überflüssige Überschriften vor dem deutschen Satz und der spanischen Lösung entfernt.
- Deutscher Satz etwas kleiner; spanische Lösung gleich groß und blau.
- Tabellenblattauswahl nutzt die vollständige Liste aus der Arbeitsmappe und bleibt auf kleinen Bildschirmen breit bedienbar.
- Reihenfolge-Auswahl entfernt; Fragen werden immer nach dem niedrigsten Können-Wert sortiert.
- Schieberegler zum direkten Anspringen einer Frage. Die zuletzt verwendete Position wird im jeweiligen Browser pro Datei und Tabellenblatt gespeichert.
- Manuelles Öffnen und Herunterladen einer Excel-Datei bleibt erhalten.
- Vorbereitet: automatische Cloud-Synchronisierung über einen Cloudflare Worker und GitHub Contents API.

## Lokal / ohne Cloud-Synchronisierung
1. Den Inhalt dieses Ordners in den Ordner des Satztrainers im GitHub-Repository hochladen.
2. Änderungen committen.
3. GitHub-Pages-Seite öffnen.
4. `.xlsm` oder `.xlsx` vom Gerät auswählen.
5. Nach dem Üben „Excel-Datei herunterladen“ verwenden.

## Cloud-Synchronisierung einrichten (kostenloser Workers-Free-Tarif)
Die Cloud-Synchronisierung ist vorbereitet, wird aber erst aktiv, wenn `config.js` und der Cloudflare Worker eingerichtet sind.

### 1. GitHub-Datei bereitstellen
Lege die zentrale Arbeitsmappe (z. B. `Vokabeln_üben.xlsm`) im Repository ab. Notiere:
- GitHub-Benutzer/Organisation (`OWNER`)
- Repository-Name (`REPO`)
- Pfad der Datei im Repository (`FILE_PATH`, z. B. `trainer/Vokabeln_üben.xlsm`)
- Branch (meist `main`)
- GitHub-Pages-Ursprung (z. B. `https://BENUTZER.github.io`)

### 2. Cloudflare Worker anlegen
1. Kostenloses Konto bei Cloudflare erstellen und im Dashboard anmelden.
2. Unter **Workers & Pages** einen Worker erstellen.
3. Den Inhalt von `worker.js` als Worker-Code einsetzen und deployen.
4. Unter **Settings → Variables and Secrets** folgende Werte setzen:
   - Secret `GITHUB_TOKEN`: Fine-grained Personal Access Token für genau dieses Repository, mit **Contents: Read and write**.
   - Secret `APP_PASSWORD`: ein eigenes langes Passwort, das du nur für den Satztrainer verwendest.
   - Variable `OWNER`: GitHub-Benutzer/Organisation.
   - Variable `REPO`: Repository-Name.
   - Variable `FILE_PATH`: Pfad der Excel-Datei im Repository.
   - Variable `BRANCH`: z. B. `main`.
   - Variable `ALLOWED_ORIGIN`: exakter Ursprung der GitHub-Pages-Seite, ohne abschließenden Schrägstrich.
5. Worker erneut deployen. Die Worker-Adresse sieht ungefähr so aus: `https://NAME.DEIN-KONTO.workers.dev`.

### 3. PWA konfigurieren
In `config.js` die Worker-Adresse eintragen:

```js
window.TRAINER_CONFIG = {
  WORKER_URL: 'https://DEIN-WORKER.DEIN-KONTO.workers.dev',
  REMOTE_FILE_NAME: 'Vokabeln_üben.xlsm',
  AUTO_SAVE_MINUTES: 3
};
```

Danach `config.js` zusammen mit den anderen Dateien zu GitHub hochladen und committen. Das Synchronisations-Passwort wird anschließend in der App eingegeben. Es wird lokal im Browser gespeichert. Der GitHub-Token steht ausschließlich als Secret im Worker und niemals im Webseiten-Code.

## Verhalten bei mehreren Geräten
- Jedes Gerät lädt die zentrale Arbeitsmappe über den Worker.
- Änderungen werden alle drei Minuten gespeichert; „Jetzt in GitHub speichern“ speichert sofort.
- GitHub prüft die Dateiversion. Wenn zwischenzeitlich ein anderes Gerät gespeichert hat, wird ein veralteter Stand nicht still überschrieben. In diesem Fall muss die aktuelle Datei neu geladen werden.
- Die zuletzt benutzte Frageposition wird lokal je Browser, Datei und Tabellenblatt gespeichert; die Lernpunkte selbst stehen in der Excel-Datei und werden geräteübergreifend synchronisiert.

## Makros und Excel-Datei
Die App führt keine VBA-Makros aus. Sie ändert nur die XML-Daten des betreffenden Tabellenblatts im ZIP-Container der Arbeitsmappe. Andere Bestandteile, einschließlich `vbaProject.bin`, werden nicht neu aufgebaut und bleiben im Paket enthalten. Nach dem Speichern wird bei einer `.xlsm`-Datei weiterhin die Endung `.xlsm` verwendet.

## Kosten
Die Einrichtung ist auf den Cloudflare Workers Free-Tarif ausgelegt. Laut Cloudflare sind dort 100.000 Worker-Anfragen pro Tag enthalten. Keinen kostenpflichtigen Tarif aktivieren. Wenn Cloudflare eine Tarifumstellung anbietet, beim kostenlosen Tarif bleiben.

## Bewertungslogik
Die bisherige vorläufige Annahme bleibt: Richtig = Können +1, Falsch = Können -1; Merken = Können 0. Bei Richtig/Falsch und Merken wird das Datum in Spalte H aktualisiert. Spalte I („Letzte“) bleibt unverändert. Diese Regeln können später an die tatsächliche VBA-Logik angepasst werden.
