# WERKHAUS Word & Bild

Office-Add-in für Microsoft Word zur Bildverwaltung, Beschriftung und Bilddokumentation.

Die Taskpane-Oberfläche nutzt ein kompaktes Layout für Word auf macOS und Windows, mit Word-Blau für Hauptaktionen, WERKHAUS-Grün als Kennfarbe sowie Hell- und Dunkelmodus.

## Zweck der Projektdatei

Die Datei `werkhaus_bilddaten.json` ist die zentrale Projektdatenbank pro Bildordner.
Sie speichert den aktuellen Projektstand und wird beim Arbeiten mit einem Bildordner
automatisch mitgeführt, wenn ein schreibbarer Ordnerhandle verfügbar ist.

## Verhalten beim Laden eines Bildordners

- Die Bilddokumentation speichert `werkhaus_bilddokumentation3.json`. Diese Datei wird beim Öffnen des Bildordners ebenfalls erkannt und als Quelle für Reihenfolge, explizite Bildnummern, Auswahl und Beschriftungen übernommen.
- Eine vorhandene `werkhaus_bilddaten.json` des Word-Tools hat Vorrang, damit spätere Änderungen in Word erhalten bleiben. Im Bereich „Bilddaten“ öffnet „Laden“ eine JSON-Datei der Bilddokumentation oder des Word-Tools gezielt erneut.
- Das Word-Tool speichert seinen Stand weiterhin als eigene `werkhaus_bilddaten.json`; die Quelldatei der Bilddokumentation wird dabei nicht überschrieben.
- Wenn im Ordner eine `werkhaus_bilddaten.json` vorhanden ist, wird sie automatisch erkannt und geladen.
- Die Bilder aus dem Ordner werden mit den Daten aus der Projektdatei zusammengeführt.
- Reihenfolge, Captions, Auswahl, Sichtbarkeit, Positionen, Bildnummern, Analyseprofile und Analyseergebnisse werden übernommen.
- Unbekannte Zusatzfelder bleiben im Projekt nach Möglichkeit erhalten.
- Wenn keine Projektdatei vorhanden ist, wird intern sofort eine neue Projektstruktur vorbereitet.

## Legacy-Unterstützung

- Alte Projektdateien `bilddaten.json` werden weiterhin erkannt.
- Legacy-Daten werden in das neue Projektformat übernommen.
- Der Benutzer erhält einen Hinweis, wenn eine Legacy-Datei geladen wurde.

## Roundtrip-Verhalten

Beim Export und erneuten Laden bleiben erhalten:

- Captions
- Reihenfolge
- Auswahl
- Sichtbarkeit
- Analyseprofile
- Analyseergebnisse
- unbekannte Felder, soweit technisch sinnvoll

Wichtige Regel:

- `images[].caption` ist die finale, verwendete Beschriftung.
- `analysis.*.result.suggested_caption` ist nur ein KI-Vorschlag.
- Benutzerbeschriftungen werden nicht ungefragt durch KI-Vorschläge überschrieben.

## Auto-Save und Fallback

Wenn der Ordner über einen schreibbaren Handle verfügbar ist:

- Änderungen werden mit kurzer Verzögerung automatisch gespeichert.
- Es wird `werkhaus_bilddaten.json` direkt im Ordner aktualisiert.

Wenn kein direkter Schreibzugriff verfügbar ist:

- Der Projektzustand bleibt intern aktuell.
- Der Speichern-Button exportiert die aktuelle Projekt-JSON als Fallback.
- Der Status weist auf den nötigen Export hin.

Wichtige Einschränkung:

- Auto-Save wurde in der Entwicklung vorbereitet und lokal geprüft.
- Ein vollständiger Live-End-to-End-Test im echten Word-/Office-Host sollte zusätzlich manuell geprüft werden.

## Bekannte Risiken

- Schreibbarkeit hängt vom jeweiligen Office-/Browser-Host ab.
- Absolute Pfade sind nur lokal aussagekräftig.
- Auto-Save sollte im echten Host einmal manuell geprüft werden.
- Fehlende Bilder werden gemeldet, aber nicht gelöscht.
- Die Word-Ausgabe bleibt von der Projektdatei-Logik getrennt.

## Wichtige Befehle

```bash
npm install
npm run dev-server
npm run start
npm run build
npm run validate:dev
npm run validate:prod
npm run check:manifests
npm run version:next
npm run lint
```

## Versionierung

Die sichtbare Versionsnummer besteht aus dem zweistelligen Jahr und einer über Jahre fortlaufenden Nummer, z. B. 26.14, 26.15 und 27.16. Für Office-Manifeste und Paketdateien wird dieselbe Version vierteilig abgebildet, z. B. 26.0.0.15. Bei jeder freigegebenen Änderung `npm run version:next` **einmal** ausführen. Der Befehl aktualisiert das Jahr und erhöht die vierte Versionsstelle um eins und aktualisiert `package.json`, `package-lock.json`, beide Manifeste, die Versionsanzeige auf der Supportseite sowie die Versionskennung in der Projektdatei. `npm run check:manifests` prüft, ob alle Angaben übereinstimmen; die Azure-Build-Pipeline führt diese Prüfung ebenfalls aus. Ein normaler lokaler Start oder Build erhöht die Version nicht.

## Lokal ansehen

Empfohlen: `bash ./Word-Bild-Lokal.command` in diesem NAS-Projektordner ausführen. Das Skript klont den Quellstand aus dem Git-Repository auf den Mac nach `~/WERKHAUS-Entwicklung/WH-Word-Bild-Tool`, installiert dort bei Bedarf die Pakete und startet Word sowie den lokalen Browser. Spätere Starts holen neue Änderungen vom NAS.

Alternativ direkt im lokalen Projektordner starten:

```bash
npm run start:local
```

Die Oberfläche ist dann unter `https://localhost:3001/taskpane.html` zu sehen. Das Einfügen von Bildern benötigt Word. Beim ersten Start gegebenenfalls das lokale Entwicklerzertifikat bestätigen. Zum Beenden `npm run stop:local` verwenden.

`npm run dev-server` startet nur den Browser-Server ohne Word. Das Startskript benötigt Git, Node.js und npm auf dem Mac.

## Git auf dem Synology NAS

Der Quellcode liegt in einem Git-Repository im Projektordner. Die Gegenstelle `nas` verweist auf `../Git-Repositories/WH-Word-Bild-Tool.git` auf derselben NAS-Freigabe. `node_modules/` und `dist/` sind ausgeschlossen. Für neue Änderungen: im Projektordner `git add`, `git commit` und `git push nas main` ausführen. Das lokale Startskript holt anschließend die Änderungen in seine Mac-Kopie.

## Struktur

- `src/` ist die Quelle.
- `assets/` enthält die eingebundenen Icons und Logos.
- `manifest.dev.xml` ist das lokale Manifest.
- `manifest.xml` ist das Produktionsmanifest.
- `dist/` ist nur Build-Output und wird bei Bedarf neu erzeugt.

## Deployment

- Lokale Entwicklung nutzt `https://localhost:3001`.
- Produktion nutzt `https://tool2.wh-sv.de`.
- GitHub Actions baut die App und deployt den erzeugten `dist/`-Ordner.
- `dist/manifest.xml` ist die veröffentlichte Manifest-Datei.

## Nächste Empfehlung

1. Zuerst den Live-Test im echten Word-/Office-Host mit echtem Ordnerhandle durchführen.
2. Danach gegebenenfalls kleine UI-/Status-Feinschliffe ergänzen.
3. Danach erst Release-Vorbereitung, Azure-Veröffentlichung und Admin-Center-Umstellung angehen.
