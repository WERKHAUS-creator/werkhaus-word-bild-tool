# WERKHAUS Word & Bild

- Bei jeder nutzerseitig sichtbaren Änderung vor dem Commit genau einmal `npm run version:next` ausführen.
- `npm run check:manifests` muss danach erfolgreich sein. Die Version in Paket, Sperrdatei, beiden Manifesten, Aufgabenbereich, Supportseite und Projektdatei bleibt identisch.
- Das Git-Repository `nas` ist die Sicherung auf der Synology-Freigabe. Den Stand nach dem Commit dorthin übertragen.
- `node_modules/` und `dist/` gehören nicht ins Repository. Der lokale Mac-Start erfolgt über `Word-Bild-Lokal.command`.
