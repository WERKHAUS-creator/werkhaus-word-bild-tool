# Zusammenführung 1.0.0.14

Basis: NAS-Projekt 8127d614 vom 29.11.2026 (1.0.0.13). Übernahme: Unterschiede zwischen GitHub-main 44f5c3b1 und dem heutigen Arbeitsstand 5a846ff9 vom 23.12.2026.

Die Oberfläche der Basis bleibt erhalten; ein Versionsfuß wurde ergänzt. Übernommen wurden die heutige Projektdatei-Verarbeitung und Tests einschließlich Schema-5-Feldern, Schutz vor mehrdeutiger Bildzuordnung sowie Änderungen für Schreibberechtigung, verzögerte Speicherung, Ordnerwechsel und nicht lesbare Projektdateien. Der bestehende Dokumentationsimport der Basis bleibt erhalten und bewahrt zusätzliche Felder. Für die automatische Speicherung wird die separate Datei `werkhaus_bilddaten.json` verwendet; die gelesene Bilddokumentationsdatei wird nicht als Speicherziel gesetzt. Mehrdeutige Zuordnungen werden nicht anhand der Reihenfolge aufgelöst.

Prüfstand: Versions- und Manifeststrukturprüfung, Manifestvalidierung, Projekttests, TypeScript, Lint und Produktionsbuild bestanden. Die Schema-5-Prüfung nutzt ein Testbeispiel. Ein vollständiger End-to-End-Test in Word mit echtem Projektordner und tatsächlichen Bilddateien sowie ein Roundtrip mit dem Originalprogramm der Bilddokumentation sind noch offen. Das Ergebnis wurde nicht produktiv veröffentlicht.

Sicherungen: lokale Git-Klone `basis-v13` und `sicherung-heute` neben der Arbeitskopie unter `~/WERKHAUS-Tests/word-bild-zusammenfuehrung-20261223/`. Ausgangsstände: NAS 8127d614; heutiger Stand 5a846ff9.
