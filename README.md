# Ordner-Organigramm

Macht aus einer Ordnerstruktur eine Übersicht zum Verschicken: als PDF, als HTML-Datei und als Text. Dazu entsteht eine Tabelle für Excel und für Word, zum Austeilen oder Weiterbearbeiten. Gezeigt werden nur Ordner, keine Dateien. Der dargestellte Ordner wird nur gelesen und nicht verändert.

Damit auch große Strukturen lesbar bleiben:

- Ordner mit vielen Unterordnern werden gekürzt („+ 72 weitere“). In der HTML-Datei lässt sich der Rest aufklappen.
- Immer gleich aufgebaute Ordner werden zusammengefasst. Statt 25-mal dieselben Unterordner steht dort ein Buchstabe, der Aufbau einmal darunter.
- Große Hauptordner werden breiter und nutzen mehrere Spalten.
- Das PDF wird wenn möglich auf eine Seite eingepasst.

## Download

Auf der [aktuellen GitHub-Release-Seite](https://github.com/kobi-tools/organigramm_python/releases/latest) die Datei mit der Endung `-Setup.exe` herunterladen und öffnen. Der Assistent installiert das Programm für dein Windows-Konto unter `%LOCALAPPDATA%\Programs\Ordner-Organigramm`. Die Installation braucht keine Administratorrechte und kein Python. Danach findest du **Ordner-Organigramm** im Startmenü.

Das PDF wird über Microsoft Edge oder Google Chrome erzeugt. Ohne einen der beiden Browser bleiben die HTML- und die Textdatei.

Der Installer ist unsigniert. Windows SmartScreen kann deshalb einen Hinweis anzeigen.

## Benutzung

Im Fenster Ordner und Tiefe wählen und auf **Erstellen** klicken. Die Ergebnisse landen auf dem Desktop, außer es wird etwas anderes gewählt.

Ohne Fenster, zum Beispiel als geplante Aufgabe:

```bat
Organigramm.exe --ohne-fenster "D:\Ordner" --ausgabe "D:\Zielordner" --tiefe 4
```

Exit-Code: `0` = alles erstellt, `1` = Ordner oder Ziel nicht nutzbar, `2` = falsche Option, `3` = ohne PDF.

### Tabelle für Excel und Word

Neben dem Organigramm speichert **Erstellen** die Ordner als Tabelle: eine `.xlsx` für Excel und eine `.docx` für Word. Wie tief die Tabelle geht, bestimmt das Feld **Tiefe**. Mit einer Ebene ist es eine einfache Liste der Hauptordner, ab zwei Ebenen bekommt jede Ebene eine eigene Spalte. Anders als das PDF kürzt die Tabelle nichts und fasst nichts zusammen, sie listet jeden Ordner bis zur gewählten Tiefe auf.

- **Word** ist zum Austeilen gedacht. Ein Ordner mit mehreren Unterordnern steht einmal in einer verbundenen Zelle, die Kopfzeile wiederholt sich auf jeder Seite, und kleine Gruppen von Unterordnern bleiben auf einer Seite zusammen.
- **Excel** sieht gedruckt genauso aus, enthält aber in jeder Zeile den ganzen Pfad. Wiederholte Namen sind nur ausgeblendet. So funktionieren Filtern und Sortieren, und eigene Spalten lassen sich ergänzen.

Mit dem Haken **Leere Spalte zum Eintragen** bekommt die Tabelle rechts eine leere Spalte, zum Beispiel damit sich Mitarbeiter je Ordner als zuständig eintragen. Die Überschrift ist frei wählbar, vorgeschlagen wird „Zuständig“. Mehrere Spalten trennst du mit Semikolon, etwa `Zuständig; Vertretung`. Die Zeilen sind dann etwas höher, damit auf dem Ausdruck Platz für Handschrift bleibt. Auf der Kommandozeile heißt die Option `--eigene-spalte "Zuständig"`.

Schmale Tabellen stehen im Hochformat, breite im Querformat. Die Haken **Excel** und **Word** im Fenster schalten die Tabellen einzeln ab, auf der Kommandozeile `--kein-excel` und `--kein-word`. Nach dem Erstellen öffnet **Ergebnis öffnen** jede der erstellten Dateien.

### Ordnerstruktur im Web veröffentlichen

Wähle **Ordner** und **Tiefe** wie gewohnt. Öffne **Web veröffentlichen …** und gib die HTTPS-Adresse der Ablage und den Veröffentlichungsschlüssel ein. Die Adresse kann einen Port und einen Pfad wie `/ablage/` enthalten. Nach erfolgreichem Upload öffnet sich die Website. Das Programm merkt sich die Adresse. Mit **Schlüssel auf diesem Rechner merken** speichert es auch den Schlüssel pro Serveradresse in der Windows-Anmeldeinformationsverwaltung. Entferne den Haken und veröffentliche einmal erfolgreich, um den gespeicherten Schlüssel für diese Adresse zu löschen.

Die Webablage muss Veröffentlichungen unterstützen. Adresse und Schlüssel bekommst du von der Person, die sie betreibt. **Erstellen** speichert weiterhin die Dateien auf dem Rechner.

Das Programm liest 16 Ordner gleichzeitig. Auf Netzlaufwerken mit vielen tausend Ordnern geht das um ein Vielfaches schneller als Ordner für Ordner. Die Statuszeile zählt die bereits gelesenen Ordner mit. Ab dem zweiten Mal kennt das Programm die Ordnerzahl vom letzten Lauf und zeigt einen Fortschrittsbalken mit geschätzter Restzeit, etwa „12.500 von ca. 31.000 Ordnern · noch ca. 2 Min.“. Das gilt für **Erstellen** und **Web veröffentlichen**. Mit **Abbrechen** endet das Einlesen sofort, es wird dann nichts erstellt oder veröffentlicht.

#### Ablageregeln aus anderen Quellen

Die Webablage speichert Regeln pro Quellordner. `W:\Ablage` und `Z:\Ablage` sind deshalb zwei Quellen, auch wenn sie gleich aufgebaut sind. Nach dem Upload prüft die Ablage, ob es in einer anderen Quelle Regeln für Ordner mit demselben relativen Pfad gibt. Sie erkennt auch einzeln veröffentlichte Unterordner: Hast du unter `Z:\Ablage` Regeln für `Verträge` eingetragen und veröffentlichst später nur `Z:\Ablage\Verträge`, bietet sie genau diese Regeln an. Das gilt in beide Richtungen und über Laufwerke hinweg. Was dann passiert, legst du im Dialog **Web veröffentlichen** fest:

- **Immer fragen**: Ein Dialog zeigt die passenden Quellen mit dem Anteil passender Regeln. Eine Liste darunter nennt, welcher Ordner welche Regel bekäme. Du kannst **einmalig kopieren**, **dauerhaft verknüpfen** oder nichts übernehmen.
- **Automatisch übernehmen, wenn eindeutig**: Kopiert ohne Rückfrage, wenn eine Quelle zu mindestens 95 % passt und keine andere zu 50 % oder mehr. Sonst fragt das Programm.
- **Nicht anbieten**: Es kommt keine Frage.

Eine Kopie füllt nur Ordner ohne Regel. Vorhandene Regeln werden nicht überschrieben, und nichts wird gelöscht. Jede Übernahme steht im Versionsverlauf der Webansicht und lässt sich dort unter **Quellen** rückgängig machen. Mit **Für diesen Ordner merken und nicht mehr fragen** gilt deine Antwort beim nächsten Upload desselben Ordners. Kommen in der gemerkten Quelle neue Regeln für leere Ordner hinzu, übernimmt das Programm sie dann ohne Rückfrage. **Gemerkte Antworten vergessen** setzt das zurück.

## Aus dem Quelltext starten

Es werden keine Zusatzpakete gebraucht. Entwickelt und getestet mit Python 3.14.

```bat
py organigramm_gui.py
py ordner_organigramm_v2.py "D:\Ordner" --tiefe 3
py ordner_organigramm_v2.py -h
```

## Windows-Installer bauen und veröffentlichen

Der Workflow **Windows-Installer bauen** läuft unter [Actions](https://github.com/kobi-tools/organigramm_python/actions/workflows/windows-release.yml) über **Run workflow**. Er baut das Programm und den Installer, installiert ihn testweise, prüft einen Export mit HTML, Excel und Word und deinstalliert wieder.

- **Testbau**: Wähle unter **Use workflow from** den Branch und lass das Feld **tag** leer. Der Installer liegt nach dem Lauf unten auf der Seite des Laufs unter **Artifacts**. Er heißt zum Beispiel `Ordner-Organigramm-1.3.0-Test-regeluebernahme-3af4990-Setup.exe` und bleibt 14 Tage abrufbar. Es entsteht kein Release.
- **Release**: Erhöhe zuerst die Version in `version_info.txt` und bringe die Änderung nach `main`. Starte den Workflow auf `main` und trage die Version als Tag ein, zum Beispiel `v1.3.0`. Fehlt der Tag, legt der Workflow ihn an, sofern `version_info.txt` dieselbe Version enthält. Danach hängt er den Installer an das neue Release.

Ein mit `git push origin v1.3.0` hochgeladener Tag startet das Release weiterhin auch ohne Klick.

Lokal geht es ohne GitHub so:

1. Mit Python 3.14 für Windows x64 im Repository `bauen.bat` ausführen. PyInstaller erzeugt den Programmordner `dist\Ordner-Organigramm`.
2. In [Inno Setup 6.6 oder neuer](https://jrsoftware.org/inno-setup/downloads) die Datei `installer\Ordner-Organigramm.iss` öffnen und **Build → Compile** wählen. Das Setup landet in `dist\` und übernimmt die Versionsnummer aus dem Programm.

## Lizenz

[MIT](LICENSE)
