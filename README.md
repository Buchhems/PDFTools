# PDF-Tools

PDF-Tools ist ein Windows-Programm zur Stapelverarbeitung von Dokumenten. Es wandelt Word-Dokumente in PDF um und bearbeitet vorhandene PDF-Dateien nach: Metadaten entfernen, in PDF/A-1b umwandeln (Blista-Modus) und mit einem Wasserzeichen versehen.

<img width="420" height="629" alt="Programmfenster von PDF-Tools" src="https://github.com/user-attachments/assets/0c8e953b-99b6-400a-a5f0-e8358b5eccee" />

## Installation

Die aktuelle Version steht unter [Releases](https://github.com/Buchhems/PDFTools/releases/latest) als `PDF-Tools.exe` bereit. Das Programm wird nicht installiert, sondern direkt gestartet.

Die EXE ist nicht digital signiert. Windows SmartScreen kann deshalb beim ersten Start die Meldung „Der Computer wurde durch Windows geschützt“ anzeigen. Der Start ist dann über „Weitere Informationen“ und „Trotzdem ausführen“ möglich.

### Voraussetzungen

- Windows mit Microsoft Word (Desktop-Version) für die Umwandlung von Word-Dokumenten
- [Ghostscript](https://ghostscript.com/releases/) für den Blista-Modus (PDF/A). Die übrigen Funktionen benötigen Ghostscript nicht.

Unter Hilfe → Über PDF-Tools zeigt das Programm, ob Word und Ghostscript gefunden wurden.

## Funktionen

### PDF aus Word erzeugen

- Die PDF wird mit Word selbst erzeugt, entspricht also dem Layout des Dokuments. Sie enthält Tags für die Barrierefreiheit, entspricht PDF/A und hat Lesezeichen aus den Überschriften.
- Kommentare können vor der Umwandlung entfernt und nachverfolgte Änderungen angenommen werden. Ist diese Option ausgeschaltet und enthält ein Dokument Kommentare, fragt das Programm nach.
- Der Autor im PDF kann aus Word übernommen, entfernt oder fest vorgegeben werden. Beim Entfernen oder Vorgeben werden zusätzlich Titel, Thema, Stichwörter, Anwendung und PDF-Produzent gelöscht.
- Das Word-Dokument wird nicht verändert.

### PDF bearbeiten

- Metadaten entfernen: Autor, erzeugende Software, Datumsangaben und weitere verborgene Angaben werden gelöscht. Lesezeichen, Links und Tags bleiben erhalten.
- Blista (PDF/A-1b): Dateien, die bereits PDF/A sind, werden unverändert übernommen. Dateien mit Tags, aber ohne PDF/A, werden übersprungen, da Ghostscript die Tags entfernen würde. Nur Dateien ohne Tags werden mit Ghostscript umgewandelt. Das Ergebnis wird geprüft; schlägt die Prüfung fehl, bleibt das Original unverändert.
- Wasserzeichen: Ein frei wählbarer Text, etwa „PRÜFLESUNG HMKB“, wird hellgrau und schräg hinter den Seiteninhalt gesetzt. Das Wasserzeichen ist auch bei der Umwandlung aus Word verfügbar.

## Bedienung

1. Dateien hinzufügen: Word- oder PDF-Dateien oder ganze Ordner in das Fenster ziehen, in die leere Liste klicken oder die Schaltflächen „Dateien …“ und „Ordner …“ verwenden.
2. Reiter wählen: „PDF aus Word erzeugen“ oder „PDF bearbeiten“. Verarbeitet werden nur die zum Reiter passenden Dateien; die übrigen werden grau dargestellt.
3. Ausgabe prüfen: Wasserzeichen, Speicherort und Namenszusatz. Die Vorschau zeigt den Namen der neuen Datei.
4. Verarbeitung starten. Der Status jeder Datei steht in der Liste, am Ende erscheint ein Protokoll.

Dateien lassen sich auch direkt auf `PDF-Tools.exe` ziehen. Über Extras → Im Explorer unter „Senden an“ anzeigen wird ein Eintrag im Kontextmenü des Explorers eingerichtet (Rechtsklick → Senden an → PDF-Tools). Unter Windows 11 befindet sich „Senden an“ unter „Weitere Optionen anzeigen“.

### Ausgabe

| Einstellung   | Möglichkeiten |
|---------------|---------------|
| Wasserzeichen | aus (Standard) oder frei wählbarer Text |
| Speichern     | im Ordner der Originaldatei (Standard), in einem Unterordner (z. B. `PDF`) oder in einem anderen Ordner |
| Namenszusatz  | wird an den Dateinamen angehängt. Standard: `_{Datum}_anHMKB`, ergibt z. B. `Bericht_261214_anHMKB.pdf`. `{Datum}` wird durch das aktuelle Datum (JJMMTT) ersetzt. Ohne Zusatz bleibt der Dateiname gleich. |

Die Einstellungen werden beim Beenden gespeichert und beim nächsten Start wiederhergestellt.

### Weitere Bedienelemente

- Doppelklick auf eine Datei: Ziel, Status und gegebenenfalls Fehlermeldung anzeigen
- Rechtsklick auf eine Datei: Original, Ergebnis oder Ordner öffnen; Datei oder alle erfolgreich verarbeiteten Dateien aus der Liste entfernen
- Tastenkürzel: Strg+O Dateien, Strg+Umschalt+O Ordner, Strg+Enter Start, Entf Entfernen, F1 Info
- Das Protokoll kann kopiert oder als Textdatei gespeichert werden.

### Updates

Beim Start prüft das Programm höchstens einmal täglich, ob auf GitHub eine neuere Version vorliegt. In diesem Fall stehen „Jetzt aktualisieren“, „Später“ und „Diese Version überspringen“ zur Auswahl. Nach dem Download wird gefragt, ob die neue Version die bisherige ersetzen soll; das Programm startet dann neu. Alternativ werden beide Versionen behalten, die neue liegt dann als z. B. `PDF-Tools_v3.4.exe` daneben. Ohne Internetverbindung entfällt die Prüfung ohne Meldung.

Die Prüfung lässt sich über Hilfe → Nach Updates suchen von Hand starten und unter Extras → Beim Start nach Updates suchen abschalten.

## Hinweise

- Word muss während der Umwandlung geschlossen sein. Ist Word geöffnet, fragt das Programm nach und beendet Word nur nach ausdrücklicher Bestätigung. Ungespeicherte Dokumente sollten vorher gesichert werden.
- Jede Datei wird zunächst vollständig erzeugt und ersetzt erst dann gegebenenfalls das Ziel. Bei einem Fehler bleiben die vorhandenen Dateien unverändert.
- Im Reiter „PDF bearbeiten“ wird das Original nur ersetzt, wenn der Namenszusatz leer ist und im Ordner der Originaldatei gespeichert wird. Vor dem Überschreiben vorhandener Dateien fragt das Programm nach.
- Für Word-Dokumente ist „PDF aus Word erzeugen“ dem Blista-Modus vorzuziehen, da Word bereits PDF/A mit Tags erzeugt. PDF/A-Konformität lässt sich z. B. mit [veraPDF](https://verapdf.org/) prüfen.
- Beim Hinzufügen von Ordnern werden der eingestellte Zielunterordner und bereits erzeugte Dateien (mit Namenszusatz) ausgelassen.
- Passwortgeschützte PDF-Dateien werden nicht verändert.
- Die Nutzung erfolgt auf eigene Verantwortung. Für Datenverlust oder fehlerhafte Umwandlungen wird keine Haftung übernommen.

## Entwicklung

Start aus dem Quellcode (Python 3.9 oder neuer):

```bash
pip install -r requirements.txt
python PDFTools.py
```

Erforderlich sind `comtypes`, `psutil`, `pypdf` und `fonttools` (für das Wasserzeichen). Optional sind `pillow` (Skalierung des Logos) und `tkinterdnd2` (Ersatz, falls Drag & Drop über die Windows-Schnittstelle nicht verfügbar ist).

### EXE bauen

GitHub Actions baut die EXE bei jedem Push auf `main` und stellt sie unter Actions → Lauf → Artifacts bereit. Ein Tag der Form `v3.4` erzeugt zusätzlich ein Release mit der EXE:

```bash
git tag v3.4
git push origin v3.4
```

Vorher muss `VERSION` in `pdftools_core.py` auf dieselbe Nummer gesetzt werden. Die Update-Funktion vergleicht diese Nummer mit dem neuesten Release-Tag.

Lokal: `pip install pyinstaller`, danach `pyinstaller PDF-Tools.spec`. Die EXE liegt anschließend unter `dist\PDF-Tools.exe`.

### Dateien

| Datei                             | Zweck |
|-----------------------------------|-------|
| `PDFTools.py`                     | Oberfläche (Tkinter) |
| `pdftools_core.py`                | Verarbeitung: Word-Export, Metadaten, PDF/A, Wasserzeichen |
| `updater.py`                      | Update über GitHub-Releases |
| `PDF-Tools.spec`                  | Build-Konfiguration für PyInstaller |
| `.github/workflows/build-exe.yml` | Automatischer Build auf GitHub |
| `PDFTools.ico`, `hla.png`         | Icon und Logo |

Die Einstellungen liegen unter `%APPDATA%\PDF-Tools\settings.json`.

## Lizenz

GNU General Public License v3. Icon: [icon-icons.com](https://icon-icons.com/de/pack/Online-Learning/3480)
