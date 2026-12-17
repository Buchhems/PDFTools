# 🛠️ PDF-Tools

Ein kleines Windows-Programm, das **Word-Dokumente in PDF umwandelt** und **bestehende PDF nachbearbeitet**: Metadaten entfernen, in PDF/A umwandeln (Blista) und mit einem Wasserzeichen versehen. Viele Dateien auf einmal, mit wenigen Klicks.

<img width="420" height="629" alt="Screenshot 2026-12-10 142421" src="https://github.com/user-attachments/assets/0c8e953b-99b6-400a-a5f0-e8358b5eccee" />

---

## ⬇️ Download und Start

1. Unter **[Releases](https://github.com/Buchhems/PDFTools/releases/latest)** die Datei **`PDF-Tools.exe`** herunterladen.
2. Doppelklick, fertig. Eine Installation ist nicht nötig.

**Windows warnt beim ersten Start?** Die EXE ist nicht digital signiert, deshalb zeigt Windows SmartScreen eventuell „Der Computer wurde durch Windows geschützt“. Auf **„Weitere Informationen“ → „Trotzdem ausführen“** klicken. Das ist nur beim ersten Mal nötig.

**Das wird gebraucht:**
- Windows mit installiertem **Microsoft Word** (Desktop-Version), um PDF aus Word zu erzeugen
- **[Ghostscript](https://ghostscript.com/releases/)** nur für den Blista-Modus (PDF/A). Alle anderen Funktionen laufen ohne.

Unter **Hilfe → Über PDF-Tools** zeigt ein Systemstatus, ob Word und Ghostscript gefunden wurden.

---

## ✨ Was kann das Programm?

**PDF aus Word erzeugen**
- Erzeugt vorlagengetreue PDF direkt mit Word, barrierearm (mit Tags), im Archivformat PDF/A und mit Lesezeichen aus den Überschriften.
- Entfernt auf Wunsch vorher Kommentare und nimmt nachverfolgte Änderungen an. Ist das ausgeschaltet und ein Dokument enthält Kommentare, fragt das Programm nach, damit nichts versehentlich im PDF landet.
- Legt fest, welcher Autor im PDF steht: aus Word übernehmen, entfernen oder einen festen Namen eintragen. Beim Entfernen oder Festlegen werden außerdem Titel, Thema, Stichwörter, Anwendung und PDF-Produzent aus dem PDF gelöscht.
- Das Word-Dokument selbst bleibt unverändert.

**PDF bearbeiten**
- **Metadaten entfernen:** löscht Autor, verwendete Software, Datumsangaben und weitere versteckte Angaben. Lesezeichen, Links und Barrierefreiheit bleiben erhalten.
- **Blista (PDF/A-1b):** sorgt für das Archivformat PDF/A, ohne die Barrierefreiheit zu opfern. Dateien, die schon PDF/A sind (z. B. aus „PDF aus Word erzeugen“), werden unverändert übernommen. Dateien mit Tags, aber ohne PDF/A, werden übersprungen, weil Ghostscript die Tags entfernen würde. Nur Dateien ohne Tags werden mit Ghostscript umgewandelt; das Ergebnis wird geprüft, klappt es nicht, bleibt das Original unverändert.
- **Wasserzeichen:** setzt einen frei wählbaren Text hellgrau und schräg hinter den Seiteninhalt, z. B. „PRÜFLESUNG HMKB“. Funktioniert auch beim Erzeugen aus Word.

---

## 🧑‍🏫 So geht's

1. **Dateien hinzufügen:** Word- oder PDF-Dateien, auch ganze Ordner, ins Fenster ziehen. Alternativ in die leere Liste klicken oder **„Dateien …“** bzw. **„Ordner …“** verwenden.
2. **Reiter wählen:** **„PDF aus Word erzeugen“** oder **„PDF bearbeiten“**. Verarbeitet werden nur die Dateien, die zum Reiter passen; die anderen erscheinen grau.
3. **Ausgabe prüfen:** Wasserzeichen, Speicherort und Namenszusatz. Die Vorschau zeigt, wie die neue Datei heißen wird.
4. **Start-Button klicken.** Der Status steht bei jeder Datei in der Liste, am Ende erscheint ein Protokoll.

**Noch schneller:** Unter **Extras → Im Explorer unter „Senden an“ anzeigen** einen Eintrag einrichten. Danach im Explorer Dateien markieren, Rechtsklick → **Senden an → PDF-Tools**. Unter Windows 11 steht „Senden an“ unter „Weitere Optionen anzeigen“. Dateien lassen sich auch direkt auf die `PDF-Tools.exe` ziehen.

### Einstellungen unter „Ausgabe“

| Einstellung       | Möglichkeiten                                                                 |
|-------------------|-------------------------------------------------------------------------------|
| **Wasserzeichen** | aus (Standard) oder frei wählbarer Text                                       |
| **Speichern**     | im Ordner der Originaldatei (Standard), in einem Unterordner (z. B. `PDF`) oder in einem anderen Ordner |
| **Namenszusatz**  | wird an den Dateinamen angehängt. Standard: `_{Datum}_anHMKB` → `Bericht_261214_anHMKB.pdf`. `{Datum}` wird durch das heutige Datum (JJMMTT) ersetzt. Leer = gleicher Name |

Alle Einstellungen werden beim Beenden gespeichert und beim nächsten Start wiederhergestellt.

### Praktische Kleinigkeiten

- **Doppelklick** auf eine Datei zeigt Ziel, Status und gegebenenfalls die Fehlermeldung.
- **Rechtsklick** auf eine Datei: Original, Ergebnis oder Ordner öffnen, Datei aus der Liste entfernen, erfolgreiche Dateien entfernen.
- **Tastenkürzel:** Strg+O Dateien, Strg+Umschalt+O Ordner, Strg+Enter Start, Entf entfernen, F1 Info.
- Das **Protokoll** lässt sich kopieren oder als Textdatei speichern.

### Updates

Beim Start schaut das Programm (höchstens einmal am Tag) auf GitHub nach einer neuen Version. Gibt es eine, fragt es nach: **Jetzt aktualisieren**, **Später** oder **Diese Version überspringen**. Nach dem Download fragt es noch einmal, ob die neue Version die alte **ersetzen** soll (das Programm startet dann neu) oder ob **beide behalten** werden sollen (die neue liegt dann als z. B. `PDF-Tools_v3.4.exe` daneben). Ohne Internet passiert einfach nichts.

Von Hand: **Hilfe → Nach Updates suchen …**. Abschalten: **Extras → Beim Start nach Updates suchen**.

---

## ⚠️ Gut zu wissen

- ❗ **Word muss beim Erzeugen geschlossen sein.** Ist Word geöffnet, fragt das Programm nach. Word wird nur beendet, wenn Sie das ausdrücklich bestätigen; ungespeicherte Dokumente vorher sichern.
- 🛡️ **Originale sind sicher:** Jede Datei wird erst vollständig erzeugt und ersetzt dann gegebenenfalls das Ziel. Bei einem Fehler bleibt alles, wie es war.
- 📝 **Überschreiben:** Im Reiter „PDF bearbeiten“ wird das Original nur ersetzt, wenn der Namenszusatz leer ist und im Ordner der Originaldatei gespeichert wird. Vor dem Überschreiben vorhandener Dateien fragt das Programm nach.
- ♿ **Barrierefreiheit:** Für Word-Dokumente ist „PDF aus Word erzeugen“ besser als der Blista-Modus, denn Word erzeugt bereits PDF/A mit Tags. Der Blista-Modus wandelt deshalb getaggte PDF nie mit Ghostscript um, sondern übernimmt sie (wenn schon PDF/A) oder überspringt sie. Prüfen lässt sich PDF/A z. B. mit [veraPDF](https://verapdf.org/).
- 🗂️ **Ordner mit Unterordnern:** Der eingestellte Zielunterordner und bereits erzeugte Dateien (mit Namenszusatz) werden ausgelassen, damit nichts doppelt verarbeitet wird.
- 🔐 Passwortgeschützte PDF werden nicht verändert.
- Benutzung auf eigene Gefahr. Keine Haftung für Datenverlust oder fehlerhafte Konvertierungen.

---

## 👩‍💻 Für Entwickler

**Aus dem Quellcode starten** (Python 3.9 oder neuer):

```bash
pip install -r requirements.txt
python PDFTools.py
```

Benötigt werden `comtypes`, `psutil`, `pypdf` und `fonttools` (für das Wasserzeichen). Optional: `pillow` (verkleinert ein breiteres Logo sauber) und `tkinterdnd2` (Reserve, falls Drag & Drop über Windows nicht eingerichtet werden kann).

**EXE bauen:**
- *Automatisch:* Bei jedem Push auf `main` baut GitHub Actions die EXE (*Actions → Lauf → Artifacts*). Ein Tag wie `v3.3` erzeugt zusätzlich ein Release mit der EXE:
  ```bash
  git tag v3.3
  git push origin v3.3
  ```
  Vorher `VERSION` in `pdftools_core.py` auf dieselbe Nummer setzen: Die Update-Funktion vergleicht diese Nummer mit dem neuesten Release-Tag und lädt die EXE aus dem Release.
- *Lokal:* `pip install pyinstaller` und `pyinstaller PDF-Tools.spec`. Die EXE liegt danach unter `dist\PDF-Tools.exe`.

| Datei                              | Zweck                                                        |
|------------------------------------|--------------------------------------------------------------|
| `PDFTools.py`                      | Oberfläche (Tkinter)                                         |
| `pdftools_core.py`                 | Verarbeitung: Word-Export, Metadaten, PDF/A, Wasserzeichen   |
| `updater.py`                       | Update über GitHub-Releases                                  |
| `PDF-Tools.spec`                   | Build-Konfiguration für PyInstaller                          |
| `.github/workflows/build-exe.yml`  | Automatischer EXE-Bau auf GitHub                             |
| `PDFTools.ico`, `hla.png`          | Icon und Logo                                                |

Einstellungen liegen unter `%APPDATA%\PDF-Tools\settings.json`.

---

Lizenz: GNU GPL v3 · Icon by Some icon firm ([icon-icons.com](https://icon-icons.com/de/pack/Online-Learning/3480))
