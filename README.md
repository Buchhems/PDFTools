# 🛠️ PDF-Tools – PDF aus Word erzeugen & PDF nachbearbeiten

**PDF-Tools** ist ein Windows-Tool zur automatisierten Erstellung von PDF-Dateien aus Word-Dokumenten (.docx) sowie zur Nachbearbeitung bestehender PDF: Metadaten entfernen, in PDF/A umwandeln (Blista) und Wasserzeichen setzen.

<img width="420" height="518" alt="grafik" src="https://github.com/user-attachments/assets/15a86204-c236-46f2-8f96-6c7020267e46" />

Icon by Some icon firm (https://icon-icons.com/de/pack/Online-Learning/3480)

---

## 🚀 Funktionen

**PDF aus Word erzeugen**
- 📄 Word läuft unsichtbar im Hintergrund und exportiert vorlagengetreu als getaggtes PDF/A mit Lesezeichen aus den Überschriften
- 🗑️ Optional: Kommentare löschen, Änderungen annehmen und Nachverfolgung beenden. Ist das aus, fragt das Tool bei Dokumenten mit Kommentaren nach (bereinigen, trotzdem exportieren oder überspringen)
- 👤 Autor im PDF aus Word übernehmen, entfernen oder festlegen. Der Titel bleibt erhalten, weil Screenreader ihn brauchen
- 🔒 Das Word-Dokument selbst wird nie verändert

**PDF bearbeiten**
- 🧹 *Metadaten entfernen:* Autor, Software, Datumsangaben und XMP-Metadaten. Lesezeichen, Links, Formulare und Tags bleiben erhalten
- ♿ *Blista (PDF/A-1b):* Umwandlung mit Ghostscript, das Ergebnis wird geprüft
- 💧 *Wasserzeichen* mit frei wählbarem Text (Standard: „PRÜFLESUNG HMKB“), auch beim Word-Export. Hellgrau, diagonal hinter dem Inhalt, PDF/A-tauglich und für Screenreader unsichtbar

**Allgemein**
- 🖱️ Dateien und Ordner per Drag & Drop, über „Senden an“ im Explorer oder durch Ziehen auf die EXE
- 📁 Speichern im Ordner der Originaldatei, in einem Unterordner oder in einem anderen Ordner
- 🏷️ Namenszusatz mit Datum, Standard `_{Datum}_anHMKB` → `Bericht_261214_anHMKB.pdf`
- 🛡️ Alle Dateien werden über eine temporäre Datei geschrieben: Originale bleiben bei Fehlern unverändert
- 📋 Status pro Datei und übersichtliches Protokoll zum Kopieren oder Speichern

---

## 🖥️ Benutzeroberfläche

| Element                    | Beschreibung                                                                 |
|----------------------------|------------------------------------------------------------------------------|
| **Dateien**                | Liste aller hinzugefügten Word- und PDF-Dateien mit Status; Rechtsklick für weitere Aktionen |
| **PDF aus Word erzeugen**  | Reiter für den Word-Export: Kommentare bereinigen, Autor im PDF             |
| **PDF bearbeiten**         | Reiter für PDF: Metadaten entfernen, Blista (PDF/A-1b) oder nur Wasserzeichen |
| **Ausgabe**                | Wasserzeichen, Speicherort und Namenszusatz (mit Vorschau)                  |
| **Start-Button**           | Verarbeitet die Dateien, die zum gewählten Reiter passen; während des Laufs „Abbrechen“ |

Tastenkürzel: Strg+O Dateien, Strg+Umschalt+O Ordner, Strg+Enter Start, Entf entfernen, F1 Info.

---

## 📦 Voraussetzungen

- Windows-PC mit installiertem **Microsoft Word** (für den Word-Export)
- [Ghostscript](https://ghostscript.com/releases/) (nur für den Blista-Modus; wird im `PATH` und unter `C:\Program Files\gs\` gesucht)
- Python 3.9+ mit den Modulen aus `requirements.txt`:
  - `comtypes`, `psutil`, `pypdf`, `fonttools` (Wasserzeichen), `pillow` (Logo)
  - optional `tkinterdnd2` (Reserve für Drag & Drop)

```bash
pip install -r requirements.txt
python PDFTools.py
```

## 📁 Dateistruktur

| Datei                              | Zweck                                                    |
|------------------------------------|----------------------------------------------------------|
| `PDFTools.py`                      | Oberfläche (Tkinter)                                     |
| `pdftools_core.py`                 | Verarbeitung: Word-Export, Metadaten, PDF/A, Wasserzeichen |
| `PDF-Tools.spec`                   | Build-Konfiguration für PyInstaller                      |
| `.github/workflows/build-exe.yml`  | Automatischer EXE-Bau auf GitHub                         |
| `PDFTools.ico`                     | Fenster-Icon                                             |
| `hla.png`                          | Logo im Kopf des Fensters                                |

---

## 🧑‍🏫 Anleitung

### 📄 PDF aus Word erzeugen

1. Word-Dateien ins Fenster ziehen oder über **„Dateien …“** hinzufügen.
2. Reiter **„PDF aus Word erzeugen“** wählen.
3. Optional: Kommentare bereinigen, Autor festlegen, Wasserzeichen einschalten.
4. Speicherort und Namenszusatz unter **„Ausgabe“** prüfen.
5. Auf den Start-Button klicken. Ist Word geöffnet, fragt das Tool nach.

### 🧹 PDF bearbeiten

1. PDF-Dateien hinzufügen und den Reiter **„PDF bearbeiten“** wählen.
2. Bearbeitung wählen: *Metadaten entfernen*, *Blista (PDF/A-1b)* oder *Keine (nur Wasserzeichen)*.
3. Starten. Mit leerem Namenszusatz und Speicherort „Im Ordner der Originaldatei“ wird das Original ersetzt.

### 📎 „Senden an“ einrichten

Unter **Extras → Im Explorer unter „Senden an“ anzeigen**. Danach: Dateien markieren, Rechtsklick → *Senden an → PDF-Tools*. Unter Windows 11 steht „Senden an“ unter „Weitere Optionen anzeigen“.

---

## ⚠️ Hinweise

- ❗ Bei der PDF-Erzeugung dürfen keine anderen Word-Instanzen aktiv sein. Word wird nur nach ausdrücklicher Bestätigung beendet.
- ♿ Für Word-Dokumente ist der direkte Word-Export besser als der Blista-Modus: Er erzeugt bereits PDF/A mit Tags. Ghostscript verwirft die Tag-Struktur in der Regel; das Tool meldet es dann. Zur Kontrolle eignet sich [veraPDF](https://verapdf.org/).
- 🔐 Verschlüsselte PDF werden nicht verändert.
- 🗂️ Beim Durchsuchen von Ordnern werden der Zielunterordner und bereits erzeugte Dateien (mit Namenszusatz) ausgelassen.
- ⚙️ Einstellungen und Fenstergröße werden unter `%APPDATA%\PDF-Tools\settings.json` gespeichert.
- Benutzung auf eigene Gefahr.
- Keine Haftung für Datenverlust oder fehlerhafte Konvertierungen.

---

## 🧪 Kompilierung mit PyInstaller

**Automatisch über GitHub:** Bei jedem Push auf `main` baut GitHub Actions die EXE (Download unter *Actions → Lauf → Artifacts*). Ein Tag wie `v3.3` erzeugt zusätzlich ein Release mit der EXE:

```bash
git tag v3.3
git push origin v3.3
```

**Lokal:**

```bash
pip install -r requirements.txt pyinstaller
pyinstaller PDF-Tools.spec
```

Die EXE liegt danach unter `dist\PDF-Tools.exe`.
