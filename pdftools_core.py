"""Verarbeitungslogik von PDF-Tools, unabhängig von der Oberfläche.

- Word -> PDF über COM (eigene, unsichtbare Word-Instanz)
- Metadaten aus PDF entfernen
- PDF/A-1b über Ghostscript ("Blista")
- Wasserzeichen als Vektorpfade (ohne Schrift und Transparenz, daher PDF/A-tauglich)
"""
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass, field
from datetime import date
from glob import glob
from xml.sax.saxutils import escape as xml_escape

import psutil

from pypdf import PdfReader, PdfWriter
from pypdf.errors import PdfReadError
from pypdf.generic import ArrayObject, DecodedStreamObject, IndirectObject, NameObject

try:  # nur unter Windows mit installiertem Word verfügbar
    import comtypes
    import comtypes.client
    import comtypes.client.dynamic
except ImportError:  # pragma: no cover - ermöglicht Tests ohne Windows
    comtypes = None

try:
    from fontTools.pens.basePen import BasePen
    from fontTools.ttLib import TTFont
except ImportError:  # pragma: no cover
    TTFont = None
    BasePen = object


APP_NAME = "PDF-Tools"
VERSION = "3.3"

# Bearbeitungsmodi für bestehende PDF
MODE_STRIP = "Metadaten entfernen"
MODE_BLISTA = "Blista (PDF/A-1b)"
MODE_NONE = "Keine (nur Wasserzeichen)"
PDF_MODES = (MODE_STRIP, MODE_BLISTA, MODE_NONE)

# Autor im Word-Export
PROPS_KEEP = "Aus Word übernehmen"
PROPS_REMOVE = "Entfernen"
PROPS_SET = "Festlegen:"
PROPS_MODES = (PROPS_KEEP, PROPS_REMOVE, PROPS_SET)

# Speicherort
OUT_SAME = "Im Ordner der Originaldatei"
OUT_SUB = "In Unterordner:"
OUT_FIXED = "In anderen Ordner:"
OUT_MODES = (OUT_SAME, OUT_SUB, OUT_FIXED)

# Status einer Datei in der Liste
ST_WAIT, ST_RUN, ST_OK, ST_NOTE, ST_ERROR, ST_SKIP = "wait", "run", "ok", "note", "error", "skip"

# Rückfrage bei Kommentaren/Änderungen
HIDDEN_CLEAN, HIDDEN_KEEP, HIDDEN_SKIP = "clean", "keep", "skip"

# Word-Konstanten
WD_EXPORT_FORMAT_PDF = 17
WD_EXPORT_OPTIMIZE_FOR_PRINT = 0
WD_EXPORT_DOCUMENT_CONTENT = 0
WD_EXPORT_CREATE_HEADING_BOOKMARKS = 1
WD_DO_NOT_SAVE_CHANGES = 0
WD_ALERTS_NONE = 0

# HRESULTs, wenn die Word-Instanz abgestürzt ist oder nicht mehr erreichbar ist
COM_DISCONNECTED = {-2147023174, -2147417848, -2147023170}

CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
WINDOWS_DIR = os.environ.get("SystemRoot", r"C:\Windows")
WINDOWS_SRGB_PROFILE = os.path.join(WINDOWS_DIR, "System32", "spool", "drivers", "color",
                                    "sRGB Color Space Profile.icm")
INVALID_NAME_CHARS = set('<>:"/\\|?*')
SUPPORTED_EXTENSIONS = {".docx": "word", ".pdf": "pdf"}


class ToolError(Exception):
    """Erwarteter Fehler mit verständlicher Meldung für den Benutzer."""


class WordStartError(ToolError):
    """Word lässt sich nicht starten; weitere Versuche sind sinnlos."""


class SkipFile(Exception):
    """Datei bewusst nicht verarbeitet."""


# --------------------------------------------------------------------------
# Einstellungen
# --------------------------------------------------------------------------

SETTINGS_FILE = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"),
                             APP_NAME, "settings.json")

DEFAULT_SETTINGS = {
    "tab": 0,
    "recursive": True,
    "clean": False,
    "props_mode": PROPS_KEEP,
    "author": "",
    "pdf_mode": MODE_STRIP,
    "watermark_on": False,
    "watermark_text": "PRÜFLESUNG HMKB",
    "out_mode": OUT_SAME,
    "subfolder": "PDF",
    "fixed_folder": "",
    "suffix": "_{Datum}_anHMKB",
    "icc_profile": "",
    "last_dir": "",
    "geometry": "",
    "update_check": True,       # beim Start (höchstens einmal am Tag) nach Updates suchen
    "update_skip": "",          # diese Version nicht mehr automatisch anbieten
    "update_last_check": "",    # Datum der letzten erfolgreichen Prüfung (JJJJ-MM-TT)
    "settings_version": 3,
}

DATE_PLACEHOLDER = "{Datum}"


def expand_suffix(text: str, today: date = None) -> str:
    """Ersetzt {Datum} (Groß-/Kleinschreibung egal) durch das Datum im Format JJMMTT."""
    stamp = (today or date.today()).strftime("%y%m%d")
    return re.sub(re.escape(DATE_PLACEHOLDER), stamp, text, flags=re.IGNORECASE)


# Bezeichnungen aus älteren Versionen, damit gespeicherte Einstellungen gültig bleiben
LEGACY_OUT_MODES = {"Neben dem Original": OUT_SAME, "In festen Ordner:": OUT_FIXED}


def load_settings(path: str = SETTINGS_FILE) -> dict:
    settings = dict(DEFAULT_SETTINGS)
    try:
        with open(path, encoding="utf-8") as fh:
            stored = json.load(fh)
        settings.update({k: v for k, v in stored.items()
                         if k in DEFAULT_SETTINGS and type(v) is type(DEFAULT_SETTINGS[k])})
    except (OSError, ValueError):
        pass
    settings["out_mode"] = LEGACY_OUT_MODES.get(settings["out_mode"], settings["out_mode"])
    version = stored_version(path)
    if version < 2:  # neuer Standard-Namenszusatz ab Version 3.2
        settings["suffix"] = DEFAULT_SETTINGS["suffix"]
    if version < 3 and settings["watermark_text"].strip() in ("", "ENTWURF"):
        # alter Standardtext → neuer Standard; selbst eingetippte Texte bleiben
        settings["watermark_text"] = DEFAULT_SETTINGS["watermark_text"]
    settings["settings_version"] = DEFAULT_SETTINGS["settings_version"]
    return settings


def stored_version(path: str) -> int:
    try:
        with open(path, encoding="utf-8") as fh:
            return int(json.load(fh).get("settings_version", 1))
    except (OSError, ValueError, TypeError, AttributeError):
        return 0


def save_settings(settings: dict, path: str = SETTINGS_FILE) -> None:
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as fh:
            json.dump(settings, fh, ensure_ascii=False, indent=2)
    except OSError:
        pass  # Einstellungen sind Komfort, kein Grund für eine Fehlermeldung


# --------------------------------------------------------------------------
# Dateien sammeln und Zielpfade
# --------------------------------------------------------------------------

def file_kind(path: str):
    name = os.path.basename(path)
    if name.startswith("~$") or name.startswith("pdftools_tmp_"):
        return None  # Word-Sperrdateien und eigene Temp-Dateien
    return SUPPORTED_EXTENSIONS.get(os.path.splitext(name)[1].lower())


def output_name_pattern(suffix_template: str):
    """Regex für Dateinamen, die schon den Namenszusatz tragen (Datum beliebig), sonst None."""
    if not suffix_template.strip():
        return None
    parts = re.split(re.escape(DATE_PLACEHOLDER), suffix_template, flags=re.IGNORECASE)
    return re.compile(r"\d{6}".join(re.escape(part) for part in parts) + "$", re.IGNORECASE)


def collect_files(paths, recursive: bool, skip_dir_names=(), skip_pattern=None):
    """Sammelt unterstützte Dateien.

    Beim Durchsuchen von Ordnern werden Unterordner mit den Namen in `skip_dir_names`
    (z. B. der Zielunterordner „PDF“) und Dateien, deren Name auf `skip_pattern`
    passt (bereits erzeugte Ergebnisse), ausgelassen. Einzeln übergebene Dateien
    werden immer übernommen.

    Liefert (gefundene Dateien als (Pfad, Art), Anzahl ignorierter, Anzahl ausgelassener Ergebnisse).
    """
    found, ignored, outputs = [], 0, 0
    skip_dirs = {name.strip().lower() for name in skip_dir_names if name and name.strip()}

    def check(path, from_folder):
        nonlocal ignored, outputs
        kind = file_kind(path)
        if not kind:
            ignored += 1
        elif from_folder and skip_pattern and skip_pattern.search(os.path.splitext(os.path.basename(path))[0]):
            outputs += 1
        else:
            found.append((os.path.abspath(path), kind))

    for path in paths:
        if os.path.isdir(path):
            if recursive:
                for root, dirs, files in os.walk(path):
                    dirs[:] = sorted(d for d in dirs if d.lower() not in skip_dirs)
                    for name in sorted(files):
                        check(os.path.join(root, name), True)
            else:
                for name in sorted(os.listdir(path)):
                    full = os.path.join(path, name)
                    if os.path.isfile(full):
                        check(full, True)
        elif os.path.isfile(path):
            check(path, False)
        else:
            ignored += 1
    return found, ignored, outputs


@dataclass
class OutputOptions:
    mode: str = OUT_SAME
    subfolder: str = "PDF"
    fixed_folder: str = ""
    suffix: str = ""
    # einmal beim Anlegen aufgelöst, damit ein Durchlauf über Mitternacht einheitlich bleibt
    resolved_suffix: str = field(init=False)

    def __post_init__(self):
        self.resolved_suffix = expand_suffix(self.suffix)

    def validate(self) -> None:
        if INVALID_NAME_CHARS & set(self.resolved_suffix):
            raise ToolError("Der Namenszusatz enthält unzulässige Zeichen ( < > : \" / \\ | ? * ).")
        if self.mode == OUT_SUB:
            name = self.subfolder.strip()
            if not name or INVALID_NAME_CHARS & set(name) or name in (".", ".."):
                raise ToolError("Bitte einen gültigen Namen für den Unterordner eingeben.")
        if self.mode == OUT_FIXED and not self.fixed_folder.strip():
            raise ToolError("Bitte einen Zielordner auswählen.")

    def target_for(self, source: str) -> str:
        folder = os.path.dirname(source)
        if self.mode == OUT_SUB:
            folder = os.path.join(folder, self.subfolder.strip())
        elif self.mode == OUT_FIXED:
            folder = self.fixed_folder.strip()
        base = os.path.splitext(os.path.basename(source))[0]
        return os.path.abspath(os.path.join(folder, base + self.resolved_suffix + ".pdf"))


def same_path(a: str, b: str) -> bool:
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def find_collisions(jobs):
    """Ziele, die von mehreren Quelldateien erzeugt würden."""
    seen, collisions = {}, []
    for source, target in jobs:
        key = os.path.normcase(target)
        if key in seen:
            collisions.append(target)
        seen[key] = source
    return collisions


# --------------------------------------------------------------------------
# Allgemeine Hilfsfunktionen
# --------------------------------------------------------------------------

def resource_path(relative_path: str) -> str:
    """Pfad zu mitgelieferten Dateien, im Skript wie in der PyInstaller-EXE."""
    base_path = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_path, relative_path)


def write_atomically(target: str, produce) -> None:
    """Schreibt über eine temporäre Datei im Zielordner und ersetzt erst bei Erfolg."""
    folder = os.path.dirname(os.path.abspath(target))
    os.makedirs(folder, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=folder, prefix="pdftools_tmp_", suffix=".pdf")
    os.close(fd)
    try:
        produce(tmp)
        if os.path.getsize(tmp) == 0:
            raise ToolError("Es wurde eine leere Datei erzeugt.")
        os.replace(tmp, target)
    except BaseException:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise


def run_steps(source: str, target: str, steps) -> list:
    """Führt Bearbeitungsschritte (Eingabe, Ausgabe) nacheinander aus und schreibt das Ziel atomar."""
    notes = []

    def produce(final_tmp):
        work_dir = tempfile.mkdtemp(prefix="pdftools_")
        try:
            current = source
            for index, step in enumerate(steps):
                out = final_tmp if index == len(steps) - 1 else os.path.join(work_dir, f"schritt{index}.pdf")
                notes.extend(step(current, out) or [])
                current = out
        finally:
            shutil.rmtree(work_dir, ignore_errors=True)

    write_atomically(target, produce)
    return notes


def friendly_error(exc: Exception) -> str:
    if isinstance(exc, (ToolError, SkipFile)):
        return str(exc)
    if isinstance(exc, PdfReadError):
        return f"Die PDF-Datei ist beschädigt oder kann nicht gelesen werden ({exc})."
    if isinstance(exc, PermissionError):
        return ("Zugriff verweigert. Ist die Datei noch geöffnet "
                "(z. B. in Acrobat oder Edge) oder schreibgeschützt?")
    if comtypes is not None and isinstance(exc, comtypes.COMError):
        hresult, text, details = (list(exc.args) + [None, None, None])[:3]
        description = details[0] if isinstance(details, tuple) and details and details[0] else text
        code = f" (0x{hresult & 0xFFFFFFFF:08X})" if isinstance(hresult, int) else ""
        return f"Word-Fehler: {description}{code}"
    return f"{type(exc).__name__}: {exc}"


def _catalog(reader: PdfReader):
    return reader.trailer["/Root"].get_object()


def open_pdf(path: str) -> PdfReader:
    reader = PdfReader(path)
    if reader.is_encrypted:
        raise ToolError("Die Datei ist verschlüsselt bzw. passwortgeschützt "
                        "und wurde nicht verändert.")
    return reader


def has_tags(reader: PdfReader) -> bool:
    return "/StructTreeRoot" in _catalog(reader)


def is_pdfa(reader: PdfReader) -> bool:
    metadata = _catalog(reader).get("/Metadata")
    if metadata is None:
        return False
    try:
        return b"pdfaid" in metadata.get_object().get_data()
    except Exception:
        return False


def is_admin() -> bool:
    try:
        import ctypes
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def word_installed():
    """True/False unter Windows, None wenn sich das nicht prüfen lässt."""
    try:
        import winreg
    except ImportError:
        return None
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"))
        return True
    except OSError:
        return False


def open_folder(path: str) -> None:
    if hasattr(os, "startfile"):
        os.startfile(path)
    else:
        subprocess.Popen(["xdg-open", path])


# --------------------------------------------------------------------------
# Metadaten entfernen
# --------------------------------------------------------------------------

METADATA_KEYS = ("/Metadata", "/PieceInfo")

# Minimaler XMP-Block: enthält nur die PDF/A-Angabe und ggf. den festgelegten Autor.
# Ohne ihn wäre eine PDF/A-Datei nach dem Bereinigen kein PDF/A mehr.
XMP_HEAD = (
    '<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?>\n'
    '<x:xmpmeta xmlns:x="adobe:ns:meta/">\n'
    ' <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">\n'
)
XMP_PDFA = (
    '  <rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/">\n'
    '   <pdfaid:part>{part}</pdfaid:part>\n'
    '   <pdfaid:conformance>{conformance}</pdfaid:conformance>\n'
    '  </rdf:Description>\n'
)
XMP_AUTHOR = (
    '  <rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">\n'
    '   <dc:creator><rdf:Seq><rdf:li>{author}</rdf:li></rdf:Seq></dc:creator>\n'
    '  </rdf:Description>\n'
)
XMP_TAIL = ' </rdf:RDF>\n</x:xmpmeta>\n<?xpacket end="w"?>'


def pdfa_level(reader: PdfReader):
    """Liest PDF/A-Teil und -Stufe aus den XMP-Metadaten, z. B. ("1", "B"), sonst None."""
    metadata = _catalog(reader).get("/Metadata")
    if metadata is None:
        return None
    try:
        xmp = metadata.get_object().get_data().decode("utf-8", errors="replace")
    except Exception:
        return None
    values = {}
    for key in ("part", "conformance"):
        # Element- (<pdfaid:part>1</pdfaid:part>) oder Attributform (pdfaid:part="1")
        m = (re.search(rf"<pdfaid:{key}>\s*([^<\s]+)\s*</pdfaid:{key}>", xmp)
             or re.search(rf"pdfaid:{key}\s*=\s*[\"']([^\"']+)[\"']", xmp))
        if m:
            values[key] = m.group(1).strip()
    if "part" not in values:
        return None
    return values["part"], values.get("conformance", "B").upper()


def _minimal_xmp(writer: PdfWriter, level=None, author: str = ""):
    xmp = XMP_HEAD
    if level:
        xmp += XMP_PDFA.format(part=level[0], conformance=level[1])
    if author:
        xmp += XMP_AUTHOR.format(author=xml_escape(author))
    xmp += XMP_TAIL
    stream = DecodedStreamObject()
    # unkomprimiert: PDF/A-1 erlaubt beim Metadaten-Stream keinen Filter
    stream.set_data(xmp.encode("utf-8"))
    stream[NameObject("/Type")] = NameObject("/Metadata")
    stream[NameObject("/Subtype")] = NameObject("/XML")
    return writer._add_object(stream)


def strip_metadata(source: str, target: str, author: str = "") -> list:
    """Entfernt Dokumentinfo (Titel, Autor, Thema, Stichwörter, Anwendung, PDF-Produzent ...),
    XMP-Metadaten und Anwendungsdaten.

    Lesezeichen, Tags (Barrierefreiheit), Formulare und Links bleiben erhalten.
    Bei PDF/A-Dateien bleibt nur die PDF/A-Angabe stehen, damit die Datei PDF/A bleibt.
    Ist author angegeben, wird er als einzige Angabe (in /Info und XMP) eingetragen.
    """
    reader = open_pdf(source)
    notes = []
    level = pdfa_level(reader)

    writer = PdfWriter(clone_from=reader)
    writer.metadata = None  # entfernt /Info inkl. Producer, Autor, Titel ...
    root = writer.root_object
    for key in METADATA_KEYS:
        if key in root:
            del root[NameObject(key)]
    for page in writer.pages:
        for key in METADATA_KEYS:
            if key in page:
                del page[NameObject(key)]
    if author:
        writer.metadata = {"/Author": author}
    if level or author:
        root[NameObject("/Metadata")] = _minimal_xmp(writer, level, author)

    # Gelöschte Objekte (z. B. der XMP-Stream) stünden sonst weiterhin verwaist in der Datei
    try:
        writer.compress_identical_objects(remove_duplicates=False, remove_unreferenced=True)
    except TypeError:  # ältere pypdf-Versionen
        writer.compress_identical_objects(remove_identicals=False, remove_orphans=True)

    with open(target, "wb") as fh:
        writer.write(fh)
    return notes


# --------------------------------------------------------------------------
# Wasserzeichen
# --------------------------------------------------------------------------

WATERMARK_FONTS = ("arialbd.ttf", "segoeuib.ttf", "calibrib.ttf", "arial.ttf")
WATERMARK_GRAY = "0.8 0.8 0.8 rg"  # hellgrau, deckend: PDF/A-1 verbietet Transparenz


def find_watermark_font():
    fonts_dir = os.path.join(WINDOWS_DIR, "Fonts")
    for name in WATERMARK_FONTS:
        path = os.path.join(fonts_dir, name)
        if os.path.isfile(path):
            return path
    for path in ("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",):
        if os.path.isfile(path):
            return path
    return None


class _PdfPathPen(BasePen):
    """Schreibt Glyphenumrisse als PDF-Pfadoperatoren (in Schrifteinheiten)."""

    def __init__(self, glyphset, ops, dx):
        super().__init__(glyphset)
        self.ops, self.dx = ops, dx

    def _pt(self, p):
        return f"{p[0] + self.dx:.0f} {p[1]:.0f}"

    def _moveTo(self, p):
        self.ops.append(f"{self._pt(p)} m")

    def _lineTo(self, p):
        self.ops.append(f"{self._pt(p)} l")

    def _curveToOne(self, p1, p2, p3):
        self.ops.append(f"{self._pt(p1)} {self._pt(p2)} {self._pt(p3)} c")

    def _closePath(self):
        self.ops.append("h")


class Watermark:
    """Diagonaler Text hinter dem Seiteninhalt.

    Der Text wird als Umrisse gezeichnet: keine eingebettete Schrift, keine
    Transparenz. Er ist als Artefakt markiert, damit Screenreader ihn nicht
    vorlesen und die Tag-Struktur gültig bleibt.
    """

    def __init__(self, text: str, font_path: str = None):
        text = " ".join(text.split())
        if not text:
            raise ToolError("Der Text für das Wasserzeichen ist leer.")
        if TTFont is None:
            raise ToolError("Für Wasserzeichen wird das Paket „fonttools“ benötigt.")
        font_path = font_path or find_watermark_font()
        if not font_path:
            raise ToolError("Keine passende Schrift für das Wasserzeichen gefunden (z. B. Arial).")
        font = TTFont(font_path)
        glyphset = font.getGlyphSet()
        cmap = font.getBestCmap()
        hmtx = font["hmtx"]
        self.upm = font["head"].unitsPerEm
        os2 = font["OS/2"] if "OS/2" in font else None
        self.cap_height = getattr(os2, "sCapHeight", 0) or int(self.upm * 0.7)

        ops, x = [], 0
        for char in text:
            glyph = cmap.get(ord(char), ".notdef")
            glyphset[glyph].draw(_PdfPathPen(glyphset, ops, x))
            x += hmtx[glyph][0]
        self.text = text
        self.advance = max(x, 1)
        self.paths = "\n".join(ops)

    def content_for(self, page) -> bytes:
        box = page.cropbox
        left, bottom = float(box.left), float(box.bottom)
        width, height = float(box.width), float(box.height)
        rotation = (page.rotation or 0) % 360
        visible_w, visible_h = (height, width) if rotation in (90, 270) else (width, height)
        # Diagonal von links unten nach rechts oben, wie die Seite angezeigt wird
        angle = math.atan2(visible_h, visible_w) + math.radians(rotation)
        diagonal = math.hypot(width, height)
        size = min(0.75 * diagonal * self.upm / self.advance,     # passt auf die Diagonale
                   0.25 * min(width, height) * self.upm / self.cap_height)  # nicht zu hoch
        scale = size / self.upm
        cos, sin = math.cos(angle), math.sin(angle)
        ox, oy = -self.advance / 2 * scale, -self.cap_height / 2 * scale
        tx = left + width / 2 + ox * cos - oy * sin
        ty = bottom + height / 2 + ox * sin + oy * cos
        matrix = (f"{scale * cos:.6f} {scale * sin:.6f} {-scale * sin:.6f} "
                  f"{scale * cos:.6f} {tx:.2f} {ty:.2f} cm")
        return ("/Artifact <</Type /Pagination /Subtype /Watermark>> BDC\n"
                f"q\n{WATERMARK_GRAY}\n{matrix}\n{self.paths}\nf\nQ\nEMC\n").encode("ascii")


def add_watermark(source: str, target: str, watermark: Watermark) -> list:
    reader = open_pdf(source)
    writer = PdfWriter(clone_from=reader)
    cache = {}
    for page in writer.pages:
        key = (tuple(round(float(v), 2) for v in page.cropbox), page.rotation)
        ref = cache.get(key)
        if ref is None:
            stream = DecodedStreamObject()
            stream.set_data(watermark.content_for(page))
            ref = writer._add_object(stream.flate_encode())
            cache[key] = ref

        contents = page.raw_get("/Contents") if "/Contents" in page else None
        resolved = contents.get_object() if isinstance(contents, IndirectObject) else contents
        if contents is None:
            new_contents = ArrayObject([ref])
        elif isinstance(resolved, ArrayObject):
            new_contents = ArrayObject([ref, *resolved])
        else:
            new_contents = ArrayObject([ref, contents])
        # zuerst gezeichnet = hinter dem Inhalt (wie ein Word-Wasserzeichen)
        page[NameObject("/Contents")] = new_contents

    with open(target, "wb") as fh:
        writer.write(fh)
    return []


def add_watermark_in_place(path: str, watermark: Watermark) -> None:
    tmp = path + ".wm"
    try:
        add_watermark(path, tmp, watermark)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


# --------------------------------------------------------------------------
# Ghostscript / PDF/A
# --------------------------------------------------------------------------

# Nach Ghostscript lib/PDFA_def.ps. Erst der pdfmark-Teil legt den OutputIntent an.
PDFA_DEF_TEMPLATE = r"""%!
% PDF/A-1 Definitionsdatei für Ghostscript (erzeugt von PDF-Tools)
/ICCProfile (@ICC@) def

[/_objdef {icc_PDFA} /type /stream /OBJ pdfmark
[{icc_PDFA} << /N 3 >> /PUT pdfmark
[{icc_PDFA} ICCProfile (r) file /PUT pdfmark

[/_objdef {OutputIntent_PDFA} /type /dict /OBJ pdfmark
[{OutputIntent_PDFA} <<
  /Type /OutputIntent
  /S /GTS_PDFA1
  /DestOutputProfile {icc_PDFA}
  /OutputConditionIdentifier (sRGB IEC61966-2.1)
  /Info (sRGB IEC61966-2.1)
  /RegistryName (http://www.color.org)
>> /PUT pdfmark
[{Catalog} << /OutputIntents [ {OutputIntent_PDFA} ] >> /PUT pdfmark
"""


def _version_key(path: str):
    match = re.search(r"gs(\d+(?:\.\d+)*)", path.replace("\\", "/"))
    return tuple(int(p) for p in match.group(1).split(".")) if match else ()


def find_ghostscript():
    for name in ("gswin64c", "gswin32c", "gs"):
        found = shutil.which(name)
        if found:
            return found
    candidates = []
    for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
        if base:
            candidates += glob(os.path.join(base, "gs", "gs*", "bin", "gswin*c.exe"))
    return max(candidates, key=_version_key) if candidates else None


def _gs_path(path: str) -> str:
    return os.path.abspath(path).replace("\\", "/")


def _ps_escape(text: str) -> str:
    return text.replace("(", r"\(").replace(")", r"\)")


class PdfaConverter:
    """Bereitet ICC-Profil und Definitionsdatei einmal pro Durchlauf in einem Temp-Ordner vor."""

    def __init__(self, gs_exe: str, icc_profile: str):
        self.gs_exe = gs_exe
        self._tmpdir = tempfile.TemporaryDirectory(prefix="pdftools_")
        self.icc_path = os.path.join(self._tmpdir.name, "srgb.icc")
        shutil.copyfile(icc_profile, self.icc_path)
        self.def_path = os.path.join(self._tmpdir.name, "PDFA_def.ps")
        with open(self.def_path, "w", encoding="utf-8") as fh:
            fh.write(PDFA_DEF_TEMPLATE.replace("@ICC@", _ps_escape(_gs_path(self.icc_path))))

    def close(self):
        self._tmpdir.cleanup()

    def run_ghostscript(self, source: str, target: str) -> list:
        cmd = [
            self.gs_exe,
            "-dPDFA=1",
            "-dBATCH", "-dNOPAUSE", "-dNOOUTERSAVE",
            "-sDEVICE=pdfwrite",
            "-sColorConversionStrategy=RGB",
            "-dPDFACompatibilityPolicy=1",  # nicht konforme Elemente entfernen und warnen
            f"--permit-file-read={_gs_path(self.icc_path)}",
            f"-sOutputFile={target.replace('%', '%%')}",  # % wäre sonst Seitenplatzhalter
            self.def_path,
            source,
        ]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                                  errors="replace", creationflags=CREATE_NO_WINDOW, timeout=600)
        except subprocess.TimeoutExpired:
            raise ToolError("Ghostscript hat nach 10 Minuten nicht geantwortet.")

        output = (proc.stdout or "") + (proc.stderr or "")
        if proc.returncode != 0:
            tail = "\n".join(output.strip().splitlines()[-15:])
            raise ToolError(f"Ghostscript-Fehler (Code {proc.returncode}):\n{tail}")

        # Ghostscripts PDF/A-Meldungen sind nur Details zur Anpassung; ob das Ergebnis
        # gültig ist, prüft convert() selbst. Sie werden für Fehlermeldungen aufgehoben.
        self.last_details = [line.strip() for line in output.splitlines()
                             if "PDF/A" in line or "PDFA" in line][:5]
        return []

    def convert(self, source: str, target: str) -> list:
        """Blista-Modus, je Datei entschieden – ohne die Barrierefreiheit zu opfern:

        - schon PDF/A (z. B. aus dem Word-Export): unverändert übernehmen, Tags bleiben
        - mit Tags, aber kein PDF/A: nicht anfassen, Ghostscript würde die Tags zerstören
        - ohne Tags: mit Ghostscript in PDF/A-1b umwandeln
        """
        reader = open_pdf(source)
        if is_pdfa(reader) and "/OutputIntents" in _catalog(reader):
            shutil.copyfile(source, target)
            return []
        if has_tags(reader):
            raise SkipFile("Nicht umgewandelt, damit die Datei barrierefrei bleibt "
                           "(die Umwandlung würde die Tags entfernen). "
                           "Bitte das Word-Original mit „PDF aus Word erzeugen“ umwandeln – "
                           "das ergibt PDF/A mit Tags.")
        self.last_details = []
        self.run_ghostscript(source, target)
        result = PdfReader(target)
        # Ghostscript fällt in manchen Fällen still auf normales PDF zurück
        if not (is_pdfa(result) and "/OutputIntents" in _catalog(result)):
            details = "\n".join(self.last_details) or "keine Details"
            raise ToolError("Ghostscript konnte keine gültige PDF/A-Datei erzeugen. "
                            f"Das Original bleibt unverändert.\n{details}")
        return []


# --------------------------------------------------------------------------
# Word
# --------------------------------------------------------------------------

def word_pids() -> set:
    pids = set()
    for proc in psutil.process_iter(["pid", "name"]):
        if (proc.info.get("name") or "").lower() == "winword.exe":
            pids.add(proc.info["pid"])
    return pids


def stop_processes(pids, grace: float = 0.0) -> None:
    """Wartet optional `grace` Sekunden, beendet dann die übrigen Prozesse."""
    procs = []
    for pid in pids:
        try:
            procs.append(psutil.Process(pid))
        except psutil.NoSuchProcess:
            pass
    if grace:
        _, procs = psutil.wait_procs(procs, timeout=grace)
    for proc in procs:
        try:
            proc.terminate()
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            pass
    _, alive = psutil.wait_procs(procs, timeout=5)
    for proc in alive:
        try:
            proc.kill()
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            pass


class WordSession:
    """Eine eigene, unsichtbare Word-Instanz. Beim Schließen wird nur sie beendet."""

    def __init__(self):
        self.app = None
        self._pids = set()

    def start(self):
        before = word_pids()
        try:
            self.app = comtypes.client.CreateObject("Word.Application")
        except Exception as exc:
            raise WordStartError("Word konnte nicht gestartet werden. Ist Word installiert?\n"
                                 + friendly_error(exc))
        self._pids = word_pids() - before
        self.app.Visible = False
        self.app.DisplayAlerts = WD_ALERTS_NONE
        return self.app

    def close(self):
        if self.app is not None:
            try:
                self.app.Quit(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
            except Exception:
                pass
            self.app = None
        if self._pids:
            stop_processes(self._pids, grace=10)
            self._pids = set()


def strip_review_marks(doc) -> None:
    """Nachverfolgung beenden, Änderungen annehmen, alle Kommentare löschen."""
    doc.TrackRevisions = False
    if doc.Revisions.Count:
        doc.AcceptAllRevisions()
    if doc.Comments.Count:
        doc.DeleteAllComments()  # eine Schleife würde jeden zweiten Kommentar überspringen


_DISPATCH_METHOD = 1
_DISPATCH_PROPERTYGET = 2
_DISPATCH_PROPERTYPUT = 4


def _raw_idispatch(obj):
    """Liefert den rohen IDispatch-Zeiger, auch wenn obj ein comtypes-Wrapper ist."""
    from comtypes.automation import IDispatch
    raw = obj.__dict__.get("_comobj", obj) if hasattr(obj, "__dict__") else obj
    return raw.QueryInterface(IDispatch)


def _invoke(obj, name: str, *args, invkind: int):
    """Spätgebundener Aufruf direkt über GetIDsOfNames/Invoke.

    Die DocumentProperty-Objekte von Office liefern Typinformationen, mit denen
    comtypes' lazybind-Wrapper 'Value' nicht auflösen kann (AttributeError: Value).
    Der direkte Weg über IDispatch funktioniert dagegen zuverlässig.
    """
    disp = _raw_idispatch(obj)
    dispid = disp.GetIDsOfNames(name)[0]
    return disp.Invoke(dispid, *args, _invkind=invkind)


def set_word_author(doc, value: str) -> None:
    """Setzt den Autor nur im geöffneten Dokument (es wird nicht gespeichert)."""
    props = doc.BuiltInDocumentProperties
    prop = _invoke(props, "Item", "Author", invkind=_DISPATCH_METHOD | _DISPATCH_PROPERTYGET)
    _invoke(prop, "Value", value, invkind=_DISPATCH_PROPERTYPUT)


@dataclass
class WordOptions:
    clean: bool = False
    props_mode: str = PROPS_KEEP
    author: str = ""
    watermark: str = ""


def export_docx(word, source: str, target: str, opts: WordOptions, watermark, ask_hidden) -> list:
    notes = []
    doc = word.Documents.Open(
        FileName=os.path.abspath(source),
        ConfirmConversions=False,
        ReadOnly=True,  # sperrt das Original nicht
        AddToRecentFiles=False,
    )
    try:
        try:
            doc.Activate()  # hilft Word beim korrekten Rendern von Bildern
        except Exception:
            pass

        clean = opts.clean
        if not clean:
            comments, revisions = doc.Comments.Count, doc.Revisions.Count
            if comments or revisions:
                choice = ask_hidden(source, comments, revisions)
                if choice == HIDDEN_SKIP:
                    raise SkipFile(f"Übersprungen: enthält {comments} Kommentar(e) und "
                                   f"{revisions} nachverfolgte Änderung(en).")
                if choice == HIDDEN_KEEP:
                    notes.append(f"Mit {comments} Kommentar(en) und {revisions} Änderung(en) exportiert.")
                clean = choice == HIDDEN_CLEAN
        if clean:
            try:
                strip_review_marks(doc)
            except Exception as exc:
                raise ToolError("Kommentare/Änderungen konnten nicht bereinigt werden, "
                                f"es wurde kein PDF erzeugt.\n{friendly_error(exc)}")

        if opts.props_mode != PROPS_KEEP:
            author = opts.author.strip() if opts.props_mode == PROPS_SET else ""
            try:
                set_word_author(doc, author)
            except Exception as exc:
                raise ToolError(f"Der Autor konnte nicht geändert werden, es wurde kein PDF erzeugt.\n"
                                f"{friendly_error(exc)}")

        def produce(tmp):
            doc.ExportAsFixedFormat(
                OutputFileName=tmp,
                ExportFormat=WD_EXPORT_FORMAT_PDF,
                OpenAfterExport=False,
                OptimizeFor=WD_EXPORT_OPTIMIZE_FOR_PRINT,
                Item=WD_EXPORT_DOCUMENT_CONTENT,
                IncludeDocProps=True,    # Titel bleibt erhalten (wichtig für Barrierefreiheit)
                CreateBookmarks=WD_EXPORT_CREATE_HEADING_BOOKMARKS,
                DocStructureTags=True,   # getaggtes PDF
                BitmapMissingFonts=True,
                UseISO19005_1=True,      # PDF/A
            )
            if watermark:
                add_watermark_in_place(tmp, watermark)
            if opts.props_mode != PROPS_KEEP:
                # Word schreibt Titel, Stichwörter, Anwendung und Produzent immer ins PDF
                cleaned = tmp + ".clean"
                try:
                    strip_metadata(tmp, cleaned, author)
                    os.replace(cleaned, tmp)
                finally:
                    if os.path.exists(cleaned):
                        os.remove(cleaned)

        write_atomically(target, produce)
    finally:
        doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)  # Original bleibt unverändert
    return notes


# --------------------------------------------------------------------------
# Stapelverarbeitung (läuft im Hintergrund-Thread)
#
# ctx stellt bereit: cancel (threading.Event), started(i), finished(i, status, text)
# und ask_hidden(pfad, kommentare, aenderungen) -> HIDDEN_*
# --------------------------------------------------------------------------

def run_word_batch(jobs, opts: WordOptions, ctx) -> None:
    watermark = Watermark(opts.watermark) if opts.watermark else None
    comtypes.CoInitialize()
    session = WordSession()
    try:
        for index, (source, target) in enumerate(jobs):
            if ctx.cancel.is_set():
                break
            ctx.started(index)
            try:
                if session.app is None:
                    session.start()
                notes = export_docx(session.app, source, target, opts, watermark, ctx.ask_hidden)
                ctx.finished(index, ST_NOTE if notes else ST_OK, "\n".join(notes))
            except SkipFile as exc:
                ctx.finished(index, ST_SKIP, str(exc))
            except Exception as exc:
                ctx.finished(index, ST_ERROR, friendly_error(exc))
                if isinstance(exc, WordStartError):
                    break
                if comtypes is not None and isinstance(exc, comtypes.COMError) \
                        and exc.args and exc.args[0] in COM_DISCONNECTED:
                    session.close()  # Word ist abgestürzt: für die nächste Datei neu starten
    finally:
        session.close()
        comtypes.CoUninitialize()


@dataclass
class PdfOptions:
    mode: str = MODE_STRIP
    watermark: str = ""
    gs_exe: str = None
    icc_profile: str = None


def run_pdf_batch(jobs, opts: PdfOptions, ctx) -> None:
    watermark = Watermark(opts.watermark) if opts.watermark else None
    converter = PdfaConverter(opts.gs_exe, opts.icc_profile) if opts.mode == MODE_BLISTA else None
    steps = []
    if watermark:
        steps.append(lambda src, dst: add_watermark(src, dst, watermark))
    if opts.mode == MODE_STRIP:
        steps.append(strip_metadata)  # nach dem Wasserzeichen, sonst stünde pypdf als Producer drin
    elif converter:
        steps.append(converter.convert)
    if not steps:
        raise ToolError("Es ist keine Bearbeitung ausgewählt.")
    try:
        for index, (source, target) in enumerate(jobs):
            if ctx.cancel.is_set():
                break
            ctx.started(index)
            try:
                notes = run_steps(source, target, steps)
                ctx.finished(index, ST_NOTE if notes else ST_OK, "\n".join(notes))
            except SkipFile as exc:
                ctx.finished(index, ST_SKIP, str(exc))
            except Exception as exc:
                ctx.finished(index, ST_ERROR, friendly_error(exc))
    finally:
        if converter:
            converter.close()


# --------------------------------------------------------------------------
# "Senden an"-Eintrag im Explorer
# --------------------------------------------------------------------------

def sendto_shortcut_path():
    appdata = os.environ.get("APPDATA")
    if not appdata or os.name != "nt":
        return None
    return os.path.join(appdata, "Microsoft", "Windows", "SendTo", f"{APP_NAME}.lnk")


def create_sendto_shortcut() -> None:
    path = sendto_shortcut_path()
    if not path or comtypes is None:
        raise ToolError("„Senden an“ ist nur unter Windows verfügbar.")
    shell = comtypes.client.CreateObject("WScript.Shell", dynamic=True)
    link = shell.CreateShortcut(path)
    if getattr(sys, "frozen", False):
        link.TargetPath = sys.executable
        link.IconLocation = sys.executable
    else:
        pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
        link.TargetPath = pythonw if os.path.isfile(pythonw) else sys.executable
        link.Arguments = f'"{os.path.abspath(sys.argv[0])}"'
        link.IconLocation = resource_path("PDFTools.ico")
    link.Description = f"{APP_NAME}: PDF erzeugen und bearbeiten"
    link.Save()


def remove_sendto_shortcut() -> None:
    path = sendto_shortcut_path()
    if path and os.path.exists(path):
        os.remove(path)
