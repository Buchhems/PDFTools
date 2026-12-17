"""PDF-Tools: Update über GitHub-Releases.

Ablauf:
  1. check() fragt die GitHub-API nach dem neuesten Release und vergleicht die Version.
     Ohne Internet, bei Proxy- oder Serverproblemen gibt es UpdateUnavailable, nie einen Absturz.
  2. download() lädt die neue EXE in den Programmordner (Datei *.download), prüft Größe,
     SHA256-Prüfsumme (falls GitHub eine liefert) und dass es eine Windows-EXE ist.
  3. replace_and_restart() benennt die laufende EXE in *.old um (das erlaubt Windows auch
     bei laufenden Programmen), setzt die neue an ihre Stelle und startet sie.
     Beim nächsten Start räumt cleanup() die *.old-Datei weg.
     Alternativ legt save_beside() die neue Version als zweite Datei daneben.

Nur Standardbibliothek, damit die EXE nicht wächst.
"""
import hashlib
import json
import os
import re
import subprocess
import sys
import time
import urllib.error
import urllib.request

REPO = "Buchhems/PDFTools"
API_URL = f"https://api.github.com/repos/{REPO}/releases/latest"
RELEASES_URL = f"https://github.com/{REPO}/releases/latest"
ASSET_NAME = "PDF-Tools.exe"
CHECK_TIMEOUT = 6        # Sekunden; der Start soll nie spürbar warten
DOWNLOAD_TIMEOUT = 20    # Sekunden je Lesevorgang
DOWNLOAD_SUFFIX = ".download"
OLD_SUFFIX = ".old"


class UpdateUnavailable(Exception):
    """Prüfen oder Laden ging nicht (kein Internet, Proxy, GitHub nicht erreichbar …)."""


class UpdateCancelled(Exception):
    pass


class UpdateInfo:
    def __init__(self, version, tag, url, size, sha256, notes, page):
        self.version = version    # z. B. "3.4"
        self.tag = tag            # z. B. "v3.4"
        self.url = url            # Download der EXE (oder None)
        self.size = size
        self.sha256 = sha256      # Kleinbuchstaben-Hex oder None
        self.notes = notes        # Release-Text
        self.page = page          # Release-Seite im Browser


# --------------------------------------------------------------------------
# Versionen
# --------------------------------------------------------------------------

def parse_version(text: str) -> tuple:
    """„v3.4“, „3.4.0“, „Release 3.4“ → (3, 4). Nachgestellte Nullen zählen nicht."""
    numbers = [int(n) for n in re.findall(r"\d+", text or "")]
    while len(numbers) > 1 and numbers[-1] == 0:
        numbers.pop()
    return tuple(numbers)


def is_newer(remote: str, local: str) -> bool:
    r, l = parse_version(remote), parse_version(local)
    return bool(r) and r > l


# --------------------------------------------------------------------------
# Prüfen
# --------------------------------------------------------------------------

def _request(url: str, accept: str):
    return urllib.request.Request(url, headers={
        "User-Agent": f"PDF-Tools-Updater ({REPO})",
        "Accept": accept,
    })


def fetch_latest(timeout: float = CHECK_TIMEOUT) -> UpdateInfo:
    try:
        with urllib.request.urlopen(_request(API_URL, "application/vnd.github+json"),
                                    timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        if exc.code in (403, 429):
            raise UpdateUnavailable("GitHub hat zu viele Anfragen erhalten. Bitte später erneut versuchen.")
        if exc.code == 404:
            raise UpdateUnavailable("Auf GitHub wurde kein veröffentlichtes Release gefunden.")
        raise UpdateUnavailable(f"GitHub antwortet nicht wie erwartet (HTTP {exc.code}).")
    except (urllib.error.URLError, OSError, ValueError) as exc:
        # URLError deckt kein Netz, DNS, Proxy und Zertifikate ab; OSError u. a. Timeouts
        raise UpdateUnavailable("Keine Verbindung zu GitHub. Vermutlich besteht gerade keine "
                                "Internetverbindung.") from exc

    if not isinstance(data, dict) or data.get("draft") or data.get("prerelease"):
        raise UpdateUnavailable("Auf GitHub wurde kein veröffentlichtes Release gefunden.")
    tag = str(data.get("tag_name") or "")
    asset = _pick_asset(data.get("assets") or [])
    sha = None
    if asset and isinstance(asset.get("digest"), str) and asset["digest"].startswith("sha256:"):
        sha = asset["digest"].split(":", 1)[1].strip().lower()
    return UpdateInfo(
        version=".".join(str(n) for n in parse_version(tag)) or tag,
        tag=tag,
        url=asset.get("browser_download_url") if asset else None,
        size=int(asset.get("size") or 0) if asset else 0,
        sha256=sha,
        notes=str(data.get("body") or "").strip(),
        page=str(data.get("html_url") or RELEASES_URL),
    )


def _pick_asset(assets):
    exes = [a for a in assets if isinstance(a, dict) and str(a.get("name", "")).lower().endswith(".exe")]
    for a in exes:
        if a.get("name") == ASSET_NAME:
            return a
    return exes[0] if exes else None


def check(current_version: str, timeout: float = CHECK_TIMEOUT):
    """Gibt UpdateInfo zurück, wenn es eine neuere Version gibt, sonst None.
    Wirft UpdateUnavailable, wenn nicht geprüft werden konnte."""
    info = fetch_latest(timeout)
    return info if is_newer(info.tag, current_version) else None


# --------------------------------------------------------------------------
# Ersetzen der EXE
# --------------------------------------------------------------------------

def can_self_update() -> bool:
    """Nur die gebaute Windows-EXE kann sich selbst ersetzen, nicht der Python-Quelltext."""
    return bool(getattr(sys, "frozen", False)) and os.name == "nt"


def exe_path() -> str:
    return os.path.abspath(sys.executable)


def program_dir_writable() -> bool:
    probe = os.path.join(os.path.dirname(exe_path()), f".pdftools-write-test-{os.getpid()}")
    try:
        with open(probe, "wb"):
            pass
        os.remove(probe)
        return True
    except OSError:
        return False


def download(info: UpdateInfo, progress=None, cancel=None) -> str:
    """Lädt die EXE neben die laufende. progress(geladen, gesamt) wird laufend aufgerufen,
    cancel ist ein threading.Event. Gibt den Pfad der geprüften Datei zurück."""
    if not info.url:
        raise UpdateUnavailable("Das Release enthält keine EXE-Datei.")
    target = exe_path() + DOWNLOAD_SUFFIX
    digest = hashlib.sha256()
    done = 0
    try:
        with urllib.request.urlopen(_request(info.url, "application/octet-stream"),
                                    timeout=DOWNLOAD_TIMEOUT) as resp, open(target, "wb") as fh:
            total = int(resp.headers.get("Content-Length") or info.size or 0)
            while True:
                if cancel is not None and cancel.is_set():
                    raise UpdateCancelled()
                chunk = resp.read(64 * 1024)
                if not chunk:
                    break
                fh.write(chunk)
                digest.update(chunk)
                done += len(chunk)
                if progress:
                    progress(done, total)
    except UpdateCancelled:
        _silent_remove(target)
        raise
    except (urllib.error.URLError, OSError) as exc:
        _silent_remove(target)
        raise UpdateUnavailable("Der Download wurde unterbrochen. Bitte die Internetverbindung "
                                "prüfen und später erneut versuchen.") from exc

    problem = None
    if info.size and done != info.size:
        problem = "Die Datei ist unvollständig."
    elif info.sha256 and digest.hexdigest() != info.sha256:
        problem = "Die Prüfsumme stimmt nicht mit GitHub überein."
    else:
        with open(target, "rb") as fh:
            if fh.read(2) != b"MZ":
                problem = "Die geladene Datei ist keine Windows-Programmdatei."
    if problem:
        _silent_remove(target)
        raise UpdateUnavailable(problem + " Die installierte Version bleibt unverändert.")
    return target


def replace_and_restart(new_file: str) -> bool:
    """Setzt new_file an die Stelle der laufenden EXE und startet die neue Version.
    Danach muss sich das laufende Programm beenden. Wirft OSError, wenn nicht ersetzt werden
    konnte (dann bleibt die alte EXE). Gibt False zurück, wenn ersetzt, aber nicht gestartet wurde."""
    exe = exe_path()
    old = exe + OLD_SUFFIX
    _silent_remove(old)
    _retry(lambda: os.replace(exe, old))          # laufende EXE darf umbenannt werden
    try:
        _retry(lambda: os.replace(new_file, exe))
    except OSError:
        _retry(lambda: os.replace(old, exe))      # alten Zustand wiederherstellen
        raise
    try:
        launch(exe)
        return True
    except OSError:
        return False


def save_beside(new_file: str, version: str) -> str:
    """Behält die alte EXE und legt die neue als PDF-Tools_v3.4.exe daneben."""
    exe = exe_path()
    stem, ext = os.path.splitext(os.path.basename(exe))
    target = os.path.join(os.path.dirname(exe), f"{stem}_v{version}{ext or '.exe'}")
    n = 2
    while os.path.exists(target):
        target = os.path.join(os.path.dirname(exe), f"{stem}_v{version}_{n}{ext or '.exe'}")
        n += 1
    _retry(lambda: os.replace(new_file, target))
    return target


def discard(new_file: str) -> None:
    _silent_remove(new_file)


def launch(exe: str) -> None:
    """Startet eine PyInstaller-EXE als eigenständigen Prozess (nicht als Kind der laufenden)."""
    env = {k: v for k, v in os.environ.items() if not (k.startswith("_PYI_") or k.startswith("_MEIPASS"))}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    flags = (getattr(subprocess, "DETACHED_PROCESS", 0)
             | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0))
    subprocess.Popen([exe], cwd=os.path.dirname(exe), env=env, close_fds=True, creationflags=flags)


def cleanup() -> None:
    """Räumt Reste eines früheren Updates auf (alte EXE, abgebrochener Download)."""
    if not can_self_update():
        return
    exe = exe_path()
    for leftover in (exe + OLD_SUFFIX, exe + DOWNLOAD_SUFFIX):
        _silent_remove(leftover)


def _retry(action, attempts: int = 6, delay: float = 0.5):
    """Virenscanner halten frisch geladene Dateien oft kurz fest."""
    for i in range(attempts):
        try:
            return action()
        except PermissionError:
            if i == attempts - 1:
                raise
            time.sleep(delay)


def _silent_remove(path: str) -> None:
    try:
        if os.path.exists(path):
            os.remove(path)
    except OSError:
        pass
