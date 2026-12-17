"""PDF-Tools: Oberfläche.

Dateien kommen per Drag & Drop, über die Buttons, als Startparameter
(Ziehen auf die EXE) oder über „Senden an“ im Explorer in die Liste.
Die Verarbeitung selbst steckt in pdftools_core.py.
"""
import os
import queue
import re
import sys
import threading
import webbrowser
from datetime import date, datetime

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pdftools_core as core
import updater
from pdftools_core import (APP_NAME, VERSION, MODE_BLISTA, MODE_NONE, OUT_FIXED, OUT_SAME,
                           OUT_SUB, PROPS_SET, ST_ERROR, ST_NOTE, ST_OK, ST_RUN, ST_SKIP,
                           ST_WAIT, ToolError)

try:  # nur Reserve, falls die Windows-eigene Ablage nicht eingerichtet werden kann
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:
    TkinterDnD = None

try:  # zum sauberen Skalieren des Logos
    from PIL import Image, ImageTk
except ImportError:
    Image = None


FONT = ("Segoe UI", 10)
FONT_SMALL = ("Segoe UI", 9)
FONT_BUTTON = ("Segoe UI", 12, "bold")
FONT_TAB = ("Segoe UI", 11, "bold")
COLOR_START = "#2563EB"
COLOR_CANCEL = "#B91C1C"
COLOR_TAB_ACTIVE = "#1E40AF"
COLOR_TAB_INACTIVE = "#E5E7EB"
TAB_WORD, TAB_PDF = 0, 1
KIND_LABEL = {"word": "Word", "pdf": "PDF"}
STATUS_LABEL = {ST_WAIT: "wartet", ST_RUN: "läuft …", ST_OK: "✓ fertig", ST_NOTE: "✓ mit Hinweis",
                ST_ERROR: "✗ Fehler", ST_SKIP: "– übersprungen"}
STATUS_ICON = {ST_OK: "✓", ST_NOTE: "⚠", ST_ERROR: "✗", ST_SKIP: "–"}
STATUS_COLOR = {ST_OK: "#15803D", ST_NOTE: "#B45309", ST_ERROR: "#B91C1C", ST_SKIP: "#6B7280"}


# --------------------------------------------------------------------------
# Drag & Drop aus dem Explorer
# --------------------------------------------------------------------------

def enable_native_file_drop(widget, on_files):
    """Nimmt Dateien aus dem Explorer per WM_DROPFILES an (Windows, ohne Zusatzpaket).

    Anders als OLE-Drag & Drop (tkinterdnd2) lässt sich WM_DROPFILES auch dann
    freigeben, wenn das Tool als Administrator läuft und der Explorer nicht.
    `on_files` wird mit einer Liste von Pfaden aufgerufen, direkt aus der
    Fensterprozedur: dort nur Daten ablegen, keine Tk-Aufrufe.
    """
    import ctypes
    from ctypes import wintypes

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    shell32 = ctypes.WinDLL("shell32")
    WM_DROPFILES, WM_COPYDATA, WM_COPYGLOBALDATA = 0x0233, 0x004A, 0x0049
    GWLP_WNDPROC = -4
    LRESULT = ctypes.c_ssize_t
    WNDPROC = ctypes.WINFUNCTYPE(LRESULT, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)

    set_proc = getattr(user32, "SetWindowLongPtrW", None) or user32.SetWindowLongW
    set_proc.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
    set_proc.restype = ctypes.c_void_p
    user32.CallWindowProcW.argtypes = [ctypes.c_void_p, wintypes.HWND, wintypes.UINT,
                                       wintypes.WPARAM, wintypes.LPARAM]
    user32.CallWindowProcW.restype = LRESULT
    shell32.DragQueryFileW.argtypes = [ctypes.c_void_p, wintypes.UINT, wintypes.LPWSTR, wintypes.UINT]
    shell32.DragQueryFileW.restype = wintypes.UINT
    shell32.DragFinish.argtypes = [ctypes.c_void_p]
    shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]

    widget.update_idletasks()
    hwnd = widget.winfo_id()

    # Als Administrator blockiert Windows diese Nachrichten vom Explorer: ausdrücklich freigeben
    change_filter = getattr(user32, "ChangeWindowMessageFilterEx", None)
    if change_filter is not None:
        change_filter.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.DWORD, ctypes.c_void_p]
        for message in (WM_DROPFILES, WM_COPYDATA, WM_COPYGLOBALDATA):
            change_filter(hwnd, message, 1, None)  # 1 = MSGFLT_ALLOW

    state = {"old": None}

    def window_proc(h, message, wparam, lparam):
        if message == WM_DROPFILES:
            try:
                count = shell32.DragQueryFileW(wparam, 0xFFFFFFFF, None, 0)
                paths = []
                for index in range(count):
                    length = shell32.DragQueryFileW(wparam, index, None, 0)
                    buffer = ctypes.create_unicode_buffer(length + 1)
                    shell32.DragQueryFileW(wparam, index, buffer, length + 1)
                    paths.append(buffer.value)
                on_files(paths)
            finally:
                shell32.DragFinish(wparam)
            return 0
        return user32.CallWindowProcW(state["old"], h, message, wparam, lparam)

    callback = WNDPROC(window_proc)
    state["old"] = set_proc(hwnd, GWLP_WNDPROC, ctypes.cast(callback, ctypes.c_void_p))
    if not state["old"]:
        raise OSError(f"Fensterprozedur konnte nicht ersetzt werden (Fehler {ctypes.get_last_error()}).")
    shell32.DragAcceptFiles(hwnd, True)
    widget._native_drop_callback = callback  # Referenz halten, sonst räumt Python sie weg


# --------------------------------------------------------------------------
# Dialoge
# --------------------------------------------------------------------------

def _place_near(win, parent):
    win.update_idletasks()
    win.geometry(f"+{parent.winfo_rootx() + 40}+{parent.winfo_rooty() + 80}")


def ask_choice(parent, title, text, choices, checkbox=None):
    """Dialog mit frei beschrifteten Buttons. Gibt (Schlüssel oder None, Checkbox-Wert) zurück."""
    win = tk.Toplevel(parent)
    win.title(title)
    win.transient(parent)
    win.resizable(False, False)
    tk.Label(win, text=text, justify="left", wraplength=460, font=FONT, padx=16, pady=14).pack(anchor="w")
    remember = tk.BooleanVar(value=False)
    if checkbox:
        tk.Checkbutton(win, text=checkbox, variable=remember, font=FONT).pack(anchor="w", padx=12)
    buttons = tk.Frame(win)
    buttons.pack(pady=12, padx=16)
    answer = {"value": None}

    def choose(key):
        answer["value"] = key
        win.destroy()

    for key, label in choices:
        tk.Button(buttons, text=label, font=FONT, padx=8, command=lambda k=key: choose(k)).pack(side="left", padx=4)
    _place_near(win, parent)
    win.grab_set()
    parent.wait_window(win)
    return answer["value"], remember.get()


class ToolTip:
    """Kurze Erklärung beim Überfahren mit der Maus."""

    def __init__(self, widget, text, delay=600):
        self.widget, self.text, self.delay = widget, text, delay
        self._job = None
        self._win = None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<ButtonPress>", self._hide, add="+")

    def _schedule(self, event=None):
        self._hide()
        self._job = self.widget.after(self.delay, self._show)

    def _show(self):
        self._job = None
        x = self.widget.winfo_rootx() + 12
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        self._win = win = tk.Toplevel(self.widget)
        win.wm_overrideredirect(True)
        win.wm_geometry(f"+{x}+{y}")
        tk.Label(win, text=self.text, justify="left", wraplength=340, bg="#FFFFE0", relief="solid",
                 bd=1, font=FONT_SMALL, padx=6, pady=4).pack()

    def _hide(self, event=None):
        if self._job:
            self.widget.after_cancel(self._job)
            self._job = None
        if self._win is not None:
            self._win.destroy()
            self._win = None


class BatchContext:
    """Verbindung zwischen Hintergrund-Thread und Oberfläche (nur über eine Queue)."""

    def __init__(self, events: queue.Queue):
        self.events = events
        self.cancel = threading.Event()
        self._hidden_choice = None

    def started(self, index):
        self.events.put(("started", index))

    def finished(self, index, status, text):
        self.events.put(("finished", index, status, text))

    def ask_hidden(self, path, comments, revisions):
        if self._hidden_choice:
            return self._hidden_choice
        reply = queue.Queue()
        self.events.put(("ask_hidden", path, comments, revisions, reply))
        choice, for_all = reply.get()
        if for_all:
            self._hidden_choice = choice
        return choice


# --------------------------------------------------------------------------
# Hauptfenster
# --------------------------------------------------------------------------

# Mindestzahl sichtbarer Zeilen in der Dateiliste (bestimmt die Mindesthöhe des Fensters)
MIN_LIST_ROWS = 2
DEFAULT_LIST_ROWS = 8


class App:
    def __init__(self, root):
        self.root = root
        self.settings = core.load_settings()
        self.events = queue.Queue()
        self.items = {}          # iid -> {"path", "kind", "status", "text", "target"}
        self.ctx = None          # laufender Stapel
        self.jobs = []           # [(iid, quelle, ziel)]
        self.close_when_done = False
        self._tab = TAB_WORD
        self._dropped = []       # von der Fensterprozedur abgelegte Pfade
        self.dnd_mode = "nicht verfügbar"
        self._build_ui()
        self._load_into_ui()
        self._apply_minsize()
        self._setup_drop()
        self._update_running = False
        # Reste eines früheren Updates wegräumen; die alte EXE kann kurz noch gesperrt sein
        for delay in (3000, 20000):
            self.root.after(delay, updater.cleanup)
        self.root.after(2500, self._auto_update_check)

    # ---- Aufbau --------------------------------------------------------
    def _build_ui(self):
        root = self.root
        root.title(f"{APP_NAME} v{VERSION}")
        root.minsize(560, 640)
        try:
            root.iconbitmap(core.resource_path("PDFTools.ico"))
        except tk.TclError:
            pass
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        style = ttk.Style()
        style.configure("Treeview", font=FONT_SMALL, rowheight=22)

        self._build_menu()
        self._build_logo()

        # Unterer Bereich zuerst packen, damit er beim Verkleinern sichtbar bleibt
        bottom = tk.Frame(root)
        bottom.pack(side="bottom", fill="x", padx=10, pady=(4, 10))
        self.start_button = tk.Button(bottom, font=FONT_BUTTON, fg="white", bg=COLOR_START, bd=2,
                                      disabledforeground="#E5E7EB", activebackground="#1D4ED8",
                                      activeforeground="white", command=self.on_start)
        self.start_button.pack(fill="x", ipady=4)
        self.progress = ttk.Progressbar(bottom, mode="determinate")
        self.progress.pack(fill="x", pady=(6, 0))
        self.status_var = tk.StringVar(value="Bereit.")
        tk.Label(bottom, textvariable=self.status_var, font=FONT_SMALL, anchor="w").pack(fill="x")

        self._build_output()
        self._build_tabs()
        self._build_file_list()

    def _build_logo(self):
        """Weißes Band über die volle Breite mit dem Logo in Originalgröße.

        Ein Logo wird nie vergrößert (das macht es unscharf). Ist hla.png breiter
        als das Fenster, wird es mit Pillow sauber verkleinert.
        """
        self._logo_source = None
        self._logo_width = 0
        self._logo_job = None
        self.logo_label = tk.Label(self.root, bg="white", bd=0, highlightthickness=0, pady=6)
        self.logo_label.pack(fill="x", padx=10, pady=(8, 4))
        path = core.resource_path("hla.png")
        try:
            image = tk.PhotoImage(file=path)
            self.logo_label.config(image=image)
            self.logo_label.image = image
            if Image is not None:
                self._logo_source = Image.open(path).convert("RGBA")
                self.logo_label.bind("<Configure>", self._schedule_logo)
        except (OSError, tk.TclError):
            self.logo_label.pack_forget()

    def _schedule_logo(self, event=None):
        if self._logo_job:
            self.root.after_cancel(self._logo_job)
        self._logo_job = self.root.after(80, self._render_logo)

    def _render_logo(self):
        self._logo_job = None
        source = self._logo_source
        if source is None:
            return
        available = self.logo_label.winfo_width() - 20
        width = min(available, source.width)  # nie vergrößern
        if width < 50 or width == self._logo_width:
            return
        self._logo_width = width
        if width == source.width:
            image = ImageTk.PhotoImage(source)
        else:
            image = ImageTk.PhotoImage(source.resize((width, round(source.height * width / source.width)),
                                                     Image.LANCZOS))
        self.logo_label.config(image=image)
        self.logo_label.image = image

    def _setup_drop(self):
        """Windows-eigene Ablage bevorzugen, tkinterdnd2 nur als Reserve."""
        errors = []
        if os.name == "nt":
            try:
                enable_native_file_drop(self.root, self._dropped.append)
                self.dnd_mode = "aktiv (Windows)"
                self.root.after(200, self._poll_drops)
                return
            except Exception as exc:
                errors.append(f"Windows: {exc}")
        if TkinterDnD is not None:
            try:
                TkinterDnD._require(self.root)
                for widget in (self.root, self.tree):
                    widget.drop_target_register(DND_FILES)
                    widget.dnd_bind("<<Drop>>", self.on_drop)
                self.dnd_mode = "aktiv (tkinterdnd2)"
                return
            except Exception as exc:
                errors.append(f"tkinterdnd2: {exc}")
        self.dnd_mode = "nicht verfügbar" + (f" ({'; '.join(errors)})" if errors else "")
        self.placeholder.config(text="Klicken, um Dateien auszuwählen,\n"
                                     "oder „Ordner …“ verwenden")

    def _poll_drops(self):
        if self._dropped:
            batches, self._dropped[:] = list(self._dropped), []
            for paths in batches:
                self.add_paths(paths)
        self.root.after(200, self._poll_drops)

    def _build_menu(self):
        menubar = tk.Menu(self.root)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Dateien hinzufügen …", accelerator="Strg+O", command=self.add_files_dialog)
        file_menu.add_command(label="Ordner hinzufügen …", accelerator="Strg+Umschalt+O",
                              command=self.add_folder_dialog)
        file_menu.add_command(label="Erfolgreiche aus der Liste entfernen", command=self.remove_done)
        file_menu.add_command(label="Liste leeren", command=self.clear_list)
        file_menu.add_separator()
        file_menu.add_command(label="Starten", accelerator="Strg+Enter", command=self.start_if_idle)
        file_menu.add_separator()
        file_menu.add_command(label="Beenden", command=self.on_close)
        menubar.add_cascade(label="Datei", menu=file_menu)

        extras = tk.Menu(menubar, tearoff=0)
        path = core.sendto_shortcut_path()
        self.sendto_var = tk.BooleanVar(value=bool(path and os.path.exists(path)))
        extras.add_checkbutton(label="Im Explorer unter „Senden an“ anzeigen", variable=self.sendto_var,
                               command=self.toggle_sendto, state="normal" if path else "disabled")
        self.update_check_var = tk.BooleanVar(value=self.settings["update_check"])
        extras.add_checkbutton(label="Beim Start nach Updates suchen", variable=self.update_check_var,
                               command=self.toggle_update_check)
        menubar.add_cascade(label="Extras", menu=extras)

        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="Nach Updates suchen …", command=self.check_updates_manual)
        help_menu.add_separator()
        help_menu.add_command(label=f"Über {APP_NAME} …", accelerator="F1", command=self.show_info)
        menubar.add_cascade(label="Hilfe", menu=help_menu)
        self.root.config(menu=menubar)

        # Tastenkürzel
        self.root.bind("<Control-o>", lambda e: self.add_files_dialog())
        self.root.bind("<Control-O>", lambda e: self.add_folder_dialog())  # mit Umschalt
        self.root.bind("<Control-Return>", lambda e: self.start_if_idle())
        self.root.bind("<F1>", lambda e: self.show_info())

    def _build_file_list(self):
        frame = tk.LabelFrame(self.root, text=" Dateien ", font=FONT)
        frame.pack(side="top", fill="both", expand=True, padx=10, pady=4)

        buttons = tk.Frame(frame)
        buttons.pack(side="bottom", fill="x", padx=6, pady=(2, 6))
        self.list_buttons = []
        for text, command in (("Dateien …", self.add_files_dialog), ("Ordner …", self.add_folder_dialog),
                              ("Entfernen", self.remove_selected), ("Liste leeren", self.clear_list)):
            button = tk.Button(buttons, text=text, font=FONT_SMALL, command=command, padx=6)
            button.pack(side="left", padx=(0, 4))
            self.list_buttons.append(button)
        self.recursive_var = tk.BooleanVar()
        self.recursive_var_widget = tk.Checkbutton(buttons, text="Unterordner einbeziehen",
                                                   variable=self.recursive_var, font=FONT_SMALL)
        self.recursive_var_widget.pack(side="right")

        self.drop_hint = tk.Label(frame, text="Doppelklick: Details · Rechtsklick: weitere Aktionen · "
                                              "Entf: aus der Liste entfernen",
                                  font=FONT_SMALL, fg="#6B7280", anchor="w")
        self.drop_hint.pack(side="bottom", fill="x", padx=6)

        list_frame = tk.Frame(frame)
        list_frame.pack(fill="both", expand=True, padx=6, pady=(4, 0))
        columns = ("name", "kind", "status", "folder")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=MIN_LIST_ROWS,
                                 selectmode="extended")
        for col, text, width, stretch in (("name", "Datei", 190, True), ("kind", "Art", 50, False),
                                          ("status", "Status", 105, False), ("folder", "Ordner", 160, True)):
            self.tree.heading(col, text=text)
            self.tree.column(col, width=width, stretch=stretch, anchor="w")
        for status, color in STATUS_COLOR.items():
            self.tree.tag_configure(status, foreground=color)
        self.tree.tag_configure("inactive", foreground="#9CA3AF")
        scroll = ttk.Scrollbar(list_frame, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.tree.bind("<Delete>", lambda e: self.remove_selected())
        self.tree.bind("<Double-1>", self.show_item_details)
        self.tree.bind("<Button-3>", self.show_context_menu)
        self.tree.bind("<Control-a>", lambda e: self.tree.selection_set(self.tree.get_children()))
        ToolTip(self.recursive_var_widget, "Beim Hinzufügen eines Ordners auch alle Unterordner durchsuchen. "
                                           "Der Zielunterordner und bereits erzeugte Dateien (mit Namenszusatz) "
                                           "werden dabei ausgelassen.")

        # Platzhalter in der leeren Liste, Klick öffnet die Dateiauswahl
        self.placeholder = tk.Label(list_frame, text="Dateien oder Ordner hierher ziehen\n"
                                                     "oder hier klicken, um Dateien auszuwählen",
                                    font=("Segoe UI", 11), fg="#9CA3AF", bg="white", cursor="hand2")
        self.placeholder.bind("<Button-1>", lambda e: self.add_files_dialog())
        # Beim ersten Anzeigen/Größenändern neu ausrichten (vorher lässt sich der Kopf nicht messen)
        self.tree.bind("<Configure>", lambda e: self.placeholder.winfo_manager() and self._place_placeholder(),
                       add="+")

        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="Original öffnen", command=lambda: self._open_selected("path"))
        self.context_menu.add_command(label="Ergebnis öffnen", command=lambda: self._open_selected("target"))
        self.context_menu.add_command(label="Ordner öffnen", command=lambda: self._open_selected("folder"))
        self.context_menu.add_separator()
        self.context_menu.add_command(label="Aus der Liste entfernen", command=self.remove_selected)
        self.context_menu.add_command(label="Erfolgreiche aus der Liste entfernen", command=self.remove_done)

    def _build_tabs(self):
        """Zwei deutlich unterscheidbare Reiter: aktiver blau, darunter blau umrandeter Inhalt."""
        container = tk.Frame(self.root)
        container.pack(side="bottom", fill="x", padx=10, pady=(8, 4))
        bar = tk.Frame(container)
        bar.pack(fill="x")
        self.tab_body = tk.Frame(container, highlightthickness=2, highlightbackground=COLOR_TAB_ACTIVE,
                                 highlightcolor=COLOR_TAB_ACTIVE, bd=0)
        self.tab_body.pack(fill="x")
        self.tab_body.grid_columnconfigure(0, weight=1)
        self.tab_buttons = []
        for index, text in enumerate(("PDF aus Word erzeugen", "PDF bearbeiten")):
            button = tk.Button(bar, text=text, font=FONT_TAB, relief="flat", bd=0, pady=7, cursor="hand2",
                               command=lambda i=index: self.select_tab(i))
            button.pack(side="left", fill="x", expand=True, padx=(0, 2) if index == 0 else 0)
            self.tab_buttons.append(button)
        self.tab_pages = []

        # Reiter 1: Word -> PDF
        # Beide Seiten liegen in derselben Zelle: der Bereich ist so hoch wie die größere
        # Seite, beim Umschalten springt nichts
        word = tk.Frame(self.tab_body, padx=10, pady=8)
        word.grid(row=0, column=0, sticky="nsew")
        self.tab_pages.append(word)
        self.clean_var = tk.BooleanVar()
        clean = tk.Checkbutton(word, text="Kommentare löschen, Änderungen annehmen und Nachverfolgung beenden",
                               variable=self.clean_var, font=FONT)
        clean.grid(row=0, column=0, columnspan=3, sticky="w")
        ToolTip(clean, "Wirkt nur auf das PDF. Das Word-Dokument selbst wird nicht verändert.")
        tk.Label(word, text="Ist das aus, fragt das Tool bei Dokumenten mit Kommentaren nach.",
                 font=FONT_SMALL, fg="#6B7280").grid(row=1, column=0, columnspan=3, sticky="w", padx=(22, 0))
        tk.Label(word, text="Autor im PDF:", font=FONT).grid(row=2, column=0, sticky="w", pady=(8, 0))
        self.props_var = tk.StringVar(value=core.PROPS_KEEP)
        props_menu = self._combobox(word, self.props_var, core.PROPS_MODES, 20)
        props_menu.grid(row=2, column=1, sticky="w", padx=6, pady=(8, 0))
        ToolTip(props_menu, "Welcher Autor in den Dokumenteigenschaften des PDF steht. "
                            "Bei „Entfernen“ und „Festlegen“ werden auch Titel, Thema, Stichwörter, "
                            "Anwendung und PDF-Produzent entfernt.")
        self.author_var = tk.StringVar()
        self.author_entry = tk.Entry(word, textvariable=self.author_var, font=FONT, width=24)
        self.author_entry.grid(row=2, column=2, sticky="we", pady=(8, 0))
        word.grid_columnconfigure(2, weight=1)

        # Reiter 2: PDF bearbeiten
        pdf = tk.Frame(self.tab_body, padx=10, pady=8)
        pdf.grid(row=0, column=0, sticky="nsew")
        self.tab_pages.append(pdf)
        tk.Label(pdf, text="Bearbeitung:", font=FONT).grid(row=0, column=0, sticky="w")
        self.mode_var = tk.StringVar(value=core.MODE_STRIP)
        mode_menu = self._combobox(pdf, self.mode_var, core.PDF_MODES, 26)
        mode_menu.grid(row=0, column=1, sticky="w", padx=6)
        self.mode_hint = tk.Label(pdf, font=FONT_SMALL, fg="#6B7280", justify="left", wraplength=480)
        self.mode_hint.grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 0))

    def _build_output(self):
        frame = tk.LabelFrame(self.root, text=" Ausgabe ", font=FONT)
        frame.pack(side="bottom", fill="x", padx=10, pady=4)
        self.output_frame = frame
        frame.grid_columnconfigure(2, weight=1)

        self.watermark_on = tk.BooleanVar()
        watermark = tk.Checkbutton(frame, text="Wasserzeichen:", variable=self.watermark_on, font=FONT,
                                   command=self._refresh_view)
        watermark.grid(row=0, column=0, sticky="w", padx=4, pady=3)
        ToolTip(watermark, "Hellgrauer Text diagonal hinter dem Seiteninhalt. Bleibt PDF/A-tauglich und wird "
                           "von Screenreadern nicht vorgelesen. Bilder können ihn verdecken.")
        self.watermark_text = tk.StringVar()
        self.watermark_entry = tk.Entry(frame, textvariable=self.watermark_text, font=FONT)
        self.watermark_entry.grid(row=0, column=1, columnspan=3, sticky="we", padx=(0, 6))

        tk.Label(frame, text="Speichern:", font=FONT).grid(row=1, column=0, sticky="w", padx=6, pady=3)
        self.out_mode = tk.StringVar(value=OUT_SAME)
        out_menu = self._combobox(frame, self.out_mode, core.OUT_MODES, 26)
        out_menu.grid(row=1, column=1, sticky="w")
        self.subfolder_var = tk.StringVar()
        self.fixed_var = tk.StringVar()
        self.out_entry = tk.Entry(frame, font=FONT)
        self.out_entry.grid(row=1, column=2, sticky="we", padx=4)
        self.browse_button = tk.Button(frame, text="…", font=FONT_SMALL, width=3, command=self.choose_fixed_folder)
        self.browse_button.grid(row=1, column=3, padx=(0, 6))

        tk.Label(frame, text="Namenszusatz:", font=FONT).grid(row=2, column=0, sticky="w", padx=6, pady=(3, 6))
        self.suffix_var = tk.StringVar()
        suffix_entry = tk.Entry(frame, textvariable=self.suffix_var, font=FONT, width=27)
        suffix_entry.grid(row=2, column=1, sticky="w", pady=(3, 0))
        ToolTip(suffix_entry, f"Wird an den Dateinamen angehängt. {core.DATE_PLACEHOLDER} wird durch das "
                              "heutige Datum ersetzt. Leer = gleicher Name; im Reiter „PDF bearbeiten“ "
                              "wird dann das Original überschrieben.")
        self.suffix_preview = tk.Label(frame, font=FONT_SMALL, fg="#6B7280", anchor="w")
        self.suffix_preview.grid(row=2, column=2, columnspan=2, sticky="w", padx=4, pady=(3, 0))
        tk.Label(frame, text=f"{core.DATE_PLACEHOLDER} wird durch das heutige Datum (JJMMTT) ersetzt, "
                             "leer = gleicher Name wie das Original",
                 font=FONT_SMALL, fg="#6B7280").grid(row=3, column=0, columnspan=4, sticky="w", padx=6, pady=(0, 6))
        self.suffix_var.trace_add("write", lambda *a: self._update_suffix_preview())

    def _combobox(self, parent, variable, values, width):
        box = ttk.Combobox(parent, textvariable=variable, values=list(values), state="readonly",
                           width=width, font=FONT)
        box.bind("<<ComboboxSelected>>", lambda e: (box.selection_clear(), self._refresh_view()))
        self.comboboxes = getattr(self, "comboboxes", []) + [box]
        return box

    def _set_inputs_enabled(self, enabled):
        """Während der Verarbeitung Einstellungen sperren, danach wiederherstellen."""
        for box in getattr(self, "comboboxes", []):
            box.config(state="readonly" if enabled else "disabled")
        for widget in self.tab_buttons + self.list_buttons:
            widget.config(state="normal" if enabled else "disabled")
        for frame in self.tab_pages + [self.output_frame]:
            for child in frame.winfo_children():
                if isinstance(child, (tk.Entry, tk.Checkbutton, tk.Button)):
                    child.config(state="normal" if enabled else "disabled")
        if enabled:
            self._refresh_view()  # abhängige Felder wieder richtig (de)aktivieren

    def _apply_minsize(self):
        """Mindestgröße so setzen, dass die Dateiliste immer mindestens MIN_LIST_ROWS Zeilen zeigt."""
        root = self.root
        root.update_idletasks()
        min_w, min_h = max(560, root.winfo_reqwidth()), root.winfo_reqheight()
        root.minsize(min_w, min_h)
        try:
            if root.state() == "normal" and root.winfo_height() > 1 and root.winfo_height() < min_h:
                root.geometry(f"{max(root.winfo_width(), min_w)}x{min_h}")
        except tk.TclError:
            pass

    def _heading_height(self):
        """Höhe der Spaltenköpfe der Dateiliste in Pixeln (gemessen, da abhängig von Schrift/DPI)."""
        self.tree.update_idletasks()
        top = None
        for y in range(0, 120):
            region = self.tree.identify_region(20, y)
            if region == "heading":
                top = y
            elif top is not None:
                return y
        return 26

    def _place_placeholder(self):
        """Hinweis in der leeren Liste unterhalb der Spaltenköpfe, damit diese sichtbar bleiben."""
        header = self._heading_height()
        self.placeholder.place(in_=self.tree, x=1, y=header, relwidth=1, width=-2,
                               relheight=1, height=-header - 1)

    def _restore_geometry(self):
        geometry = self.settings.get("geometry", "")
        match = re.fullmatch(r"(\d+)x(\d+)\+(-?\d+)\+(-?\d+)", geometry)
        self.root.update_idletasks()
        min_h = self.root.winfo_reqheight()
        if not match:
            # Standardgröße: Platz für DEFAULT_LIST_ROWS Zeilen in der Dateiliste
            extra = (DEFAULT_LIST_ROWS - MIN_LIST_ROWS) * 22
            self.root.geometry(f"{max(560, self.root.winfo_reqwidth())}x{min_h + extra}")
            return
        width, height, x, y = map(int, match.groups())
        height = max(height, min_h)
        # nur übernehmen, wenn das Fenster sichtbar auf dem Bildschirm liegt (z. B. Monitor abgesteckt)
        if 0 <= x < self.root.winfo_screenwidth() - 100 and 0 <= y < self.root.winfo_screenheight() - 100:
            self.root.geometry(f"{width}x{height}+{x}+{y}")

    # ---- Einstellungen -------------------------------------------------
    def _load_into_ui(self):
        s = self.settings
        self.recursive_var.set(s["recursive"])
        self.clean_var.set(s["clean"])
        self.props_var.set(s["props_mode"] if s["props_mode"] in core.PROPS_MODES else core.PROPS_KEEP)
        self.author_var.set(s["author"])
        self.mode_var.set(s["pdf_mode"] if s["pdf_mode"] in core.PDF_MODES else core.MODE_STRIP)
        self.watermark_on.set(s["watermark_on"])
        self.watermark_text.set(s["watermark_text"])
        self.out_mode.set(s["out_mode"] if s["out_mode"] in core.OUT_MODES else OUT_SAME)
        self.subfolder_var.set(s["subfolder"])
        self.fixed_var.set(s["fixed_folder"])
        self.suffix_var.set(s["suffix"])
        self.watermark_text.trace_add("write", lambda *a: self._update_start_button())
        for variable in (self.out_mode, self.subfolder_var):
            variable.trace_add("write", lambda *a: self._update_suffix_preview())
        self.select_tab(TAB_PDF if s["tab"] == TAB_PDF else TAB_WORD)
        self._restore_geometry()

    def _store_settings(self):
        self.settings.update(
            tab=self.current_tab(), recursive=self.recursive_var.get(), clean=self.clean_var.get(),
            props_mode=self.props_var.get(), author=self.author_var.get(), pdf_mode=self.mode_var.get(),
            watermark_on=self.watermark_on.get(), watermark_text=self.watermark_text.get(),
            out_mode=self.out_mode.get(), subfolder=self.subfolder_var.get(),
            fixed_folder=self.fixed_var.get(), suffix=self.suffix_var.get(),
            update_check=self.update_check_var.get(),
        )
        try:
            if self.root.state() == "normal":
                self.settings["geometry"] = self.root.winfo_geometry()
        except tk.TclError:
            pass
        core.save_settings(self.settings)

    # ---- Anzeige aktualisieren -----------------------------------------
    def select_tab(self, index):
        self._tab = index
        for i, (button, page) in enumerate(zip(self.tab_buttons, self.tab_pages)):
            if i == index:
                button.config(bg=COLOR_TAB_ACTIVE, fg="white", activebackground=COLOR_TAB_ACTIVE,
                              activeforeground="white")
                page.tkraise()
            else:
                button.config(bg=COLOR_TAB_INACTIVE, fg="#374151", activebackground="#D1D5DB",
                              activeforeground="#111827")
        self._refresh_view()

    def current_tab(self):
        return self._tab

    def current_kind(self):
        return "word" if self.current_tab() == TAB_WORD else "pdf"

    def _refresh_view(self):
        self.author_entry.config(state="normal" if self.props_var.get() == PROPS_SET else "disabled")
        self.watermark_entry.config(state="normal" if self.watermark_on.get() else "disabled")

        mode = self.out_mode.get()
        if mode in (OUT_SUB, OUT_FIXED):
            variable = self.subfolder_var if mode == OUT_SUB else self.fixed_var
            self.out_entry.config(textvariable=variable, state="normal")
        else:
            self.out_entry.config(textvariable="", state="normal")
            self.out_entry.delete(0, "end")
            self.out_entry.config(state="disabled")
        self.browse_button.config(state="normal" if mode == OUT_FIXED else "disabled")

        hints = {
            core.MODE_STRIP: "Entfernt Autor, Software, Datumsangaben und XMP-Metadaten. "
                             "Lesezeichen, Links und Tags bleiben erhalten.",
            MODE_BLISTA: "Macht PDF/A-1b (Ghostscript erforderlich), ohne die Barrierefreiheit zu opfern: "
                         "PDF/A bleibt unverändert, Dateien mit Tags werden übersprungen.",
            MODE_NONE: "Fügt nur das Wasserzeichen hinzu (unten unter „Ausgabe“ einschalten).",
        }
        self.mode_hint.config(text=hints.get(self.mode_var.get(), ""))

        if not self.ctx:
            kind = self.current_kind()
            for iid, item in self.items.items():
                if item["kind"] != kind:
                    tags = ["inactive"]
                else:
                    tags = [item["status"]] if item["status"] in STATUS_COLOR else []
                self.tree.item(iid, tags=tags)
        self._update_start_button()

    def _update_suffix_preview(self):
        """Zeigt am Beispiel der ersten passenden Datei, wohin gespeichert wird."""
        suffix = core.expand_suffix(self.suffix_var.get())
        bad = core.INVALID_NAME_CHARS & set(suffix)
        if bad:
            self.suffix_preview.config(text="unzulässige Zeichen: " + " ".join(sorted(bad)), fg="#B91C1C")
            return
        example = next((item["path"] for iid in self.tree.get_children()
                        for item in [self.items[iid]] if item["kind"] == self.current_kind()), None)
        name = os.path.splitext(os.path.basename(example))[0] if example else "Bericht"
        if len(name) > 28:
            name = name[:12] + "…" + name[-12:]
        where = {OUT_SUB: f"{self.subfolder_var.get().strip() or '?'}\\", OUT_FIXED: "…\\"}.get(
            self.out_mode.get(), "")
        self.suffix_preview.config(text=f"→ {where}{name}{suffix}.pdf", fg="#6B7280")

    def _update_start_button(self):
        if self.ctx:
            return
        count = sum(1 for item in self.items.values() if item["kind"] == self.current_kind())
        if self.current_tab() == TAB_WORD:
            text = f"{count} Word-Datei(en) in PDF umwandeln"
        else:
            text = f"{count} PDF bearbeiten"
        nothing_to_do = (self.current_tab() == TAB_PDF and self.mode_var.get() == MODE_NONE
                         and not self.watermark_on.get())
        if self.items:
            self.placeholder.place_forget()
        else:
            self._place_placeholder()
        self._update_suffix_preview()
        if count == 0 and self.items:
            text = ("Keine Word-Dateien in der Liste" if self.current_tab() == TAB_WORD
                    else "Keine PDF in der Liste")
        elif count == 0:
            text = "Zuerst Dateien hinzufügen"
        elif nothing_to_do:
            text = "Bitte Wasserzeichen einschalten"
        self.start_button.config(text=text, bg=COLOR_START,
                                 state="normal" if count and not nothing_to_do else "disabled")

    # ---- Dateiliste ----------------------------------------------------
    def add_paths(self, paths):
        if self.ctx:
            self.status_var.set("Während der Verarbeitung können keine Dateien hinzugefügt werden.")
            return
        skip_dirs = [self.subfolder_var.get()] if self.out_mode.get() == OUT_SUB else []
        found, ignored, outputs = core.collect_files(paths, self.recursive_var.get(), skip_dirs,
                                                     core.output_name_pattern(self.suffix_var.get()))
        known = {os.path.normcase(item["path"]) for item in self.items.values()}
        added = {"word": 0, "pdf": 0}
        for path, kind in found:
            if os.path.normcase(path) in known:
                continue
            known.add(os.path.normcase(path))
            iid = self.tree.insert("", "end", values=(os.path.basename(path), KIND_LABEL[kind], "",
                                                      os.path.dirname(path)))
            self.items[iid] = {"path": path, "kind": kind, "status": None, "text": "", "target": None}
            added[kind] += 1

        # passenden Reiter wählen, wenn nur eine Art hinzukam
        if added["word"] and not added["pdf"]:
            self.select_tab(TAB_WORD)
        elif added["pdf"] and not added["word"]:
            self.select_tab(TAB_PDF)
        message = f"{added['word']} Word-Datei(en) und {added['pdf']} PDF hinzugefügt."
        if outputs:
            message += f" {outputs} bereits erzeugte Datei(en) ausgelassen."
        if ignored:
            message += f" {ignored} nicht unterstützte Datei(en) ignoriert."
        self.status_var.set(message)
        if paths:
            first = paths[0]
            self.settings["last_dir"] = first if os.path.isdir(first) else os.path.dirname(first)
        self._refresh_view()

    def on_drop(self, event):
        self.add_paths(list(self.root.tk.splitlist(event.data)))
        return event.action

    def add_files_dialog(self):
        files = filedialog.askopenfilenames(
            title="Dateien hinzufügen", initialdir=self.settings["last_dir"] or None,
            filetypes=[("Word und PDF", "*.docx *.pdf"), ("Word-Dokumente", "*.docx"),
                       ("PDF-Dokumente", "*.pdf")])
        if files:
            self.add_paths(list(files))

    def add_folder_dialog(self):
        folder = filedialog.askdirectory(title="Ordner hinzufügen", initialdir=self.settings["last_dir"] or None)
        if folder:
            self.add_paths([folder])

    def remove_selected(self):
        if self.ctx:
            return
        for iid in self.tree.selection():
            self.tree.delete(iid)
            self.items.pop(iid, None)
        self._update_start_button()

    def remove_done(self):
        if self.ctx:
            return
        for iid in [i for i, item in self.items.items() if item["status"] in (ST_OK, ST_NOTE)]:
            self.tree.delete(iid)
            self.items.pop(iid, None)
        self._update_start_button()

    def show_context_menu(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
        item = self.items[iid]
        has_result = bool(item["target"] and os.path.exists(item["target"]))
        self.context_menu.entryconfig("Ergebnis öffnen", state="normal" if has_result else "disabled")
        busy = "disabled" if self.ctx else "normal"
        self.context_menu.entryconfig("Aus der Liste entfernen", state=busy)
        self.context_menu.entryconfig("Erfolgreiche aus der Liste entfernen", state=busy)
        self.context_menu.tk_popup(event.x_root, event.y_root)

    def _open_selected(self, what):
        selection = self.tree.selection()
        if not selection:
            return
        item = self.items[selection[0]]
        if what == "folder":
            path = os.path.dirname(item["target"] if item["target"] and os.path.exists(item["target"])
                                   else item["path"])
        else:
            path = item[what]
        if path and os.path.exists(path):
            core.open_folder(path)

    def clear_list(self):
        if self.ctx:
            return
        self.tree.delete(*self.tree.get_children())
        self.items.clear()
        self.status_var.set("Bereit.")
        self._update_start_button()

    def _set_status(self, iid, status, text=None):
        item = self.items.get(iid)
        if not item:
            return
        item["status"] = status
        if text is not None:
            item["text"] = text
        self.tree.set(iid, "status", STATUS_LABEL.get(status, ""))
        self.tree.item(iid, tags=[status] if status in STATUS_COLOR else [])

    def show_item_details(self, event):
        iid = self.tree.identify_row(event.y)
        item = self.items.get(iid)
        if not item:
            return
        lines = [f"Datei: {item['path']}"]
        if item["target"]:
            lines.append(f"Ziel: {item['target']}")
        lines.append(f"Status: {STATUS_LABEL.get(item['status'], 'noch nicht verarbeitet')}")
        if item["text"]:
            lines += ["", item["text"]]
        show = messagebox.showerror if item["status"] == ST_ERROR else messagebox.showinfo
        show(os.path.basename(item["path"]), "\n".join(lines))

    def choose_fixed_folder(self):
        folder = filedialog.askdirectory(title="Zielordner wählen",
                                         initialdir=self.fixed_var.get() or self.settings["last_dir"] or None)
        if folder:
            self.fixed_var.set(os.path.normpath(folder))

    # ---- Start ---------------------------------------------------------
    def _output_options(self):
        return core.OutputOptions(mode=self.out_mode.get(), subfolder=self.subfolder_var.get(),
                                  fixed_folder=self.fixed_var.get(), suffix=self.suffix_var.get())

    def start_if_idle(self):
        """Für Menü und Tastenkürzel: nur starten, nie versehentlich abbrechen."""
        if not self.ctx and str(self.start_button.cget("state")) == "normal":
            self.on_start()

    def on_start(self):
        if self.ctx:
            return self._request_cancel()
        tab = self.current_tab()
        kind = self.current_kind()
        output = self._output_options()
        watermark = self.watermark_text.get().strip() if self.watermark_on.get() else ""
        try:
            output.validate()
            if self.watermark_on.get() and not watermark:
                raise ToolError("Bitte einen Text für das Wasserzeichen eingeben.")
            if watermark:
                core.Watermark(watermark)  # Schrift und Text früh prüfen
        except ToolError as exc:
            messagebox.showerror("Einstellungen prüfen", str(exc))
            return

        selected = [iid for iid in self.tree.get_children() if self.items[iid]["kind"] == kind]
        jobs = [(iid, self.items[iid]["path"], output.target_for(self.items[iid]["path"])) for iid in selected]
        pairs = [(src, dst) for _, src, dst in jobs]

        collisions = core.find_collisions(pairs)
        if collisions:
            messagebox.showerror("Gleiche Zieldateien",
                                 "Mehrere Dateien würden unter demselben Namen gespeichert:\n\n"
                                 + self._short_list(collisions)
                                 + "\n\nBitte einen anderen Speicherort oder Namenszusatz wählen.")
            return
        existing = [dst for src, dst in pairs if os.path.exists(dst) and not core.same_path(src, dst)]
        if existing and not messagebox.askyesno(
                "Dateien überschreiben?",
                f"{len(existing)} Datei(en) existieren bereits und werden überschrieben:\n\n"
                + self._short_list(existing) + "\n\nFortfahren?"):
            return

        if tab == TAB_WORD:
            if not self._ensure_word_closed():
                return
            opts = core.WordOptions(clean=self.clean_var.get(), props_mode=self.props_var.get(),
                                    author=self.author_var.get(), watermark=watermark)
            worker = core.run_word_batch
        else:
            opts = core.PdfOptions(mode=self.mode_var.get(), watermark=watermark)
            if opts.mode == MODE_BLISTA:
                opts.gs_exe = core.find_ghostscript()
                if not opts.gs_exe:
                    messagebox.showerror("Ghostscript fehlt",
                                         "Ghostscript wurde weder im PATH noch unter "
                                         "C:\\Program Files\\gs gefunden.\n\n"
                                         "Download: https://ghostscript.com/releases/")
                    return
                opts.icc_profile = self._get_icc_profile()
                if not opts.icc_profile:
                    return
            worker = core.run_pdf_batch

        self._store_settings()
        self.run_info = self._describe_run(tab, opts, output)
        self._run(jobs, worker, opts)

    def _get_icc_profile(self):
        for candidate in (self.settings["icc_profile"], core.WINDOWS_SRGB_PROFILE):
            if candidate and os.path.isfile(candidate):
                return candidate
        messagebox.showinfo("ICC-Profil benötigt",
                            "Für PDF/A wird ein sRGB-Farbprofil benötigt.\n"
                            "Bitte wählen Sie im nächsten Fenster eine .icc/.icm-Datei aus.")
        path = filedialog.askopenfilename(title="ICC-Farbprofil auswählen",
                                          filetypes=[("ICC-Profile", "*.icc *.icm")])
        if path:
            self.settings["icc_profile"] = path
        return path or None

    def _ensure_word_closed(self) -> bool:
        while core.word_pids():
            choice, _ = ask_choice(
                self.root, "Word ist geöffnet",
                "Damit die PDF fehlerfrei erzeugt werden, darf Word nicht parallel laufen.\n\n"
                "Bitte speichern Sie Ihre Dokumente, schließen Sie Word und klicken Sie auf "
                "„Erneut prüfen“.\n\n"
                "Ist kein Word-Fenster zu sehen, hängt noch ein unsichtbarer Word-Prozess. "
                "Dann „Word beenden“ wählen.",
                [("retry", "Erneut prüfen"), ("kill", "Word beenden"), ("cancel", "Abbrechen")])
            if choice == "kill":
                if messagebox.askyesno("Word beenden?",
                                       "Alle Word-Prozesse werden beendet.\n"
                                       "Nicht gespeicherte Änderungen gehen dabei verloren!\n\n"
                                       "Wirklich fortfahren?", icon="warning", default="no"):
                    core.stop_processes(core.word_pids())
            elif choice != "retry":
                return False
        return True

    # ---- Hintergrund-Verarbeitung -------------------------------------
    def _describe_run(self, tab, opts, output):
        """Kopfdaten fürs Protokoll: Aktion und die wirksamen Einstellungen."""
        rows = []
        if tab == TAB_WORD:
            rows.append(("Aktion", "PDF aus Word erzeugen"))
            rows.append(("Kommentare", "gelöscht, Änderungen angenommen" if opts.clean
                         else "nicht bereinigt (Rückfrage bei Bedarf)"))
            author = {core.PROPS_KEEP: "aus Word übernommen", core.PROPS_REMOVE: "entfernt"}.get(
                opts.props_mode, f"„{opts.author.strip()}“")
            rows.append(("Autor", author))
        else:
            rows.append(("Aktion", f"PDF bearbeiten – {opts.mode}"))
        rows.append(("Wasserzeichen", f"„{opts.watermark}“" if opts.watermark else "keins"))
        rows.append(("Namenszusatz", output.resolved_suffix or "keiner (gleicher Name)"))
        return {"rows": rows, "started": datetime.now(), "finished": None}

    def _run(self, jobs, worker, opts):
        self.jobs = jobs
        self.ctx = ctx = BatchContext(self.events)
        for iid, _, target in jobs:
            self.items[iid]["target"] = target
            self._set_status(iid, ST_WAIT, "")
        self.progress.config(maximum=max(len(jobs), 1), value=0)
        self.start_button.config(text="Abbrechen", bg=COLOR_CANCEL, state="normal")
        self._set_inputs_enabled(False)

        pairs = [(src, dst) for _, src, dst in jobs]

        def run():
            try:
                worker(pairs, opts, ctx)
            except Exception as exc:  # Fehler außerhalb einer einzelnen Datei
                self.events.put(("fatal", core.friendly_error(exc)))
            self.events.put(("done",))

        threading.Thread(target=run, daemon=True).start()
        self.root.after(100, self._poll)

    def _poll(self):
        try:
            while True:
                event = self.events.get_nowait()
                kind = event[0]
                if kind == "started":
                    iid, source, _ = self.jobs[event[1]]
                    self._set_status(iid, ST_RUN)
                    self.tree.see(iid)
                    self.status_var.set(f"Datei {event[1] + 1} von {len(self.jobs)}: {os.path.basename(source)}")
                elif kind == "finished":
                    _, index, status, text = event
                    self._set_status(self.jobs[index][0], status, text)
                    self.progress.config(value=index + 1)
                elif kind == "ask_hidden":
                    self._answer_hidden(*event[1:])
                elif kind == "fatal":
                    messagebox.showerror("Fehler", event[1])
                elif kind == "done":
                    self._finish()
                    return
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def _answer_hidden(self, path, comments, revisions, reply):
        choice, for_all = ask_choice(
            self.root, "Kommentare gefunden",
            f"„{os.path.basename(path)}“ enthält {comments} Kommentar(e) und "
            f"{revisions} nachverfolgte Änderung(en).\n\n"
            "Diese wären im PDF sichtbar. Wie soll verfahren werden?",
            [(core.HIDDEN_CLEAN, "Bereinigen"), (core.HIDDEN_KEEP, "Trotzdem so exportieren"),
             (core.HIDDEN_SKIP, "Überspringen")],
            checkbox="Für alle weiteren Dateien dieses Durchlaufs übernehmen")
        reply.put((choice or core.HIDDEN_SKIP, for_all and choice is not None))

    def _finish(self):
        self.run_info["finished"] = datetime.now()
        cancelled = self.ctx.cancel.is_set()
        self.ctx = None
        for iid, _, _ in self.jobs:
            if self.items.get(iid, {}).get("status") in (ST_WAIT, ST_RUN):
                self._set_status(iid, ST_SKIP, "Nicht verarbeitet (abgebrochen).")
        self._set_inputs_enabled(True)
        counts = {}
        for iid, _, _ in self.jobs:
            status = self.items.get(iid, {}).get("status")
            counts[status] = counts.get(status, 0) + 1
        done = counts.get(ST_OK, 0) + counts.get(ST_NOTE, 0)
        self.status_var.set(f"Fertig: {done} erfolgreich, {counts.get(ST_ERROR, 0)} Fehler, "
                            f"{counts.get(ST_SKIP, 0)} übersprungen.")
        if self.close_when_done:
            self.on_close()
            return
        self.show_summary(cancelled)

    def _request_cancel(self):
        self.ctx.cancel.set()
        self.start_button.config(text="Wird nach der aktuellen Datei abgebrochen …", state="disabled")

    def on_close(self):
        if self.ctx:
            if messagebox.askyesno("Verarbeitung läuft",
                                   "Die Verarbeitung läuft noch.\n"
                                   "Nach der aktuellen Datei abbrechen und das Programm beenden?"):
                self.close_when_done = True
                self._request_cancel()
            return
        self._store_settings()
        self.root.destroy()

    # ---- Ergebnis ------------------------------------------------------
    @staticmethod
    def _short_list(paths, limit=8):
        names = [os.path.basename(p) for p in paths[:limit]]
        if len(paths) > limit:
            names.append(f"... und {len(paths) - limit} weitere")
        return "\n".join(names)

    def _report_lines(self, cancelled):
        """Protokoll als Zeilen aus (Text, Stil)-Teilen. Stil "label" markiert Spaltenbeschriftungen."""
        info = self.run_info
        started, finished = info["started"], info["finished"] or datetime.now()
        seconds = round((finished - started).total_seconds())
        duration = "unter 1 s" if seconds < 1 else (f"{seconds} s" if seconds < 60
                                                     else f"{seconds // 60} min {seconds % 60} s")

        counts = {status: 0 for status in STATUS_ICON}
        for iid, _, _ in self.jobs:
            status = self.items.get(iid, {}).get("status")
            if status in counts:
                counts[status] += 1
        parts = [f"{counts[ST_OK] + counts[ST_NOTE]} von {len(self.jobs)} erfolgreich"]
        for status, word in ((ST_NOTE, "mit Hinweis"), (ST_ERROR, "Fehler"), (ST_SKIP, "übersprungen")):
            if counts[status]:
                parts.append(f"{counts[status]} {word}")
        result_style = ST_ERROR if counts[ST_ERROR] else (ST_NOTE if counts[ST_NOTE] or counts[ST_SKIP] else ST_OK)

        lines = [
            [(f"Protokoll {APP_NAME} {VERSION}", "title")],
            [(f"{started:%d.%m.%Y, %H:%M} Uhr · Dauer {duration}", "muted")],
            [],
        ]
        lines += [[(label, "label"), (value, "")] for label, value in info["rows"]]
        lines.append([("Ergebnis", "label"), (" · ".join(parts), result_style)])
        if cancelled:
            lines.append([("", "label"), ("Vom Benutzer abgebrochen", ST_NOTE)])

        # nach Quell- und Zielordner gruppieren, damit lange Pfade nur einmal erscheinen
        groups = {}
        for iid, source, target in self.jobs:
            key = (os.path.dirname(source), os.path.dirname(target))
            groups.setdefault(key, []).append((iid, source))
        for (source_dir, target_dir), entries in groups.items():
            lines += [[], [("─" * 60, "rule")]]
            if core.same_path(source_dir, target_dir):
                lines.append([("Ordner", "label"), (source_dir, "folder")])
            else:
                lines.append([("Von", "label"), (source_dir, "folder")])
                lines.append([("Nach", "label"), (target_dir, "folder")])
            lines.append([])
            for iid, source in entries:
                item = self.items.get(iid, {})
                status = item.get("status")
                lines.append([(f"  {STATUS_ICON.get(status, '·')}  ", status or ""),
                              (os.path.basename(source), "")])
                for message in (item.get("text") or "").splitlines():
                    lines.append([("        " + message, status if status == ST_ERROR else "muted")])
        return lines

    @staticmethod
    def _plain_text(lines):
        out = []
        for line in lines:
            out.append("".join(text.ljust(15) if style == "label" else text for text, style in line).rstrip())
        return "\n".join(out) + "\n"

    def show_summary(self, cancelled):
        lines = self._report_lines(cancelled)
        report = self._plain_text(lines)
        has_errors = any(self.items.get(iid, {}).get("status") == ST_ERROR for iid, _, _ in self.jobs)
        win = tk.Toplevel(self.root)
        win.title("Protokoll – mit Fehlern" if has_errors else "Protokoll")
        win.transient(self.root)

        buttons = tk.Frame(win)
        buttons.pack(side="bottom", fill="x", padx=12, pady=(0, 12))
        frame = tk.Frame(win)
        frame.pack(fill="both", expand=True, padx=12, pady=12)
        text = tk.Text(frame, width=92, height=max(12, min(len(lines) + 1, 28)), wrap="word", font=FONT,
                       relief="flat", bg="white", padx=14, pady=10, tabs=("3.2c",), spacing1=1, spacing3=1)
        text.tag_configure("title", font=("Segoe UI", 13, "bold"), foreground=COLOR_TAB_ACTIVE)
        text.tag_configure("muted", foreground="#6B7280")
        text.tag_configure("label", foreground="#6B7280")
        text.tag_configure("folder", font=("Segoe UI", 10, "bold"))
        for status, color in STATUS_COLOR.items():
            text.tag_configure(status, foreground=color)
        text.tag_configure(ST_ERROR, foreground=STATUS_COLOR[ST_ERROR], font=("Segoe UI", 10, "bold"))
        rules = []
        for line in lines:
            for part, style in line:
                if style == "rule":
                    # Trennlinie als schmaler Rahmen, der sich der Breite des Textfelds anpasst
                    rule = tk.Frame(text, height=1, bg="#9CA3AF", width=10)
                    text.window_create("end", window=rule)
                    rules.append(rule)
                else:
                    text.insert("end", part + ("\t" if style == "label" else ""), style or ())
            text.insert("end", "\n")
        text.config(state="disabled")

        def fit_rules(event):
            width = max(10, event.width - 2 * 14 - 8)  # abzüglich Innenabstand des Textfelds
            for rule in rules:
                rule.config(width=width)
        text.bind("<Configure>", fit_rules, add="+")
        scroll = ttk.Scrollbar(frame, command=text.yview)
        text.config(yscrollcommand=scroll.set)
        text.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        targets = [target for iid, _, target in self.jobs
                   if self.items.get(iid, {}).get("status") in (ST_OK, ST_NOTE)]
        if targets:
            folder = os.path.dirname(targets[0])
            tk.Button(buttons, text="Zielordner öffnen", font=FONT,
                      command=lambda: core.open_folder(folder)).pack(side="left", padx=(0, 6))

        def copy():
            self.root.clipboard_clear()
            self.root.clipboard_append(report)
            self.status_var.set("Protokoll in die Zwischenablage kopiert.")

        def save():
            started = self.run_info["started"]
            path = filedialog.asksaveasfilename(parent=win, title="Protokoll speichern", defaultextension=".txt",
                                                initialfile=f"PDF-Tools-Protokoll_{started:%y%m%d_%H%M}.txt",
                                                filetypes=[("Textdatei", "*.txt")])
            if path:
                with open(path, "w", encoding="utf-8") as fh:
                    fh.write(report)

        tk.Button(buttons, text="Kopieren", font=FONT, command=copy).pack(side="left", padx=(0, 6))
        tk.Button(buttons, text="Speichern …", font=FONT, command=save).pack(side="left")
        tk.Button(buttons, text="Schließen", font=FONT, width=10, command=win.destroy).pack(side="right")
        _place_near(win, self.root)

    # ---- Extras --------------------------------------------------------
    def toggle_sendto(self):
        try:
            if self.sendto_var.get():
                core.create_sendto_shortcut()
                messagebox.showinfo("„Senden an“",
                                    "Eingerichtet. Im Explorer: Dateien oder Ordner markieren, Rechtsklick → "
                                    f"„Senden an“ → „{APP_NAME}“.\n\n"
                                    "Unter Windows 11 steht „Senden an“ unter „Weitere Optionen anzeigen“.")
            else:
                core.remove_sendto_shortcut()
        except Exception as exc:
            self.sendto_var.set(not self.sendto_var.get())
            messagebox.showerror("„Senden an“", core.friendly_error(exc))

    # ---- Updates -------------------------------------------------------
    # Ohne Internet passiert beim automatischen Prüfen einfach nichts; nur wer selbst
    # „Nach Updates suchen“ wählt, bekommt einen freundlichen Hinweis.
    def toggle_update_check(self):
        self.settings["update_check"] = self.update_check_var.get()

    def _auto_update_check(self):
        if not self.settings["update_check"]:
            return
        if self.settings["update_last_check"] == date.today().isoformat():
            return  # höchstens einmal am Tag, schont das Anfragelimit von GitHub
        self._start_update_check(manual=False)

    def check_updates_manual(self):
        if not self._update_running:
            self._start_update_check(manual=True)

    def _start_update_check(self, manual):
        self._update_running = True
        result = {}

        def work():
            try:
                result["info"] = updater.check(VERSION)
            except updater.UpdateUnavailable as exc:
                result["error"] = str(exc)
            except Exception:  # ein Update-Problem darf das Programm nie stören
                result["error"] = "Die Suche nach Updates ist fehlgeschlagen."
            result["done"] = True

        threading.Thread(target=work, daemon=True).start()
        if manual:
            self.root.config(cursor="watch")
        self._poll_update_check(result, manual)

    def _poll_update_check(self, result, manual):
        if not result.get("done"):
            self.root.after(150, self._poll_update_check, result, manual)
            return
        self._update_running = False
        if manual:
            self.root.config(cursor="")
        if "error" in result:
            if manual:
                messagebox.showinfo("Nach Updates suchen", result["error"] +
                                    f"\n\n{APP_NAME} lässt sich ganz normal weiter verwenden.")
            return
        self.settings["update_last_check"] = date.today().isoformat()
        info = result.get("info")
        if info is None:
            if manual:
                messagebox.showinfo("Nach Updates suchen",
                                    f"Sie verwenden die neueste Version ({VERSION}).")
            return
        if not manual and info.version == self.settings["update_skip"]:
            return
        self._offer_update(info, manual)

    def _offer_update(self, info, manual):
        if self.ctx or self.root.grab_current() is not None:
            # Verarbeitung läuft oder ein Dialog ist offen: später fragen
            self.root.after(2000, self._offer_update, info, manual)
            return
        text = (f"Eine neue Version von {APP_NAME} ist verfügbar.\n\n"
                f"Installiert: {VERSION}\nNeu: {info.version}")
        notes = self._short_notes(info.notes)
        if notes:
            text += "\n\nNeu in dieser Version:\n" + notes
        if updater.can_self_update():
            choices = [("update", "Jetzt aktualisieren"), ("later", "Später")]
        else:  # aus dem Quelltext gestartet: nur auf die Release-Seite verweisen
            choices = [("page", "Release-Seite öffnen"), ("later", "Später")]
        if not manual:
            choices.append(("skip", "Diese Version überspringen"))
        key, _ = ask_choice(self.root, "Update verfügbar", text, choices)
        if key == "skip":
            self.settings["update_skip"] = info.version
        elif key == "page":
            webbrowser.open(info.page)
        elif key == "update":
            self._download_update(info)

    @staticmethod
    def _short_notes(notes, max_lines=10, max_chars=600):
        lines = [l.rstrip() for l in (notes or "").splitlines() if l.strip()]
        lines = [l for l in lines if not l.lower().startswith("**full changelog")]
        text = "\n".join(lines[:max_lines])
        if len(text) > max_chars:
            text = text[:max_chars].rsplit(" ", 1)[0] + " …"
        elif len(lines) > max_lines:
            text += "\n…"
        return text

    def _download_update(self, info):
        if not updater.program_dir_writable():
            folder = os.path.dirname(updater.exe_path())
            if messagebox.askyesno("Update",
                                   f"In den Programmordner\n{folder}\ndarf {APP_NAME} nicht schreiben, "
                                   "deshalb kann es sich nicht selbst aktualisieren.\n\n"
                                   "Die Release-Seite im Browser öffnen, um die neue Version "
                                   "von Hand herunterzuladen?"):
                webbrowser.open(info.page)
            return

        win = tk.Toplevel(self.root)
        win.title("Update wird geladen")
        win.transient(self.root)
        win.resizable(False, False)
        tk.Label(win, text=f"{APP_NAME} {info.version} wird heruntergeladen …", font=FONT,
                 padx=16, pady=12).pack(anchor="w")
        bar = ttk.Progressbar(win, mode="determinate", length=380, maximum=max(info.size, 1))
        bar.pack(padx=16)
        amount = tk.StringVar(value="")
        tk.Label(win, textvariable=amount, font=FONT_SMALL, fg="#4B5563").pack(anchor="w", padx=16, pady=(4, 0))
        cancel = threading.Event()
        cancel_button = tk.Button(win, text="Abbrechen", font=FONT, width=10,
                                  command=lambda: (cancel.set(), cancel_button.config(state="disabled")))
        cancel_button.pack(pady=12)
        win.protocol("WM_DELETE_WINDOW", cancel.set)
        _place_near(win, self.root)
        win.grab_set()

        state = {"done": 0, "total": info.size}

        def progress(done, total):
            state["done"], state["total"] = done, total

        def work():
            try:
                state["file"] = updater.download(info, progress, cancel)
            except updater.UpdateCancelled:
                pass
            except updater.UpdateUnavailable as exc:
                state["error"] = str(exc)
            except Exception:
                state["error"] = "Der Download ist fehlgeschlagen. Die installierte Version bleibt unverändert."
            state["finished"] = True

        def poll():
            total = state["total"] or 1
            bar.config(maximum=total, value=state["done"])
            amount.set(f"{state['done'] / 1e6:.1f} von {total / 1e6:.1f} MB".replace(".", ","))
            if not state.get("finished"):
                win.after(150, poll)
                return
            win.grab_release()
            win.destroy()
            if "error" in state:
                messagebox.showwarning("Update", state["error"])
            elif "file" in state:
                self._ask_replace(info, state["file"])

        threading.Thread(target=work, daemon=True).start()
        poll()

    def _ask_replace(self, info, new_file):
        key, _ = ask_choice(
            self.root, "Update bereit",
            f"Version {info.version} wurde heruntergeladen und geprüft.\n\n"
            f"Soll die neue Version die alte Version {VERSION} ersetzen?\n\n"
            f"• Ersetzen: {APP_NAME} wird geschlossen und die neue Version gestartet. "
            "Die Einstellungen bleiben erhalten.\n"
            "• Beide behalten: Die neue Version wird als eigene Datei neben die alte gelegt.",
            [("replace", "Ersetzen und neu starten"), ("keep", "Beide behalten"), ("cancel", "Abbrechen")])
        if key == "replace":
            self._store_settings()
            try:
                started = updater.replace_and_restart(new_file)
            except OSError as exc:
                updater.discard(new_file)
                messagebox.showwarning("Update", "Die alte Version konnte nicht ersetzt werden:\n"
                                       f"{core.friendly_error(exc)}\n\nEs bleibt bei Version {VERSION}.")
                return
            if not started:
                messagebox.showinfo("Update", f"Version {info.version} ist installiert, konnte aber nicht "
                                    f"automatisch gestartet werden. Bitte {APP_NAME} neu öffnen.")
            self.root.destroy()
        elif key == "keep":
            try:
                path = updater.save_beside(new_file, info.version)
            except OSError as exc:
                updater.discard(new_file)
                messagebox.showwarning("Update", core.friendly_error(exc))
                return
            messagebox.showinfo("Update", f"Die neue Version liegt hier:\n{path}\n\n"
                                f"Die installierte Version {VERSION} bleibt unverändert.")
            core.open_folder(os.path.dirname(path))
        else:
            updater.discard(new_file)

    def show_info(self):
        def status(value, yes="gefunden", no="nicht gefunden"):
            return "nicht prüfbar" if value is None else (yes if value else no)

        gs = core.find_ghostscript()
        sendto = core.sendto_shortcut_path()
        sections = [
            ("Funktionen", [
                "PDF aus Word erzeugen: getaggtes PDF/A mit Lesezeichen, Word läuft unsichtbar",
                "vorher auf Wunsch Kommentare löschen und Änderungen annehmen, "
                "sonst Rückfrage bei Dokumenten mit Kommentaren",
                "Autor im PDF übernehmen, entfernen oder festlegen",
                "Metadaten aus PDF entfernen (Lesezeichen, Links und Tags bleiben)",
                "PDF in PDF/A-1b umwandeln (Blista, mit Ghostscript)",
                "Wasserzeichen mit frei wählbarem Text",
                "speichern im Ordner der Originaldatei, in einem Unterordner oder in einem anderen Ordner",
            ]),
            ("Bedienung", [
                "Dateien oder Ordner ins Fenster ziehen, auf die EXE ziehen oder über die Buttons hinzufügen",
                "Explorer: Rechtsklick → „Senden an“ → PDF-Tools (einrichten unter Extras)",
                "der gewählte Reiter bestimmt, welche Dateien aus der Liste verarbeitet werden",
                "Doppelklick auf eine Datei zeigt Ziel, Status und Fehlermeldung",
                "Originale bleiben bei Fehlern immer unverändert",
            ]),
            ("Systemstatus", [
                f"Microsoft Word: {status(core.word_installed())}",
                f"Ghostscript (für Blista): {gs or 'nicht gefunden'}",
                f"Drag & Drop: {self.dnd_mode}",
                f"„Senden an“: {status(bool(sendto and os.path.exists(sendto)) if sendto else None, 'eingerichtet', 'nicht eingerichtet')}",
                f"Läuft als Administrator: {'ja' if core.is_admin() else 'nein'}",
                f"Einstellungen: {core.SETTINGS_FILE}",
            ]),
            ("Über", [
                "Erstellt von Sebastian Buch, Kontakt: buc@hems.de",
                "Lizenz: GNU General Public License v3",
                "Icon: icon-icons.com (Online-Learning-Paket)",
            ]),
        ]

        win = tk.Toplevel(self.root)
        win.title(f"Über {APP_NAME}")
        win.transient(self.root)
        win.resizable(False, False)
        body = tk.Frame(win, padx=18, pady=14)
        body.pack(fill="both", expand=True)
        tk.Label(body, text=f"{APP_NAME} {VERSION}", font=("Segoe UI", 15, "bold"),
                 fg=COLOR_TAB_ACTIVE).pack(anchor="w")
        tk.Label(body, text="Word-Dateien in PDF umwandeln und PDF nachbearbeiten",
                 font=FONT, fg="#4B5563").pack(anchor="w", pady=(0, 6))
        for title, lines in sections:
            tk.Label(body, text=title, font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(8, 2))
            for line in lines:
                tk.Label(body, text="• " + line, font=FONT_SMALL, justify="left", wraplength=520,
                         anchor="w").pack(anchor="w", padx=(8, 0))
        buttons = tk.Frame(win, padx=18, pady=12)
        buttons.pack(fill="x")
        tk.Button(buttons, text="Einstellungsordner öffnen", font=FONT,
                  command=self._open_settings_folder).pack(side="left")
        tk.Button(buttons, text="Schließen", font=FONT, width=10, command=win.destroy).pack(side="right")
        _place_near(win, self.root)

    def _open_settings_folder(self):
        folder = os.path.dirname(core.SETTINGS_FILE)
        os.makedirs(folder, exist_ok=True)
        core.open_folder(folder)


def main():
    root = tk.Tk()
    app = App(root)
    if len(sys.argv) > 1:  # Ziehen auf die EXE oder „Senden an“
        app.add_paths(sys.argv[1:])
    root.mainloop()


if __name__ == "__main__":
    main()
