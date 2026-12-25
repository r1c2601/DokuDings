from __future__ import annotations

import datetime
import json
import locale
import os
import queue
import shutil
import sqlite3
import tempfile
import threading
import time
import tkinter as tk
import traceback
import uuid
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, simpledialog, ttk
from typing import Any, Callable


def _trace_boot(msg: str) -> None:
    try:
        base = Path(os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()) / "DokuDings"
        base.mkdir(parents=True, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with (base / "boot_trace.log").open("a", encoding="utf-8") as fh:
            fh.write(f"[{ts}] {msg}\n")
    except OSError:
        pass


_trace_boot("MAIN_START")
from PIL import Image, ImageDraw, ImageTk
_trace_boot("IMPORT_PIL_OK")

from brief_engine import (
    DEFAULT_LOGO_HEIGHT_PT,
    HAS_WIN32,
    ICO_ICON_FILENAME,
    MAIL_TEMPLATE_FILENAME,
    WordEngine,
    build_address_block,
    build_salutation,
    clear_image_cache,
    find_sumatra_pdf,
    format_eur,
    format_percent,
    get_pdf_print_association,
    list_physical_printers,
    pick_value,
    print_existing_pdfs_in_batches,
    pythoncom,
    read_records,
    read_text_from_file,
    resolve_logo_path,
    resource_path,
    sanitize_filename,
    send_outlook_template_mail,
    win32com,
    write_log,
)
_trace_boot("IMPORT_BRIEF_ENGINE_OK")

from db_core import (
    APP_VERSION,
    DEFAULT_LOCK_HEARTBEAT_SECONDS,
    DEFAULT_LOCK_TTL_SECONDS,
    DatabaseLockConflictError,
    acquire_write_lock,
    backup_sqlite_db,
    connect_sqlite,
    get_log_path,
    get_write_lock_status,
    init_data_db,
    init_me_db,
    is_in_app_tree,
    load_bootstrap,
    needs_first_run,
    read_write_lock_audit,
    release_write_lock,
    renew_write_lock,
    resolve_company_images_dir,
    resolve_default_dirs,
    resolve_me_db_path,
    save_bootstrap,
)
_trace_boot("IMPORT_DB_CORE_OK")

from image_utils import remove_white_background
from preise_anpassungen_tab import PreiseAnpassungenTab, VersandPuffer
from stammdaten_view import StammdatenView
from ui_dialogs import (
    add_footer,
    confirm_disconnect_db,
    confirm_unsaved_changes,
    run_first_start_wizard,
)
_trace_boot("IMPORT_UI_MODULES_OK")

SYSTEM_DEFAULT_PRINTER_LABEL = "(Systemstandarddrucker)"
PERSONAL_PROFILE_LABEL = "[Privat] Eigene Absenderzeile"
PRINT_BATCH_SIZE = 5

PREVIEW_DIR = Path(tempfile.gettempdir()) / "DokuDings_Preview"
PREVIEW_MAX_AGE_HOURS = 24.0

GERMAN_MONTHS = {
    1: "Januar",
    2: "Februar",
    3: "März",
    4: "April",
    5: "Mai",
    6: "Juni",
    7: "Juli",
    8: "August",
    9: "September",
    10: "Oktober",
    11: "November",
    12: "Dezember",
}


def format_german_date(d: datetime.date | None = None) -> str:
    target = d or datetime.date.today()
    for loc in ("de_DE.UTF-8", "de_DE", "German_Germany.1252", "deu_deu"):
        try:
            locale.setlocale(locale.LC_TIME, loc)
            formatted = target.strftime("%d. %B %Y")
            if GERMAN_MONTHS[target.month].lower() in formatted.lower():
                return formatted
        except locale.Error:
            continue
    return f"{target.day:02d}. {GERMAN_MONTHS[target.month]} {target.year}"


def get_preview_dir() -> Path:
    PREVIEW_DIR.mkdir(parents=True, exist_ok=True)
    return PREVIEW_DIR


def cleanup_preview_dir(max_age_hours: float = PREVIEW_MAX_AGE_HOURS) -> tuple[int, int]:
    if not PREVIEW_DIR.exists():
        return (0, 0)
    cutoff = time.time() - max(0.0, float(max_age_hours)) * 3600.0
    removed = 0
    locked = 0
    for entry in PREVIEW_DIR.iterdir():
        try:
            if max_age_hours > 0 and entry.stat().st_mtime > cutoff:
                continue
            if entry.is_dir():
                shutil.rmtree(entry)
            else:
                entry.unlink()
            removed += 1
        except PermissionError:
            locked += 1
        except OSError:
            locked += 1
    return (removed, locked)


DEFAULT_PLACEHOLDER_ITEMS: list[tuple[str, str]] = [
    ("[bm_Anschrift]", "Anschrift"),
    ("[bm_Anrede]", "Anrede"),
    ("[bm_Datum]", "Datum"),
    ("[bm_Betreff]", "Betreff"),
    ("[bm_Text]", "Text"),
    ("[bm_Anlage]", "Anlage"),
    ("[bm_Anlagen]", "Anlagen"),
    ("[bm_Bearbeiter]", "Bearbeiter"),
    ("[bm_GrussName]", "GrussName"),
    ("[bm_Position]", "Position"),
    ("[bm_Abteilung]", "Abteilung"),
    ("[bm_Telefon]", "Telefon"),
    ("[bm_Fax]", "Fax"),
    ("[bm_EMail]", "eigene E-Mail-Adresse"),
    ("[bm_AlterPreis]", "Alter Preis"),
    ("[bm_neuerPreis]", "neuer Preis"),
    ("[bm_Steigerung_Prozent]", "Steigerung in %"),
    ("[bm_Geaenderte_Positionen]", "Geänderte Positionen (Preisänderung)"),
    ("[bm_Unterschrift]", "Unterschrift"),
    ("[bm_Logo]", "Logo"),
    ("[bm_Absenderzeile]", "Absenderzeile"),
    ("[bm_Fuss_Links]", "Fußzeile links"),
    ("[bm_Fuss_Mitte]", "Fußzeile mitte"),
    ("[bm_Fuss_Rechts]", "Fußzeile rechts"),
]

DEFAULT_PLACEHOLDERS = [code for code, _ in DEFAULT_PLACEHOLDER_ITEMS]


class ModernScrollbar(tk.Canvas):
    """Flacher, moderner Scrollbar-Ersatz (2026/27-Optik) für vertikale & horizontale Views."""

    def __init__(
        self,
        parent: tk.Widget,
        orient: str = "vertical",
        command: Callable[..., Any] | None = None,
        track_bg: str = "#eef3f7",
        thumb_color: str = "#9fb3c8",
        thumb_hover: str = "#627d98",
        thumb_active: str = "#334e68",
        thickness: int = 10,
    ) -> None:
        self._orient = "horizontal" if orient == "horizontal" else "vertical"
        self._command = command
        self._track_bg = track_bg
        self._thumb_color = thumb_color
        self._thumb_hover = thumb_hover
        self._thumb_active = thumb_active
        self._thickness = max(8, int(thickness))

        kw: dict[str, Any] = {
            "highlightthickness": 0,
            "bd": 0,
            "bg": self._track_bg,
        }
        if self._orient == "vertical":
            kw["width"] = self._thickness
        else:
            kw["height"] = self._thickness

        super().__init__(parent, **kw)

        self._first = 0.0
        self._last = 1.0
        self._hover = False
        self._dragging = False
        self._drag_start_pos = 0
        self._drag_start_first = 0.0

        self.bind("<Configure>", lambda _e: self._redraw())
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<B1-Motion>", self._on_drag)
        self.bind("<ButtonRelease-1>", self._on_release)
        self._redraw()

    def set(self, first: Any, last: Any) -> None:
        try:
            f = max(0.0, min(1.0, float(first)))
            l = max(f, min(1.0, float(last)))
        except (TypeError, ValueError):
            f, l = 0.0, 1.0
        self._first = f
        self._last = l
        self._redraw()

    def _thumb_rect(self) -> tuple[float, float, float, float] | None:
        span = self._last - self._first
        if span >= 0.999:
            return None
        w = max(1, self.winfo_width())
        h = max(1, self.winfo_height())
        pad = 2.0
        min_thumb = 24.0

        if self._orient == "vertical":
            avail = max(1.0, h - 2 * pad)
            t_len = max(min_thumb, span * avail)
            t_pos = pad + self._first * max(0.0, avail - t_len)
            return (pad, t_pos, w - pad, min(h - pad, t_pos + t_len))
        avail = max(1.0, w - 2 * pad)
        t_len = max(min_thumb, span * avail)
        t_pos = pad + self._first * max(0.0, avail - t_len)
        return (t_pos, pad, min(w - pad, t_pos + t_len), h - pad)

    def _draw_round_rect(self, x1: float, y1: float, x2: float, y2: float, r: float, fill: str) -> None:
        r = min(r, abs(x2 - x1) / 2.0, abs(y2 - y1) / 2.0)
        pts = [
            x1 + r, y1,
            x2 - r, y1,
            x2, y1,
            x2, y1 + r,
            x2, y2 - r,
            x2, y2,
            x2 - r, y2,
            x1 + r, y2,
            x1, y2,
            x1, y2 - r,
            x1, y1 + r,
            x1, y1,
        ]
        self.create_polygon(pts, smooth=True, fill=fill, outline=fill)

    def _redraw(self) -> None:
        self.delete("all")
        rect = self._thumb_rect()
        if rect is None:
            return
        color = (
            self._thumb_active
            if self._dragging
            else (self._thumb_hover if self._hover else self._thumb_color)
        )
        self._draw_round_rect(rect[0], rect[1], rect[2], rect[3], r=4.0, fill=color)

    def _on_enter(self, _e=None) -> None:
        self._hover = True
        self._redraw()

    def _on_leave(self, _e=None) -> None:
        self._hover = False
        if not self._dragging:
            self._redraw()

    def _on_press(self, event) -> None:
        rect = self._thumb_rect()
        if rect is None or not callable(self._command):
            return
        x1, y1, x2, y2 = rect
        if x1 <= event.x <= x2 and y1 <= event.y <= y2:
            self._dragging = True
            self._drag_start_pos = event.y if self._orient == "vertical" else event.x
            self._drag_start_first = self._first
            self._redraw()
            return
        if self._orient == "vertical":
            total = max(1.0, float(self.winfo_height()))
            target = max(0.0, min(1.0, event.y / total))
        else:
            total = max(1.0, float(self.winfo_width()))
            target = max(0.0, min(1.0, event.x / total))
        self._command("moveto", target)

    def _on_drag(self, event) -> None:
        if not self._dragging or not callable(self._command):
            return
        rect = self._thumb_rect()
        if rect is None:
            return
        if self._orient == "vertical":
            total = max(1.0, float(self.winfo_height()))
            t_len = max(1.0, rect[3] - rect[1])
            delta = (event.y - self._drag_start_pos) / max(1.0, total - t_len)
        else:
            total = max(1.0, float(self.winfo_width()))
            t_len = max(1.0, rect[2] - rect[0])
            delta = (event.x - self._drag_start_pos) / max(1.0, total - t_len)
        new_first = max(0.0, min(1.0, self._drag_start_first + delta))
        self._command("moveto", new_first)

    def _on_release(self, _event=None) -> None:
        self._dragging = False
        self._redraw()


class _HoverTooltip:
    """Einfacher Mouseover-Tooltip für dynamischen Pfad-Status."""

    def __init__(self, widget: tk.Widget, text_provider: Callable[[], str]) -> None:
        self.widget = widget
        self.text_provider = text_provider
        self._tip_win: tk.Toplevel | None = None
        widget.bind("<Enter>", self._show, add="+")
        widget.bind("<Leave>", self._hide, add="+")
        widget.bind("<ButtonPress>", self._hide, add="+")

    def _show(self, _event=None) -> None:
        if self._tip_win is not None:
            return
        text = (self.text_provider() or "").strip()
        if not text:
            return
        x = self.widget.winfo_rootx() + 18
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        win = tk.Toplevel(self.widget)
        win.wm_overrideredirect(True)
        win.wm_geometry(f"+{x}+{y}")
        lbl = tk.Label(
            win,
            text=text,
            justify=tk.LEFT,
            background="#ffffe0",
            foreground="#111111",
            relief=tk.SOLID,
            borderwidth=1,
            padx=8,
            pady=6,
            font=("Segoe UI", 9),
        )
        lbl.pack()
        self._tip_win = win

    def _hide(self, _event=None) -> None:
        if self._tip_win is not None:
            try:
                self._tip_win.destroy()
            except Exception:
                pass
            self._tip_win = None


class XPGlossSkinFactory:
    """Erzeugt dezente XP-artige Glanz-Skins (Blau & Rot) mit minimaler Eckenrundung (3-4 px)."""

    PALETTES: dict[str, dict[str, tuple[int, int, int]]] = {
        "blue": {
            "top": (228, 244, 253),
            "mid": (132, 192, 232),
            "bot": (84, 156, 208),
            "border": (46, 108, 158),
            "fg": (10, 34, 58),
        },
        "primary": {
            "top": (235, 248, 255),
            "mid": (102, 178, 228),
            "bot": (54, 134, 194),
            "border": (31, 88, 136),
            "fg": (7, 26, 46),
        },
        "red": {
            "top": (254, 232, 232),
            "mid": (226, 132, 136),
            "bot": (192, 86, 92),
            "border": (138, 52, 58),
            "fg": (62, 15, 19),
        },
        "disabled": {
            "top": (236, 240, 244),
            "mid": (214, 220, 226),
            "bot": (198, 205, 212),
            "border": (158, 168, 178),
            "fg": (115, 125, 135),
        },
    }

    def __init__(self) -> None:
        self._cache: dict[tuple[str, str, int, int, int], ImageTk.PhotoImage] = {}

    @staticmethod
    def _lerp(a: tuple[int, int, int], b: tuple[int, int, int], t: float) -> tuple[int, int, int]:
        return (
            int(a[0] + (b[0] - a[0]) * t),
            int(a[1] + (b[1] - a[1]) * t),
            int(a[2] + (b[2] - a[2]) * t),
        )

    def get_photo(
        self,
        palette_name: str,
        state: str,
        width: int,
        height: int,
        radius: int = 3,
    ) -> ImageTk.PhotoImage:
        w = max(24, int(width))
        h = max(22, int(height))
        r = max(1, min(4, int(radius)))
        key = (palette_name, state, w, h, r)
        cached = self._cache.get(key)
        if cached is not None:
            return cached

        pal = self.PALETTES.get(palette_name, self.PALETTES["blue"])
        top = pal["top"]
        mid = pal["mid"]
        bot = pal["bot"]
        border = pal["border"]

        if state == "hover":
            top = tuple(min(255, c + 14) for c in top)
            mid = tuple(min(255, c + 12) for c in mid)
        elif state == "pressed":
            top, bot = bot, top
            mid = tuple(max(0, c - 14) for c in mid)

        grad = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        draw_g = ImageDraw.Draw(grad)
        split_y = max(2, int(h * 0.48))
        for y in range(h):
            if y < split_y:
                t = y / float(max(1, split_y - 1))
                col = self._lerp(top, mid, t)
            else:
                t = (y - split_y) / float(max(1, h - split_y - 1))
                col = self._lerp(mid, bot, t)
            alpha = 245 if y < split_y else 235
            draw_g.line([(0, y), (w - 1, y)], fill=(col[0], col[1], col[2], alpha))

        gloss_h = max(2, int(h * 0.28))
        for y in range(gloss_h):
            alpha = int(78 * (1.0 - y / float(gloss_h)))
            draw_g.line([(2, y + 1), (w - 3, y + 1)], fill=(255, 255, 255, alpha))

        mask = Image.new("L", (w, h), 0)
        draw_m = ImageDraw.Draw(mask)
        draw_m.rounded_rectangle([0, 0, w - 1, h - 1], radius=r, fill=255)

        out = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        out.paste(grad, (0, 0), mask)

        draw_o = ImageDraw.Draw(out)
        draw_o.rounded_rectangle(
            [0, 0, w - 1, h - 1], radius=r, outline=(border[0], border[1], border[2], 255), width=1
        )

        photo = ImageTk.PhotoImage(out)
        self._cache[key] = photo
        return photo


class XPGlossButton(tk.Canvas):
    """Leichtgewichtiger Glossy-Button mit minimaler Eckenrundung (3-4 px) und sauberem Disabled-Status."""

    def __init__(
        self,
        parent: tk.Widget,
        text: str,
        command: Callable[[], None] | None = None,
        skin_factory: XPGlossSkinFactory | None = None,
        palette: str = "blue",
        width: int = 128,
        height: int = 30,
        radius: int = 3,
        state: str = tk.NORMAL,
    ) -> None:
        bg = "#f4f7f9"
        try:
            parent_bg = parent.cget("background")
            if parent_bg:
                bg = str(parent_bg)
        except Exception:
            pass
        super().__init__(
            parent,
            width=width,
            height=height,
            highlightthickness=0,
            bd=0,
            bg=bg,
            cursor="hand2" if state != tk.DISABLED else "arrow",
        )
        self._text = text
        self._command = command
        self._factory = skin_factory or XPGlossSkinFactory()
        self._palette = palette
        self._width = width
        self._height = height
        self._radius = radius
        self._state = state
        self._hover = False
        self._pressed = False
        self._img_id: int | None = None
        self._txt_id: int | None = None

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<Configure>", self._on_resize)
        self._redraw()

    def configure(self, cnf=None, **kw) -> Any:
        if cnf:
            kw.update(cnf)
        if "text" in kw:
            self._text = str(kw.pop("text"))
        if "command" in kw:
            self._command = kw.pop("command")
        if "state" in kw:
            self._state = str(kw.pop("state"))
            super().configure(cursor="hand2" if self._state != tk.DISABLED else "arrow")
        if kw:
            super().configure(**kw)
        self._redraw()
        return None

    config = configure

    def _on_resize(self, event) -> None:
        nw = max(24, int(event.width))
        nh = max(22, int(event.height))
        if nw != self._width or nh != self._height:
            self._width = nw
            self._height = nh
            self._redraw()

    def _on_enter(self, _e=None) -> None:
        if self._state == tk.DISABLED:
            return
        self._hover = True
        self._redraw()

    def _on_leave(self, _e=None) -> None:
        self._hover = False
        self._pressed = False
        self._redraw()

    def _on_press(self, _e=None) -> None:
        if self._state == tk.DISABLED:
            return
        self._pressed = True
        self._redraw()

    def _on_release(self, event) -> None:
        was_pressed = self._pressed
        self._pressed = False
        inside = 0 <= event.x <= self._width and 0 <= event.y <= self._height
        self._redraw()
        if self._state != tk.DISABLED and was_pressed and inside and callable(self._command):
            self._command()

    def _redraw(self) -> None:
        pal_key = "disabled" if self._state == tk.DISABLED else self._palette
        vis_state = (
            "disabled"
            if self._state == tk.DISABLED
            else ("pressed" if self._pressed else ("hover" if self._hover else "normal"))
        )
        photo = self._factory.get_photo(pal_key, vis_state, self._width, self._height, self._radius)
        fg = XPGlossSkinFactory.PALETTES.get(pal_key, XPGlossSkinFactory.PALETTES["blue"])["fg"]
        fg_hex = f"#{fg[0]:02x}{fg[1]:02x}{fg[2]:02x}"

        self.delete("all")
        self._img_id = self.create_image(0, 0, anchor="nw", image=photo)
        self._photo_ref = photo
        self._txt_id = self.create_text(
            self._width // 2,
            self._height // 2,
            text=self._text,
            fill=fg_hex,
            font=("Segoe UI", 9, "bold"),
        )


class DokuDingsApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"DokuDings {APP_VERSION}")
        self.geometry("1120x740")
        self.minsize(980, 660)
        _trace_boot("APP_INIT_START")

        removed_prev, locked_prev = cleanup_preview_dir(max_age_hours=PREVIEW_MAX_AGE_HOURS)
        if removed_prev or locked_prev:
            write_log("INFO", f"Preview-Cleanup beim Start: {removed_prev} gelöscht, {locked_prev} gesperrt.")

        self.ico_file = resource_path(ICO_ICON_FILENAME)
        if self.ico_file.exists():
            try:
                self.iconbitmap(default=str(self.ico_file))
            except Exception as exc:
                write_log("WARN", f"ICO-Icon konnte nicht geladen werden ({self.ico_file}): {exc}")

        first_run = needs_first_run()
        _trace_boot(f"FIRST_RUN_CHECK needs={first_run}")
        if first_run:
            self.withdraw()
            self.update_idletasks()
            ok = run_first_start_wizard(self)
            _trace_boot(f"FIRST_RUN_WIZARD_DONE ok={ok}")
            if not ok:
                self.destroy()
                return
            self.deiconify()

        self.data_dir, self.images_dir = resolve_default_dirs()
        cfg = load_bootstrap()

        saved_me_db = cfg.get("me_db_path")
        if saved_me_db and Path(saved_me_db).parent.exists():
            self.me_db_path: Path = Path(saved_me_db)
        else:
            self.me_db_path = resolve_me_db_path()

        init_me_db(self.me_db_path)

        saved_data_db = cfg.get("data_db_path")
        self.data_db_path: Path | None = Path(saved_data_db) if saved_data_db else None
        self.data_db_readonly: bool = True
        if cfg.get("data_db_readonly") is not True:
            cfg["data_db_readonly"] = True
            save_bootstrap(cfg)
        if self.data_db_path and self.data_db_path.exists() and not self.data_db_readonly:
            init_data_db(self.data_db_path)

        self._lock_token: str | None = None
        self._lock_db_path: Path | None = None
        self._lock_stop_evt = threading.Event()
        self._lock_thread: threading.Thread | None = None

        saved_tpl = cfg.get("vorlage_path")
        self.tpl_path: Path | None = Path(saved_tpl) if saved_tpl else None

        self.placeholder_items: list[tuple[str, str]] = self._load_placeholder_items()
        self.placeholders: list[str] = [code for code, _ in self.placeholder_items]

        self.versand_puffer = VersandPuffer()
        self.records: list[dict[str, Any]] = []
        self.visible_indices: list[int] = []
        self.selected_indices: set[int] = set()
        self.selected_record_keys: set[str] = set()
        self.column_filters: dict[str, set[str]] = {}
        self.attachments: list[Path] = []
        self.group_vars: dict[int, tk.BooleanVar] = {}
        self._filter_after_id: str | None = None
        self._db_records_loaded_for: tuple[str, bool] | None = None

        self.profiles: list[dict[str, Any]] = []
        self.temp_profile_override: dict[str, str] | None = None
        self._baustein_popup: tk.Toplevel | None = None

        self.dirty = False
        self.sign_preview_img: ImageTk.PhotoImage | None = None
        self.logo_preview_img: ImageTk.PhotoImage | None = None
        self._is_running = False
        self._stop_event = threading.Event()
        self._job_queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self.xp_skins = XPGlossSkinFactory()

        self._setup_styles()
        self._build_ui()
        self._load_settings_into_ui()
        self._refresh_printer_choices()
        self._update_db_path_ui()
        self._reload_profiles()
        self._reload_textbausteine()
        self._init_source_mode()
        self._refresh_backup_status()
        self._refresh_versand_mode_banner()

        self.after(150, self._silent_pdf_assoc_check)
        self.after(100, self._poll_job_queue)
        self.bind("<F4>", lambda _e: self._on_exit())
        self.protocol("WM_DELETE_WINDOW", self._on_exit)
        _trace_boot("APP_INIT_DONE")
        write_log(
            "INFO",
            f"DokuDings {APP_VERSION} gestartet | me.db={self.me_db_path} | data.db={self.data_db_path} (ro={self.data_db_readonly})",
        )

    # ------------------------------------------------------ Helper für StammdatenView-Reload
    def _reload_stamm_view(self) -> None:
        if not hasattr(self, "stamm_view"):
            return
        if hasattr(self.stamm_view, "reload_data"):
            self.stamm_view.reload_data()
        elif hasattr(self.stamm_view, "reload"):
            self.stamm_view.reload()

    # ------------------------------------------------------ DB-Lock & Heartbeat
    def _start_lock_heartbeat(self, db_path: Path, token: str) -> None:
        self._stop_lock_heartbeat()
        self._lock_stop_evt.clear()

        def _loop() -> None:
            while not self._lock_stop_evt.wait(DEFAULT_LOCK_HEARTBEAT_SECONDS):
                ok = renew_write_lock(db_path, token, ttl_seconds=DEFAULT_LOCK_TTL_SECONDS)
                if not ok:
                    write_log("WARN", f"Schreibsperre für {db_path} konnte nicht erneuert werden.")
                    self._job_queue.put(("lock_lost", str(db_path)))
                    break

        self._lock_thread = threading.Thread(target=_loop, daemon=True)
        self._lock_thread.start()

    def _stop_lock_heartbeat(self) -> None:
        self._lock_stop_evt.set()
        if self._lock_thread and self._lock_thread.is_alive():
            self._lock_thread.join(timeout=1.5)
        self._lock_thread = None

    def _acquire_data_db_lock(self, force_override: bool = False) -> bool:
        if not self.data_db_path or not self.data_db_path.exists():
            return False
        try:
            token, _info = acquire_write_lock(
                self.data_db_path,
                ttl_seconds=DEFAULT_LOCK_TTL_SECONDS,
                reason="session_write",
                force_override=force_override,
            )
            self._lock_token = token
            self._lock_db_path = self.data_db_path
            self._start_lock_heartbeat(self.data_db_path, token)
            return True
        except DatabaseLockConflictError as exc:
            holder = exc.holder or {}
            holder_txt = (
                f"Benutzer: {holder.get('holder_user', '?')}\n"
                f"Rechner: {holder.get('holder_host', '?')}\n"
                f"Seit: {holder.get('acquired_at', '?')}\n"
                f"Letzter Heartbeat: {holder.get('heartbeat_at', '?')}"
            )
            override = messagebox.askyesno(
                "data.db ist gesperrt",
                f"{exc}\n\n{holder_txt}\n\nSperre im Notfall übernehmen (wird im Sperr-Log protokolliert)?",
                parent=self,
            )
            if override:
                return self._acquire_data_db_lock(force_override=True)
            return False

    def _release_data_db_lock(self) -> None:
        self._stop_lock_heartbeat()
        if self._lock_db_path and self._lock_token:
            release_write_lock(self._lock_db_path, self._lock_token)
        self._lock_token = None
        self._lock_db_path = None

    def _open_lock_audit_dialog(self) -> None:
        if not self.data_db_path or not self.data_db_path.exists():
            messagebox.showinfo("Sperr-Log", "Keine data.db verbunden.", parent=self)
            return
        status = get_write_lock_status(self.data_db_path)
        entries = read_write_lock_audit(self.data_db_path, limit=40)

        dlg = tk.Toplevel(self)
        dlg.title("DB-Schreibsperre & Sperr-Log")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("760x420")

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(1, weight=1)

        if status:
            state_lbl = "ABGELAUFEN (übernehmbar)" if status.get("expired") else "AKTIV"
            hdr_txt = (
                f"Aktuelle Sperre ({state_lbl}): {status.get('holder_user')} auf {status.get('holder_host')} "
                f"(PID {status.get('holder_pid')}) | seit {status.get('acquired_at')} | "
                f"Heartbeat {status.get('heartbeat_at')}"
            )
        else:
            hdr_txt = "Aktuelle Sperre: keine aktive Schreibsperre"

        ttk.Label(frm, text=hdr_txt, font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", pady=(0, 8))

        tree = ttk.Treeview(
            frm,
            columns=("time", "event", "user", "host", "pid", "reason"),
            show="headings",
            height=14,
        )
        for col, title, w in (
            ("time", "Zeitpunkt", 145),
            ("event", "Aktion", 95),
            ("user", "Benutzer", 130),
            ("host", "Rechner", 150),
            ("pid", "PID", 65),
            ("reason", "Grund", 135),
        ):
            tree.heading(col, text=title)
            tree.column(col, width=w, anchor="w")
        tree.grid(row=1, column=0, sticky="nsew")

        for r in entries:
            tree.insert(
                "",
                tk.END,
                values=(
                    r.get("created_at", ""),
                    r.get("event_type", ""),
                    r.get("holder_user", ""),
                    r.get("holder_host", ""),
                    r.get("holder_pid", ""),
                    r.get("reason", ""),
                ),
            )

        ttk.Button(frm, text="Schließen", command=dlg.destroy).grid(row=2, column=0, sticky="e", pady=(8, 0))

    # ------------------------------------------------------ Styles & UI
    def _setup_styles(self) -> None:
        style = ttk.Style(self)
        if "clam" in style.theme_names():
            try:
                style.theme_use("clam")
            except tk.TclError:
                pass

        bg_main = "#f4f7f9"
        water_blue = "#cfe8f7"

        self.configure(bg=bg_main)
        style.configure(".", font=("Segoe UI", 10))
        style.configure("TFrame", background=bg_main)
        style.configure("TLabel", background=bg_main, foreground="#16202a")
        style.configure("TLabelframe", background=bg_main, foreground="#16202a")
        style.configure(
            "TLabelframe.Label",
            background=bg_main,
            foreground="#123047",
            font=("Segoe UI", 10, "bold"),
        )
        style.configure("TCheckbutton", background=bg_main, foreground="#16202a")
        style.configure("TRadiobutton", background=bg_main, foreground="#16202a")

        style.configure("TNotebook", background=bg_main, borderwidth=0, tabmargins=(2, 2, 2, 0))
        style.configure(
            "TNotebook.Tab",
            background=water_blue,
            foreground="#0f2942",
            padding=(14, 7),
            font=("Segoe UI", 10, "bold"),
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", "#ffffff"), ("active", "#b4dbf3")],
            foreground=[("selected", "#082032"), ("active", "#082032")],
        )

        style.configure("Treeview", rowheight=22, font=("Segoe UI", 9))
        style.configure(
            "Treeview.Heading",
            background=water_blue,
            foreground="#0f2942",
            font=("Segoe UI", 9, "bold"),
        )

    def _silent_pdf_assoc_check(self) -> None:
        ok, info = get_pdf_print_association()
        if not ok:
            write_log("WARN", f"PDF-Druckzuordnung fehlt beim Start: {info}")

    @staticmethod
    def _record_key(rec: dict[str, Any]) -> str:
        ext = str(rec.get("extern_key") or "").strip()
        if ext:
            return f"ext:{ext}"
        rid = rec.get("id")
        if rid is not None and str(rid).strip() != "":
            return f"id:{rid}"
        parts = [
            str(rec.get("Firma") or "").strip().lower(),
            str(rec.get("Person") or "").strip().lower(),
            str(rec.get("PLZ") or "").strip().lower(),
            str(rec.get("Mail") or "").strip().lower(),
        ]
        return "row:" + "|".join(parts)

    def _sync_selected_indices_from_keys(self) -> None:
        self.selected_indices = {
            i for i, rec in enumerate(self.records) if self._record_key(rec) in self.selected_record_keys
        }

    def _sync_selected_keys_from_indices(self) -> None:
        self.selected_record_keys = {
            self._record_key(self.records[i]) for i in self.selected_indices if 0 <= i < len(self.records)
        }

    @staticmethod
    def _normalize_text_for_dup_check(text: str) -> str:
        return " ".join((text or "").lower().split())

    @staticmethod
    def _normalize_placeholder_items(raw: Any) -> list[tuple[str, str]]:
        items: list[tuple[str, str]] = []
        if not isinstance(raw, list):
            return items
        for entry in raw:
            if isinstance(entry, dict):
                code = str(entry.get("code") or "").strip()
                label = str(entry.get("label") or "").strip()
                if code:
                    items.append((code, label))
            elif isinstance(entry, (list, tuple)) and entry:
                code = str(entry[0] or "").strip()
                label = str(entry[1] or "").strip() if len(entry) > 1 else ""
                if code:
                    items.append((code, label))
            else:
                code = str(entry or "").strip()
                if code:
                    items.append((code, ""))
        return items

    def _load_placeholder_items(self) -> list[tuple[str, str]]:
        db_items: list[tuple[str, str]] = []
        if self.data_db_path and self.data_db_path.exists():
            try:
                conn = connect_sqlite(self.data_db_path, read_only=True)
                try:
                    rows = conn.execute(
                        "SELECT code, label FROM placeholders ORDER BY sort_order, code"
                    ).fetchall()
                    db_items = [(str(r["code"]).strip(), str(r["label"] or "").strip()) for r in rows if r["code"]]
                finally:
                    conn.close()
            except Exception:
                db_items = []

        if self.data_db_path and self.data_db_path.exists():
            json_sidecar = self.data_db_path.parent / "placeholders.json"
            if json_sidecar.exists():
                try:
                    data = json.loads(json_sidecar.read_text(encoding="utf-8"))
                    parsed = self._normalize_placeholder_items(data)
                    if parsed:
                        if db_items:
                            db_labels = {code: lbl for code, lbl in db_items if lbl}
                            return [(code, lbl or db_labels.get(code, "")) for code, lbl in parsed]
                        return parsed
                except Exception:
                    pass

        if db_items:
            return db_items

        bundled_json = resource_path("placeholders.json")
        if bundled_json.exists():
            try:
                data = json.loads(bundled_json.read_text(encoding="utf-8"))
                parsed = self._normalize_placeholder_items(data)
                if parsed:
                    return parsed
            except Exception:
                pass

        return list(DEFAULT_PLACEHOLDER_ITEMS)

    def _refresh_placeholders(self) -> None:
        self.placeholder_items = self._load_placeholder_items()
        self.placeholders = [code for code, _ in self.placeholder_items]

    def _get_me_settings(self) -> dict[str, str]:
        conn = connect_sqlite(self.me_db_path, read_only=False)
        try:
            rows = conn.execute("SELECT key, value FROM settings").fetchall()
            return {r["key"]: r["value"] for r in rows}
        finally:
            conn.close()

    def _save_me_settings(self, values: dict[str, str]) -> None:
        conn = connect_sqlite(self.me_db_path, read_only=False)
        try:
            with conn:
                conn.executemany(
                    "INSERT INTO settings(key, value) VALUES(?, ?) "
                    "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    [(k, "" if v is None else str(v)) for k, v in values.items()],
                )
        finally:
            conn.close()

    def _make_btn(
        self,
        parent: tk.Widget,
        text: str,
        command: Callable[[], None] | None,
        palette: str = "blue",
        width: int = 132,
        height: int = 30,
        state: str = tk.NORMAL,
    ) -> XPGlossButton:
        return XPGlossButton(
            parent,
            text=text,
            command=command,
            skin_factory=self.xp_skins,
            palette=palette,
            width=width,
            height=height,
            radius=3,
            state=state,
        )

    def _build_ui(self) -> None:
        add_footer(self)

        bottom = ttk.Frame(self, padding=(10, 4, 10, 4))
        bottom.pack(side=tk.BOTTOM, fill=tk.X)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=10, pady=(10, 4))

        self.tab_einzel = ttk.Frame(self.notebook, padding=10)
        self.tab_serie = ttk.Frame(self.notebook, padding=10)
        self.tab_anhang = ttk.Frame(self.notebook, padding=10)
        self.tab_cfg = ttk.Frame(self.notebook, padding=10)
        self.tab_stamm = tk.Frame(self.notebook, bg="#f9e6e6", padx=4, pady=4)
        self.tab_preise = tk.Frame(self.notebook, bg="#eef8f1", padx=4, pady=4)

        self.notebook.add(self.tab_einzel, text="Brieftext")
        self.notebook.add(self.tab_serie, text="Serienbrief")
        self.notebook.add(self.tab_anhang, text="Anlagen & Ausgabe")
        self.notebook.add(self.tab_cfg, text="Profil, Pfade & Logos")
        self.notebook.add(self.tab_stamm, text="Stammdaten")
        self.notebook.add(self.tab_preise, text="Preise & Anpassungen")

        self._build_tab_einzel()
        self._build_tab_serie()
        self._build_tab_anhang()
        self._build_tab_cfg()

        stamm_top = tk.Frame(self.tab_stamm, bg="#f2cfcf", padx=8, pady=5)
        stamm_top.pack(fill=tk.X, pady=(0, 4))
        tk.Label(
            stamm_top,
            text="Stammdaten (gemeinsame Datenbank)",
            bg="#f2cfcf",
            fg="#5a1717",
            font=("Segoe UI", 10, "bold"),
        ).pack(side=tk.LEFT)
        self._make_btn(
            stamm_top,
            "Neu laden",
            self._reload_stamm_view,
            palette="red",
            width=105,
            height=26,
        ).pack(side=tk.RIGHT)

        self.stamm_view = StammdatenView(
            self.tab_stamm,
            get_db_path=lambda: self.data_db_path,
            on_status=self.status_var_set,
            get_read_only=lambda: self.data_db_readonly,
            on_groups_changed=self._on_groups_changed_from_stamm,
            get_versand_puffer=lambda: self.versand_puffer,
            on_versand_puffer_changed=self._on_versand_puffer_changed,
        )
        self.stamm_view.pack(fill=tk.BOTH, expand=True)

        self.preise_tab = PreiseAnpassungenTab(
            self.tab_preise,
            get_db_path=lambda: self.data_db_path,
            get_read_only=lambda: self.data_db_readonly,
            puffer=self.versand_puffer,
            on_after_recalc=self._on_after_precalc_tab,
            on_open_mail_tab=self._open_serie_for_mode,
        )
        self.preise_tab.pack(fill=tk.BOTH, expand=True)

        self.notebook.bind("<<NotebookTabChanged>>", lambda _e: self._on_tab_changed())

        status_box = ttk.Frame(bottom)
        status_box.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 12))

        self.status_var = tk.StringVar(value=f"Bereit | {APP_VERSION} | me.db: {self.me_db_path.name}")
        ttk.Label(
            status_box,
            textvariable=self.status_var,
            foreground="#243b53",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor=tk.W)

        self.progress = ttk.Progressbar(status_box, mode="determinate", length=300)
        self.progress.pack(anchor=tk.W, pady=(2, 0))

        self.btn_exit = self._make_btn(bottom, "Beenden (F4)", self._on_exit, palette="blue", width=116, height=32)
        self.btn_exit.pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_stop = self._make_btn(
            bottom, "Stopp", self._request_stop, palette="red", width=86, height=32, state=tk.DISABLED
        )
        self.btn_stop.pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_save = self._make_btn(
            bottom, "Einstellungen speichern", self._save_settings_from_ui, palette="blue", width=178, height=32
        )
        self.btn_save.pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_preview = self._make_btn(
            bottom, "Vorschau / Dry-Run", self._open_dry_run_preview, palette="blue", width=156, height=32
        )
        self.btn_preview.pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_run = self._make_btn(
            bottom, "PDF / Druck / Mail starten", self._run_generation, palette="primary", width=205, height=34
        )
        self.btn_run.pack(side=tk.RIGHT)

        self._sync_footer_actions()

    def _on_after_precalc_tab(self) -> None:
        self._reload_stamm_view()
        self._on_versand_puffer_changed()

    def _on_versand_puffer_changed(self) -> None:
        if hasattr(self, "preise_tab"):
            self.preise_tab.refresh_buffer_status()
        self._refresh_versand_mode_banner()

    def _open_serie_for_mode(self, mode: str = "price_change") -> None:
        if mode == "price_change":
            self.versand_puffer.mode = "price_change" if self.versand_puffer.price_change_customers else "standard"
        self._refresh_versand_mode_banner()
        self.notebook.select(self.tab_serie)

    def _refresh_versand_mode_banner(self) -> None:
        if not hasattr(self, "lbl_versand_mode"):
            return
        cnt = len(self.versand_puffer.price_change_customers)
        if self.versand_puffer.mode == "price_change" and cnt > 0:
            self.lbl_versand_mode.configure(
                text=f"Quelle: Preisänderung ({cnt} Kunden vorgemerkt – getrennt vom Standard-Serienbrief)",
                foreground="#166534",
            )
        else:
            self.lbl_versand_mode.configure(
                text="Quelle: Standard (Stammdaten / Gruppen / CSV)",
                foreground="#486581",
            )

    def _on_groups_changed_from_stamm(self) -> None:
        self._reload_groups_ui()
        if self.v_source_mode.get() == "Datenbank (data.db)":
            self._load_records_from_db(preserve_selection=True)

    def _on_tab_changed(self) -> None:
        self._close_baustein_popup()
        self._sync_footer_actions()
        current_tab = self.notebook.select()
        if current_tab == str(self.tab_preise):
            self.preise_tab.refresh_buffer_status()
        elif current_tab == str(self.tab_serie):
            self._refresh_versand_mode_banner()
            if self.v_source_mode.get() == "Datenbank (data.db)":
                self._reload_groups_ui()
                db_sig = (str(self.data_db_path or ""), bool(self.data_db_readonly))
                if not self.records or self._db_records_loaded_for != db_sig:
                    self._load_records_from_db(preserve_selection=True)
                else:
                    self._sync_selected_indices_from_keys()
                    self._populate_tree()
                    self._update_rec_count_label()
        elif current_tab == str(self.tab_anhang):
            self._refresh_mail_tpl_hint()
            self._reload_profiles()
            self._refresh_printer_choices()
        elif current_tab == str(self.tab_cfg):
            self._refresh_logo_choices()
            self._refresh_backup_status()

    def _sync_footer_actions(self) -> None:
        current_tab = self.notebook.select()
        is_cfg = current_tab == str(self.tab_cfg)
        if is_cfg:
            if not self.btn_save.winfo_manager():
                self.btn_save.pack(side=tk.RIGHT, padx=(6, 0), before=self.btn_preview)
        else:
            if self.btn_save.winfo_manager():
                self.btn_save.pack_forget()

        has_output = bool(self.v_out_pdf.get() or self.v_out_print.get() or self.v_out_mail.get())
        if self._is_running:
            self.btn_run.configure(state=tk.DISABLED)
            self.btn_preview.configure(state=tk.DISABLED)
        else:
            self.btn_run.configure(state=tk.NORMAL if has_output else tk.DISABLED)
            self.btn_preview.configure(state=tk.NORMAL)

    def status_var_set(self, msg: str) -> None:
        if hasattr(self, "status_var"):
            self.status_var.set(msg)

    # ------------------------------------------------------ Tab 1: Brieftext
    def _build_tab_einzel(self) -> None:
        f = self.tab_einzel
        f.columnconfigure(0, weight=1)
        f.rowconfigure(2, weight=1)

        self.v_einzel_aktiv = tk.BooleanVar(value=False)
        self.v_firma = tk.StringVar()
        self.v_person = tk.StringVar()
        self.v_abteilung_e = tk.StringVar()
        self.v_strasse = tk.StringVar()
        self.v_plz_ort = tk.StringVar()
        self.v_anrede = tk.StringVar(value="Sehr geehrte Damen und Herren,")
        self.v_datum = tk.StringVar(value=format_german_date())
        self.v_betreff = tk.StringVar()
        self.v_mail_to = tk.StringVar()

        top = ttk.Frame(f)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        top.columnconfigure(3, weight=1)

        ttk.Checkbutton(
            top,
            text="Einzelbrief-Empfänger aktiv",
            variable=self.v_einzel_aktiv,
            command=self._on_einzel_toggle,
        ).grid(row=0, column=0, sticky="w")
        self.btn_einzel_dialog = self._make_btn(
            top,
            "Empfänger / Briefdaten bearbeiten…",
            self._open_einzel_dialog,
            palette="blue",
            width=235,
            height=28,
            state=tk.DISABLED,
        )
        self.btn_einzel_dialog.grid(row=0, column=1, sticky="w", padx=(10, 16))

        ttk.Label(top, text="Betreff:", font=("Segoe UI", 10, "bold")).grid(row=0, column=2, sticky="e", padx=(0, 6))
        ttk.Entry(top, textvariable=self.v_betreff).grid(row=0, column=3, sticky="ew")

        self.lbl_einzel_summary = ttk.Label(
            f,
            text="Einzelbrief aus – im Serienbrief-Tab wird die gewählte Quelle genutzt.",
            foreground="#486581",
        )
        self.lbl_einzel_summary.grid(row=1, column=0, sticky="w", pady=(0, 6))

        body_box = ttk.LabelFrame(f, text="Brieftext / Mailtext", padding=8)
        body_box.grid(row=2, column=0, sticky="nsew")
        body_box.columnconfigure(0, weight=1)
        body_box.rowconfigure(2, weight=1)

        body_hdr = ttk.Frame(body_box)
        body_hdr.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        ttk.Label(body_hdr, text="Text (Platzhalter wie [bm_Logo], [bm_Absenderzeile] oder [bm_Unterschrift]):").pack(
            side="left"
        )
        self._make_btn(
            body_hdr, "Platzhalter verwalten…", self._open_placeholder_manager, palette="blue", width=165, height=28
        ).pack(side="right")
        self._make_btn(
            body_hdr, "Platzhalter einfügen…", self._open_placeholder_menu, palette="blue", width=165, height=28
        ).pack(side="right", padx=(0, 6))

        tool_bar = ttk.Frame(body_box)
        tool_bar.grid(row=1, column=0, sticky="ew", pady=(0, 6))
        tool_bar.columnconfigure(2, weight=1)

        self._make_btn(tool_bar, "gesamten Inhalt kopieren", self._copy_all_body, palette="blue", width=172, height=28).grid(
            row=0, column=0, sticky="w", padx=(0, 6)
        )
        self._make_btn(tool_bar, "Inhalt einfügen", self._paste_body, palette="blue", width=124, height=28).grid(
            row=0, column=1, sticky="w"
        )

        right_tools = ttk.Frame(tool_bar)
        right_tools.grid(row=0, column=3, sticky="e")

        ttk.Label(right_tools, text="Textbaustein:").pack(side="left", padx=(0, 4))
        self.v_baustein = tk.StringVar()
        self.ent_baustein = ttk.Entry(right_tools, textvariable=self.v_baustein, width=22)
        self.ent_baustein.pack(side="left", padx=(0, 2))
        self.btn_baustein_popup = self._make_btn(
            right_tools, "▼", self._toggle_baustein_popup, palette="blue", width=32, height=28
        )
        self.btn_baustein_popup.pack(side="left", padx=(0, 6))
        self._make_btn(
            right_tools, "Als Textbaustein speichern", self._save_baustein, palette="blue", width=182, height=28
        ).pack(side="left", padx=(0, 6))
        self._make_btn(
            right_tools, "Import…", self._open_baustein_import_dialog, palette="blue", width=92, height=28
        ).pack(side="left", padx=(0, 6))
        self._make_btn(
            right_tools, "Text aus .docx / .txt laden…", self._import_body_text, palette="blue", width=196, height=28
        ).pack(side="left")

        self.txt_body = scrolledtext.ScrolledText(body_box, height=14, wrap="word")
        self.txt_body.grid(row=2, column=0, sticky="nsew")

    def _copy_all_body(self) -> None:
        text = self.txt_body.get("1.0", "end-1c")
        if not text.strip():
            self.status_var_set("Nichts zum Kopieren vorhanden.")
            return
        self.clipboard_clear()
        self.clipboard_append(text)
        self.status_var_set("Gesamter Brieftext in die Zwischenablage kopiert.")

    def _paste_body(self) -> None:
        try:
            clip = self.clipboard_get()
        except tk.TclError:
            self.status_var_set("Zwischenablage leer oder kein Text vorhanden.")
            return
        if not isinstance(clip, str) or not clip.strip():
            self.status_var_set("Zwischenablage leer oder kein Text vorhanden.")
            return
        current = self.txt_body.get("1.0", "end-1c")
        if current.strip():
            if not messagebox.askyesno("Vorhandenen Inhalt ersetzen?", "Vorhandenen Inhalt ersetzen?", parent=self):
                return
        self.txt_body.delete("1.0", "end")
        self.txt_body.insert("1.0", clip)
        self.status_var_set("Inhalt aus Zwischenablage eingefügt.")

    def _collect_textbausteine(self) -> list[tuple[str, str, bool]]:
        items: list[tuple[str, str, bool]] = []
        conn = connect_sqlite(self.me_db_path, read_only=False)
        try:
            for r in conn.execute("SELECT name FROM textbausteine ORDER BY name COLLATE NOCASE").fetchall():
                name = str(r["name"])
                items.append((name, name, False))
        finally:
            conn.close()
        if self.data_db_path and self.data_db_path.exists():
            try:
                conn_d = connect_sqlite(self.data_db_path, read_only=True)
                try:
                    existing_names = {real for _, real, is_t in items if not is_t}
                    for r in conn_d.execute("SELECT name FROM textbausteine ORDER BY name COLLATE NOCASE").fetchall():
                        name = str(r["name"])
                        lbl = f"[Team] {name}"
                        if name not in existing_names:
                            items.append((lbl, name, True))
                finally:
                    conn_d.close()
            except Exception:
                pass
        return items

    def _reload_textbausteine(self) -> None:
        self._baustein_items = self._collect_textbausteine()
        if self._baustein_popup is not None and self._baustein_popup.winfo_exists():
            self._rebuild_baustein_popup_rows()

    def _close_baustein_popup(self) -> None:
        if self._baustein_popup is not None:
            try:
                if self._baustein_popup.winfo_exists():
                    self._baustein_popup.destroy()
            except Exception:
                pass
            self._baustein_popup = None

    def _toggle_baustein_popup(self) -> None:
        if self._baustein_popup is not None and self._baustein_popup.winfo_exists():
            self._close_baustein_popup()
            write_log("INFO", "Textbaustein-Popup geschlossen.")
            return

        self._reload_textbausteine()
        self.update_idletasks()

        pop = tk.Toplevel(self)
        pop.wm_overrideredirect(True)
        pop.configure(bg="#94a3b8", padx=1, pady=1)

        x = self.ent_baustein.winfo_rootx()
        y = self.btn_baustein_popup.winfo_rooty() + self.btn_baustein_popup.winfo_height() + 2
        w = max(340, (self.btn_baustein_popup.winfo_rootx() + self.btn_baustein_popup.winfo_width()) - x)
        pop.wm_geometry(f"{w}x280+{x}+{y}")

        top_hdr = tk.Frame(pop, bg="#e2e8f0", padx=6, pady=3)
        top_hdr.pack(fill=tk.X)
        tk.Label(
            top_hdr,
            text="Textbausteine (Klick = Einfügen · ✎ = Umbenennen · × = Löschen)",
            bg="#e2e8f0",
            fg="#0f172a",
            font=("Segoe UI", 8, "bold"),
        ).pack(side=tk.LEFT)
        tk.Button(
            top_hdr,
            text="×",
            relief=tk.FLAT,
            bg="#e2e8f0",
            fg="#334155",
            font=("Segoe UI", 9, "bold"),
            command=self._close_baustein_popup,
        ).pack(side=tk.RIGHT)

        inner = tk.Frame(pop, bg="#ffffff")
        inner.pack(fill=tk.BOTH, expand=True)
        inner.columnconfigure(0, weight=1)
        inner.rowconfigure(0, weight=1)

        canvas = tk.Canvas(inner, bg="#ffffff", highlightthickness=0)
        sb = ModernScrollbar(inner, orient="vertical", command=canvas.yview)
        rows_frame = tk.Frame(canvas, bg="#ffffff")
        rows_frame.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        win_id = canvas.create_window((0, 0), window=rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win_id, width=e.width))
        canvas.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")

        self._baustein_popup = pop
        self._baustein_rows_frame = rows_frame
        self._rebuild_baustein_popup_rows()

        pop.lift()
        try:
            pop.attributes("-topmost", True)
            pop.after(120, lambda: pop.winfo_exists() and pop.attributes("-topmost", False))
        except Exception:
            pass
        pop.bind("<Escape>", lambda _e: self._close_baustein_popup())
        write_log("INFO", f"Textbaustein-Popup geöffnet ({len(self._baustein_items)} Einträge).")

    def _rebuild_baustein_popup_rows(self) -> None:
        if not hasattr(self, "_baustein_rows_frame") or not self._baustein_rows_frame.winfo_exists():
            return
        for w in self._baustein_rows_frame.winfo_children():
            w.destroy()

        items = getattr(self, "_baustein_items", [])
        if not items:
            tk.Label(
                self._baustein_rows_frame,
                text="(Keine Textbausteine vorhanden)",
                bg="#ffffff",
                fg="#64748b",
                pady=10,
            ).pack(fill=tk.X)
            return

        for display_lbl, real_name, is_team in items:
            row = tk.Frame(self._baustein_rows_frame, bg="#ffffff", padx=6, pady=2)
            row.pack(fill=tk.X)

            btn_insert = tk.Button(
                row,
                text=display_lbl,
                anchor="w",
                relief=tk.FLAT,
                bg="#ffffff",
                activebackground="#e0f2fe",
                fg="#0f172a",
                font=("Segoe UI", 9),
                command=lambda lbl=display_lbl: self._insert_baustein_by_label(lbl),
            )
            btn_insert.pack(side=tk.LEFT, fill=tk.X, expand=True)

            can_edit = (not is_team) or (
                self.data_db_path is not None and self.data_db_path.exists() and not self.data_db_readonly
            )

            btn_rename = tk.Button(
                row,
                text="✎",
                width=2,
                relief=tk.FLAT,
                bg="#f1f5f9" if can_edit else "#f8fafc",
                fg="#0f172a" if can_edit else "#94a3b8",
                activebackground="#e2e8f0",
                state=tk.NORMAL if can_edit else tk.DISABLED,
                command=lambda rn=real_name, tm=is_team: self._rename_baustein(rn, tm),
            )
            btn_rename.pack(side=tk.RIGHT, padx=(2, 0))

            btn_del = tk.Button(
                row,
                text="×",
                width=2,
                relief=tk.FLAT,
                bg="#fee2e2" if can_edit else "#f8fafc",
                fg="#991b1b" if can_edit else "#94a3b8",
                activebackground="#fecaca",
                font=("Segoe UI", 9, "bold"),
                state=tk.NORMAL if can_edit else tk.DISABLED,
                command=lambda rn=real_name, tm=is_team: self._delete_baustein(rn, tm),
            )
            btn_del.pack(side=tk.RIGHT, padx=(2, 0))

            tk.Frame(self._baustein_rows_frame, bg="#f1f5f9", height=1).pack(fill=tk.X)

    def _insert_baustein_by_label(self, choice: str) -> None:
        self.v_baustein.set(choice)
        self._close_baustein_popup()
        self._insert_selected_baustein()

    def _rename_baustein(self, real_name: str, is_team: bool) -> None:
        parent_win = self._baustein_popup if (self._baustein_popup and self._baustein_popup.winfo_exists()) else self
        if is_team:
            if not self.data_db_path or not self.data_db_path.exists():
                messagebox.showwarning("Keine data.db", "Keine Team-Datenbank verbunden.", parent=parent_win)
                return
            if self.data_db_readonly:
                messagebox.showwarning("Nur lesend", "Team-Bausteine sind im Read-Only-Modus gesperrt.", parent=parent_win)
                return
            target_db = self.data_db_path
        else:
            target_db = self.me_db_path

        new_name = simpledialog.askstring(
            "Textbaustein umbenennen",
            f"Neuer Name für „{real_name}“:",
            initialvalue=real_name,
            parent=parent_win,
        )
        if not new_name:
            return
        cleaned = new_name.strip()
        if not cleaned or cleaned == real_name:
            return

        conn = connect_sqlite(target_db, read_only=False)
        try:
            with conn:
                conn.execute(
                    "UPDATE textbausteine SET name=?, aktualisiert_am=datetime('now','localtime') WHERE name=?",
                    (cleaned, real_name),
                )
        except sqlite3.IntegrityError:
            messagebox.showwarning("Name vergeben", f"Ein Textbaustein namens „{cleaned}“ existiert bereits.", parent=parent_win)
            return
        finally:
            conn.close()

        display_new = f"[Team] {cleaned}" if is_team else cleaned
        if self.v_baustein.get().strip() in (real_name, f"[Team] {real_name}"):
            self.v_baustein.set(display_new)
        self._reload_textbausteine()
        self.status_var_set(f"Textbaustein umbenannt: {real_name} → {cleaned}")

    def _delete_baustein(self, real_name: str, is_team: bool) -> None:
        parent_win = self._baustein_popup if (self._baustein_popup and self._baustein_popup.winfo_exists()) else self
        if is_team:
            if not self.data_db_path or not self.data_db_path.exists():
                messagebox.showwarning("Keine data.db", "Keine Team-Datenbank verbunden.", parent=parent_win)
                return
            if self.data_db_readonly:
                messagebox.showwarning("Nur lesend", "Team-Bausteine sind im Read-Only-Modus gesperrt.", parent=parent_win)
                return
            target_db = self.data_db_path
            label = f"[Team] {real_name}"
        else:
            target_db = self.me_db_path
            label = real_name

        if not messagebox.askyesno("Textbaustein löschen", f"„{label}“ wirklich unwiderruflich löschen?", parent=parent_win):
            return

        conn = connect_sqlite(target_db, read_only=False)
        try:
            with conn:
                conn.execute("DELETE FROM textbausteine WHERE name=?", (real_name,))
        finally:
            conn.close()

        if self.v_baustein.get().strip() == label:
            self.v_baustein.set("")
        self._reload_textbausteine()
        self.status_var_set(f"Textbaustein gelöscht: {label}")

    def _insert_selected_baustein(self) -> None:
        choice = self.v_baustein.get().strip()
        if not choice:
            return
        content = ""
        if choice.startswith("[Team] ") and self.data_db_path and self.data_db_path.exists():
            real_name = choice[7:]
            conn_d = connect_sqlite(self.data_db_path, read_only=True)
            try:
                row = conn_d.execute("SELECT inhalt FROM textbausteine WHERE name=?", (real_name,)).fetchone()
                if row:
                    content = row["inhalt"]
            finally:
                conn_d.close()
        else:
            conn = connect_sqlite(self.me_db_path, read_only=False)
            try:
                row = conn.execute("SELECT inhalt FROM textbausteine WHERE name=?", (choice,)).fetchone()
                if row:
                    content = row["inhalt"]
            finally:
                conn.close()
        if content:
            self.txt_body.insert(tk.INSERT, content)

    def _save_baustein(self) -> None:
        text = self.txt_body.get("1.0", "end-1c").strip()
        if not text:
            messagebox.showinfo("Leer", "Kein Text zum Speichern vorhanden.", parent=self)
            return
        name = self.v_baustein.get().strip().removeprefix("[Team] ")
        if not name:
            name = f"Baustein_{datetime.datetime.now().strftime('%H%M%S')}"
        conn = connect_sqlite(self.me_db_path, read_only=False)
        try:
            with conn:
                conn.execute(
                    "INSERT INTO textbausteine(name, inhalt) VALUES(?, ?) "
                    "ON CONFLICT(name) DO UPDATE SET inhalt=excluded.inhalt, aktualisiert_am=datetime('now','localtime')",
                    (name, text),
                )
        finally:
            conn.close()
        self._reload_textbausteine()
        self.status_var_set(f"Textbaustein gespeichert: {name}")

    def _open_baustein_import_dialog(self) -> None:
        paths = filedialog.askopenfilenames(
            parent=self,
            title="Textbausteine importieren (.docx / .txt)",
            filetypes=[("Word / Text", "*.docx *.txt"), ("Alle Dateien", "*.*")],
        )
        if not paths:
            return

        items: list[dict[str, Any]] = []
        for p in paths:
            fp = Path(p)
            try:
                txt = read_text_from_file(fp)
                items.append({"path": fp, "name": fp.stem, "text": txt, "error": ""})
            except Exception as exc:
                items.append({"path": fp, "name": fp.stem, "text": "", "error": str(exc)})

        target_team = (
            not self.data_db_readonly
            and self.data_db_path is not None
            and self.data_db_path.exists()
            and messagebox.askyesno(
                "Ziel wählen",
                "In gemeinsame Team-Bausteine (data.db) importieren?\n(Nein = lokal in me.db)",
                parent=self,
            )
        )
        target_db = self.data_db_path if target_team else self.me_db_path
        assert target_db is not None

        existing_names: set[str] = set()
        conn_r = connect_sqlite(target_db, read_only=True)
        try:
            existing_names = {str(r["name"]) for r in conn_r.execute("SELECT name FROM textbausteine").fetchall()}
        finally:
            conn_r.close()

        dlg = tk.Toplevel(self)
        dlg.title("Textbaustein-Import – Vorschau & Duplikate")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("760x480")

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(1, weight=1)

        dup_var = tk.StringVar(value="skip")
        dup_bar = ttk.Frame(frm)
        dup_bar.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Label(dup_bar, text="Bei vorhandenen Namen:").pack(side="left", padx=(0, 8))
        for val, lbl in (("skip", "Überspringen"), ("rename", "Umbenennen"), ("overwrite", "Überschreiben")):
            ttk.Radiobutton(dup_bar, text=lbl, variable=dup_var, value=val).pack(side="left", padx=(0, 10))

        tree = ttk.Treeview(frm, columns=("name", "status", "preview"), show="tree headings", height=10)
        tree.heading("#0", text="Import")
        tree.column("#0", width=65, anchor="center", stretch=False)
        tree.heading("name", text="Name")
        tree.column("name", width=210)
        tree.heading("status", text="Status")
        tree.column("status", width=120)
        tree.heading("preview", text="Vorschau")
        tree.column("preview", width=330)
        tree.grid(row=1, column=0, sticky="nsew")

        checked: dict[str, bool] = {}
        for idx, it in enumerate(items):
            iid = str(idx)
            is_dup = it["name"] in existing_names
            has_err = bool(it["error"])
            checked[iid] = not has_err
            status = "Fehler" if has_err else ("Duplikat" if is_dup else "Neu")
            prev = it["error"] if has_err else " ".join(it["text"].split())[:90]
            tree.insert("", tk.END, iid=iid, text="☑" if checked[iid] else "☐", values=(it["name"], status, prev))

        def toggle_row(event) -> None:
            iid = tree.identify_row(event.y)
            if not iid or items[int(iid)]["error"]:
                return
            checked[iid] = not checked[iid]
            tree.item(iid, text="☑" if checked[iid] else "☐")

        tree.bind("<ButtonRelease-1>", toggle_row)

        def do_import() -> None:
            mode = dup_var.get()
            imported = 0
            skipped = 0
            conn_w = connect_sqlite(target_db, read_only=False)
            try:
                with conn_w:
                    for idx, it in enumerate(items):
                        if not checked.get(str(idx)) or it["error"]:
                            continue
                        name = it["name"]
                        if name in existing_names:
                            if mode == "skip":
                                skipped += 1
                                continue
                            if mode == "rename":
                                n = 2
                                cand = f"{name}_{n}"
                                while cand in existing_names:
                                    n += 1
                                    cand = f"{name}_{n}"
                                name = cand
                        conn_w.execute(
                            "INSERT INTO textbausteine(name, inhalt) VALUES(?, ?) "
                            "ON CONFLICT(name) DO UPDATE SET inhalt=excluded.inhalt, aktualisiert_am=datetime('now','localtime')",
                            (name, it["text"]),
                        )
                        existing_names.add(name)
                        imported += 1
            finally:
                conn_w.close()
            dlg.destroy()
            self._reload_textbausteine()
            messagebox.showinfo("Import fertig", f"{imported} importiert, {skipped} übersprungen.", parent=self)

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, sticky="e", pady=(10, 0))
        self._make_btn(btns, "Abbrechen", dlg.destroy, palette="blue", width=110, height=30).pack(
            side="right", padx=(6, 0)
        )
        self._make_btn(btns, "Auswahl importieren", do_import, palette="primary", width=155, height=30).pack(
            side="right"
        )

    def _on_einzel_toggle(self) -> None:
        active = bool(self.v_einzel_aktiv.get())
        self.btn_einzel_dialog.configure(state=tk.NORMAL if active else tk.DISABLED)
        if active:
            self._update_einzel_summary()
        else:
            self.lbl_einzel_summary.configure(text="Einzelbrief aus – im Serienbrief-Tab wird die gewählte Quelle genutzt.")

    def _update_einzel_summary(self) -> None:
        parts = [
            p
            for p in (
                self.v_firma.get().strip(),
                self.v_person.get().strip(),
                self.v_plz_ort.get().strip(),
                self.v_betreff.get().strip(),
            )
            if p
        ]
        txt = " | ".join(parts) if parts else "Noch keine Empfängerdaten gepflegt."
        self.lbl_einzel_summary.configure(text=f"Aktiv: {txt}")

    def _open_einzel_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Einzelbrief – Empfänger & Briefdaten")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("540x360")

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        fields = [
            ("Firma / Institution:", self.v_firma),
            ("Person / Name:", self.v_person),
            ("Position / Zusatz:", self.v_abteilung_e),
            ("Straße / Hausnr.:", self.v_strasse),
            ("PLZ Ort:", self.v_plz_ort),
            ("Anrede:", self.v_anrede),
            ("Datum:", self.v_datum),
            ("Betreff:", self.v_betreff),
            ("E-Mail (optional):", self.v_mail_to),
        ]
        for idx, (label, var) in enumerate(fields):
            ttk.Label(frm, text=label).grid(row=idx, column=0, sticky="w", pady=3, padx=(0, 8))
            ttk.Entry(frm, textvariable=var).grid(row=idx, column=1, sticky="ew", pady=3)

        btns = ttk.Frame(dlg, padding=(12, 0, 12, 12))
        btns.pack(fill=tk.X)
        self._make_btn(
            btns,
            "Übernehmen",
            lambda: (self._update_einzel_summary(), dlg.destroy()),
            palette="primary",
            width=120,
            height=30,
        ).pack(side="right")

    def _open_placeholder_menu(self) -> None:
        self._refresh_placeholders()
        menu = tk.Menu(self, tearoff=0)
        for code, label in self.placeholder_items:
            menu_label = f"{code}  –  {label}" if label else code
            menu.add_command(label=menu_label, command=lambda p=code: self.txt_body.insert(tk.INSERT, p))
        menu.tk_popup(self.winfo_pointerx(), self.winfo_pointery())

    def _open_placeholder_manager(self) -> None:
        if not self.data_db_path or not self.data_db_path.exists():
            messagebox.showwarning("Keine data.db", "Bitte zuerst eine data.db verbinden.", parent=self)
            return
        if self.data_db_readonly:
            messagebox.showwarning(
                "Nur lesend",
                "data.db ist schreibgeschützt (Read-only). Platzhalter können nicht geändert werden.",
                parent=self,
            )
            return

        dlg = tk.Toplevel(self)
        dlg.title("Platzhalter verwalten (data.db)")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("560x430")

        conn = connect_sqlite(self.data_db_path, read_only=False)
        try:
            rows = conn.execute("SELECT code, label, sort_order FROM placeholders ORDER BY sort_order, code").fetchall()
            if not rows:
                with conn:
                    for i, (code, label) in enumerate(DEFAULT_PLACEHOLDER_ITEMS, start=1):
                        conn.execute(
                            "INSERT OR IGNORE INTO placeholders(code, label, sort_order) VALUES(?, ?, ?)",
                            (code, label, i * 10),
                        )
        finally:
            conn.close()

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)

        lb = tk.Listbox(frm, height=12)
        lb.pack(fill=tk.BOTH, expand=True, pady=(0, 8))

        def reload_list() -> None:
            lb.delete(0, tk.END)
            c = connect_sqlite(self.data_db_path, read_only=True)
            try:
                for r in c.execute("SELECT code, label, sort_order FROM placeholders ORDER BY sort_order, code").fetchall():
                    lb.insert(tk.END, f"{int(r['sort_order']):03d} | {r['code']} | {r['label'] or ''}")
            finally:
                c.close()

        reload_list()

        edit_row = ttk.Frame(frm)
        edit_row.pack(fill=tk.X, pady=(0, 6))
        v_code = tk.StringVar()
        v_label = tk.StringVar()
        v_sort = tk.StringVar(value="100")

        ttk.Label(edit_row, text="Code:").grid(row=0, column=0, sticky="w", padx=(0, 4))
        ttk.Entry(edit_row, textvariable=v_code, width=22).grid(row=0, column=1, sticky="ew", padx=(0, 8))
        ttk.Label(edit_row, text="Beschreibung:").grid(row=0, column=2, sticky="w", padx=(0, 4))
        ttk.Entry(edit_row, textvariable=v_label, width=18).grid(row=0, column=3, sticky="ew", padx=(0, 8))
        ttk.Label(edit_row, text="Sort.:").grid(row=0, column=4, sticky="w", padx=(0, 4))
        ttk.Entry(edit_row, textvariable=v_sort, width=6).grid(row=0, column=5, sticky="w")

        def on_select(_e=None) -> None:
            sel = lb.curselection()
            if not sel:
                return
            parts = [p.strip() for p in lb.get(sel[0]).split("|", 2)]
            if len(parts) == 3:
                v_sort.set(parts[0])
                v_code.set(parts[1])
                v_label.set(parts[2])

        lb.bind("<<ListboxSelect>>", on_select)

        def save_item() -> None:
            code = v_code.get().strip()
            if not code:
                return
            if not code.startswith("["):
                code = f"[{code}"
            if not code.endswith("]"):
                code = f"{code}]"
            try:
                sort_n = int(v_sort.get().strip() or "100")
            except ValueError:
                sort_n = 100
            c = connect_sqlite(self.data_db_path, read_only=False)
            try:
                with c:
                    c.execute(
                        "INSERT INTO placeholders(code, label, sort_order) VALUES(?, ?, ?) "
                        "ON CONFLICT(code) DO UPDATE SET label=excluded.label, sort_order=excluded.sort_order",
                        (code, v_label.get().strip(), sort_n),
                    )
            finally:
                c.close()
            self._refresh_placeholders()
            reload_list()

        def delete_item() -> None:
            code = v_code.get().strip()
            if not code:
                return
            c = connect_sqlite(self.data_db_path, read_only=False)
            try:
                with c:
                    c.execute("DELETE FROM placeholders WHERE code=?", (code,))
            finally:
                c.close()
            v_code.set("")
            v_label.set("")
            self._refresh_placeholders()
            reload_list()

        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X)
        self._make_btn(btns, "Speichern / Neu", save_item, palette="blue", width=130, height=28).pack(
            side="left", padx=(0, 6)
        )
        self._make_btn(btns, "Löschen", delete_item, palette="red", width=95, height=28).pack(side="left")
        self._make_btn(btns, "Schließen", dlg.destroy, palette="blue", width=105, height=28).pack(side="right")

    def _import_body_text(self) -> None:
        init_dir = self.v_dir_import.get() or str(Path.home())
        p = filedialog.askopenfilename(
            parent=self,
            initialdir=init_dir,
            title="Textvorlage (.docx / .txt) laden",
            filetypes=[("Word / Text", "*.docx *.txt"), ("Alle Dateien", "*.*")],
        )
        if not p:
            return
        try:
            content = read_text_from_file(Path(p))
            self.txt_body.delete("1.0", "end")
            self.txt_body.insert("1.0", content)
            self.status_var_set(f"Text geladen aus: {Path(p).name}")
            write_log("INFO", f"Brieftext importiert aus {p}")
        except Exception as exc:
            messagebox.showerror("Import-Fehler", str(exc), parent=self)
            write_log("ERROR", f"Textimport fehlgeschlagen ({p}): {exc}")

    # ------------------------------------------------------ Tab 2: Serienbrief
    def _build_tab_serie(self) -> None:
        f = self.tab_serie
        f.columnconfigure(1, weight=1)
        f.rowconfigure(5, weight=1)

        self.v_source_mode = tk.StringVar(value="CSV / Excel-Datei")
        self.v_import_file = tk.StringVar()
        self.v_filter_col = tk.StringVar(value="Alle Spalten")
        self.v_filter_text = tk.StringVar()

        top_bar = ttk.Frame(f)
        top_bar.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 6))

        ttk.Label(top_bar, text="Quelle:").pack(side="left", padx=(0, 6))
        self.cmb_source = ttk.Combobox(
            top_bar,
            textvariable=self.v_source_mode,
            state="readonly",
            width=24,
            values=["Datenbank (data.db)", "CSV / Excel-Datei"],
        )
        self.cmb_source.pack(side="left", padx=(0, 10))
        self.cmb_source.bind("<<ComboboxSelected>>", lambda _e: self._on_source_mode_changed())

        self.lbl_versand_mode = ttk.Label(
            top_bar,
            text="Quelle: Standard (Stammdaten / Gruppen / CSV)",
            font=("Segoe UI", 9, "bold"),
            foreground="#486581",
        )
        self.lbl_versand_mode.pack(side="left")

        self.grp_bar = ttk.LabelFrame(f, text="Empfänger-Gruppen (wiederkehrend, deduplicated)", padding=(6, 3))
        self.grp_bar.grid(row=1, column=0, columnspan=3, sticky="ew", pady=(0, 6))
        self.grp_bar.columnconfigure(0, weight=1)
        self.grp_inner = ttk.Frame(self.grp_bar)
        self.grp_inner.grid(row=0, column=0, sticky="ew")
        self._make_btn(self.grp_bar, "Gruppen…", self._open_serie_groups_dialog, palette="blue", width=105, height=28).grid(
            row=0, column=1, padx=(8, 0)
        )

        self.lbl_file = ttk.Label(f, text="CSV/Excel-Datei:")
        self.lbl_file.grid(row=2, column=0, sticky="w", padx=(0, 8))
        self.ent_file = ttk.Entry(f, textvariable=self.v_import_file)
        self.ent_file.grid(row=2, column=1, sticky="ew")
        self.btn_import_file = self._make_btn(
            f, "Importieren…", self._browse_import_file, palette="blue", width=120, height=28
        )
        self.btn_import_file.grid(row=2, column=2, padx=(6, 0))

        flt_bar = ttk.Frame(f)
        flt_bar.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(8, 2))
        ttk.Label(flt_bar, text="Filter:").pack(side="left", padx=(0, 6))
        self.cmb_filter_col = ttk.Combobox(
            flt_bar, textvariable=self.v_filter_col, state="readonly", width=18, values=["Alle Spalten"]
        )
        self.cmb_filter_col.pack(side="left", padx=(0, 6))
        self.cmb_filter_col.bind("<<ComboboxSelected>>", lambda _e: self._schedule_filter())

        ent_flt = ttk.Entry(flt_bar, textvariable=self.v_filter_text, width=28)
        ent_flt.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ent_flt.bind("<KeyRelease>", lambda _e: self._schedule_filter())
        self._make_btn(flt_bar, "Filter löschen", self._clear_filter, palette="blue", width=116, height=28).pack(
            side="left"
        )

        sel_bar = ttk.Frame(f)
        sel_bar.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(4, 4))
        self._make_btn(sel_bar, "Alle an", self._select_all_records, palette="blue", width=82, height=26).pack(
            side="left", padx=(0, 4)
        )
        self._make_btn(sel_bar, "Alle aus", self._deselect_all_records, palette="blue", width=82, height=26).pack(
            side="left", padx=(0, 10)
        )
        self._make_btn(sel_bar, "Gefilterte an", self._select_visible_records, palette="blue", width=112, height=26).pack(
            side="left", padx=(0, 4)
        )
        self._make_btn(
            sel_bar, "Gefilterte aus", self._deselect_visible_records, palette="blue", width=112, height=26
        ).pack(side="left", padx=(0, 10))
        ttk.Label(sel_bar, text="Klick auf Zeile schaltet ☑ / ☐ · Spaltenkopf öffnet Filter.").pack(side="left")

        tree_wrap = ttk.Frame(f)
        tree_wrap.grid(row=5, column=0, columnspan=3, sticky="nsew")
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(tree_wrap, show="tree headings", height=10)
        self.tree.heading("#0", text="Aktiv")
        self.tree.column("#0", width=62, minwidth=62, stretch=False, anchor="center")
        self.tree.grid(row=0, column=0, sticky="nsew")

        ysb = ModernScrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        xsb = ModernScrollbar(tree_wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.tree.bind("<ButtonRelease-1>", self._on_tree_click)
        self.tree.bind("<Button-3>", self._on_header_right_click)

        self.var_rec_count = tk.StringVar(value="Keine Datensätze geladen.")
        ttk.Label(f, textvariable=self.var_rec_count).grid(row=6, column=0, columnspan=3, sticky="w", pady=(4, 0))

    def _open_serie_groups_dialog(self) -> None:
        if not self.data_db_path or not self.data_db_path.exists():
            messagebox.showwarning("Keine data.db", "Bitte zuerst eine data.db verbinden.", parent=self)
            return
        if hasattr(self.stamm_view, "_open_groups_dialog"):
            self.stamm_view._open_groups_dialog()

    def _reload_groups_ui(self) -> None:
        for w in self.grp_inner.winfo_children():
            w.destroy()
        self.group_vars.clear()
        if not self.data_db_path or not self.data_db_path.exists():
            ttk.Label(self.grp_inner, text="(keine data.db verbunden)", foreground="#666666").pack(side="left")
            return
        try:
            conn = connect_sqlite(self.data_db_path, read_only=True)
            try:
                rows = conn.execute("SELECT id, name FROM groups ORDER BY name").fetchall()
            finally:
                conn.close()
        except Exception:
            rows = []
        if not rows:
            ttk.Label(self.grp_inner, text="(keine Gruppen angelegt)", foreground="#666666").pack(side="left")
            return
        for r in rows:
            gid = int(r["id"])
            var = tk.BooleanVar(value=False)
            self.group_vars[gid] = var
            ttk.Checkbutton(
                self.grp_inner, text=str(r["name"]), variable=var, command=self._apply_group_selection
            ).pack(side="left", padx=(0, 10))

    def _apply_group_selection(self) -> None:
        active_gids = [gid for gid, v in self.group_vars.items() if v.get()]
        if not active_gids or not self.data_db_path or not self.data_db_path.exists():
            return
        placeholders = ",".join("?" for _ in active_gids)
        conn = connect_sqlite(self.data_db_path, read_only=True)
        try:
            rows = conn.execute(
                f"SELECT DISTINCT contact_id FROM contact_groups WHERE group_id IN ({placeholders})",
                active_gids,
            ).fetchall()
            member_ids = {int(r["contact_id"]) for r in rows}
        finally:
            conn.close()
        matched = {i for i, rec in enumerate(self.records) if int(rec.get("id") or -1) in member_ids}
        self.selected_indices = matched
        self._sync_selected_keys_from_indices()
        self._populate_tree()
        self._update_rec_count_label()

    def _schedule_filter(self) -> None:
        if self._filter_after_id is not None:
            self.after_cancel(self._filter_after_id)
        self._filter_after_id = self.after(180, self._apply_filter)

    def _init_source_mode(self) -> None:
        if self.data_db_path and self.data_db_path.exists():
            self.v_source_mode.set("Datenbank (data.db)")
            self._apply_source_visibility()
            self._reload_groups_ui()
            self._load_records_from_db(preserve_selection=False)
        else:
            self.v_source_mode.set("CSV / Excel-Datei")
            self._apply_source_visibility()

    def _on_source_mode_changed(self) -> None:
        mode = self.v_source_mode.get()
        if mode == "Datenbank (data.db)" and (not self.data_db_path or not self.data_db_path.exists()):
            messagebox.showinfo(
                "Keine data.db verbunden",
                "Es ist keine data.db verbunden. Wechsle auf CSV / Excel-Datei.",
                parent=self,
            )
            self.v_source_mode.set("CSV / Excel-Datei")
            self._apply_source_visibility()
            return

        self._apply_source_visibility()
        if self.v_source_mode.get() == "Datenbank (data.db)":
            self._reload_groups_ui()
            self._load_records_from_db(preserve_selection=False)
        else:
            imp_path = Path(self.v_import_file.get().strip()) if self.v_import_file.get().strip() else None
            if imp_path and imp_path.exists():
                self._load_records_from_path(imp_path, activate_serie=True, preserve_selection=False)
            else:
                self.records = []
                self.visible_indices = []
                self.selected_indices.clear()
                self.selected_record_keys.clear()
                self.column_filters.clear()
                self._db_records_loaded_for = None
                self._populate_tree()
                self._update_rec_count_label()

    def _apply_source_visibility(self) -> None:
        is_db = self.v_source_mode.get() == "Datenbank (data.db)"
        if is_db:
            self.lbl_file.grid_remove()
            self.ent_file.grid_remove()
            self.btn_import_file.grid_remove()
        else:
            self.lbl_file.grid()
            self.ent_file.grid()
            self.btn_import_file.grid()

    def _load_records_from_db(self, preserve_selection: bool = True) -> None:
        if not self.data_db_path or not self.data_db_path.exists():
            return
        if not preserve_selection:
            self.selected_record_keys.clear()

        conn = connect_sqlite(self.data_db_path, read_only=True)
        try:
            cols_info = {str(r["name"]) for r in conn.execute("PRAGMA table_info(kunden)").fetchall()}

            def col_expr(name: str, alias: str) -> str:
                return f"{name} AS {alias}" if name in cols_info else f"'' AS {alias}"

            order_by = "firma COLLATE NOCASE, id" if "firma" in cols_info else "id"
            sql = f"""
                SELECT
                    id AS id,
                    {col_expr("extern_key", "extern_key")},
                    {col_expr("firma", "Firma")},
                    {col_expr("person", "Person")},
                    {col_expr("abteilung", "Zusatz")},
                    {col_expr("strasse", "Strasse")},
                    {col_expr("plz", "PLZ")},
                    {col_expr("ort", "Ort")},
                    {col_expr("region", "Region")},
                    {col_expr("telefon", "Telefon")},
                    {col_expr("mail", "Mail")},
                    {col_expr("klasse_code", "Klasse")},
                    {col_expr("kategorie", "Kategorie")},
                    {col_expr("sendung_aktiv", "Aktiv")},
                    {col_expr("alter_preis", "AlterPreis")},
                    {col_expr("kostensteigerung_pct", "Kostensteigerung_Pct")},
                    {col_expr("steigerung_prozent", "Steigerung_Prozent")},
                    {col_expr("neuer_preis", "NeuerPreis")},
                    {col_expr("differenz", "Differenz")},
                    {col_expr("hinweis", "Hinweis")}
                FROM kunden
                ORDER BY {order_by}
            """
            rows = conn.execute(sql).fetchall()
            self.records = [dict(r) for r in rows]
        finally:
            conn.close()

        self._db_records_loaded_for = (str(self.data_db_path), bool(self.data_db_readonly))
        self.column_filters.clear()
        self._sync_selected_indices_from_keys()
        self.visible_indices = list(range(len(self.records)))
        cols = [c for c in (self.records[0].keys() if self.records else []) if c != "id"]
        self.cmb_filter_col["values"] = ["Alle Spalten"] + cols
        self.v_filter_col.set("Alle Spalten")
        self.v_filter_text.set("")
        self._populate_tree()
        self._update_rec_count_label()
        self.status_var_set(f"Quelle: data.db ({len(self.records)} Kunden, {len(self.selected_indices)} ausgewählt)")

    def _update_rec_count_label(self) -> None:
        if not self.records:
            self.var_rec_count.set("Keine Datensätze geladen.")
            return
        active_col_filters = sum(1 for s in self.column_filters.values() if s)
        flt_info = f" | Spaltenfilter aktiv: {active_col_filters}" if active_col_filters else ""
        self.var_rec_count.set(
            f"{len(self.selected_indices)} von {len(self.records)} ausgewählt | "
            f"Angezeigt: {len(self.visible_indices)}{flt_info}"
        )

    def _clear_filter(self) -> None:
        self.v_filter_col.set("Alle Spalten")
        self.v_filter_text.set("")
        self.column_filters.clear()
        self._apply_filter()

    def _apply_filter(self) -> None:
        self._filter_after_id = None
        if not self.records:
            self.visible_indices = []
            self._populate_tree()
            self._update_rec_count_label()
            return
        col = self.v_filter_col.get()
        needle = self.v_filter_text.get().strip().lower()

        matched: list[int] = []
        for idx, rec in enumerate(self.records):
            if needle:
                if col == "Alle Spalten":
                    if not any(needle in str(v).lower() for k, v in rec.items() if k != "id"):
                        continue
                else:
                    if needle not in str(rec.get(col, "")).lower():
                        continue

            col_ok = True
            for f_col, allowed in self.column_filters.items():
                if not allowed:
                    continue
                val = str(rec.get(f_col) or "").strip() or "(Leer)"
                if val not in allowed:
                    col_ok = False
                    break
            if col_ok:
                matched.append(idx)

        self.visible_indices = matched
        self._populate_tree()
        self._update_rec_count_label()

    def _on_header_right_click(self, event) -> None:
        if self.tree.identify_region(event.x, event.y) != "heading" or not self.records:
            return
        col_id = self.tree.identify_column(event.x)
        if col_id == "#0":
            return
        try:
            col_idx = int(col_id.replace("#", "")) - 1
        except ValueError:
            return
        cols = list(self.tree["columns"])
        if 0 <= col_idx < len(cols):
            self._open_column_filter_popup(cols[col_idx], event.x_root, event.y_root)

    def _open_column_filter_popup(self, col_name: str, x_root: int, y_root: int) -> None:
        values = sorted({str(r.get(col_name) or "").strip() or "(Leer)" for r in self.records})
        active_set = set(self.column_filters.get(col_name, set()))

        win = tk.Toplevel(self)
        win.title(f"Filter: {col_name}")
        win.transient(self)
        win.geometry(f"280x360+{x_root}+{y_root}")

        frm = ttk.Frame(win, padding=8)
        frm.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(frm, highlightthickness=0)
        sb = ModernScrollbar(frm, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        vars_map: dict[str, tk.BooleanVar] = {}
        for val in values:
            checked = (not active_set) or (val in active_set)
            v = tk.BooleanVar(value=checked)
            vars_map[val] = v
            ttk.Checkbutton(inner, text=val, variable=v).pack(anchor="w")

        btns = ttk.Frame(win, padding=8)
        btns.pack(fill=tk.X)

        def reset_col() -> None:
            self.column_filters.pop(col_name, None)
            win.destroy()
            self._update_headers()
            self._apply_filter()

        def apply_col() -> None:
            chosen = {val for val, v in vars_map.items() if v.get()}
            if len(chosen) == len(values) or not chosen:
                self.column_filters.pop(col_name, None)
            else:
                self.column_filters[col_name] = chosen
            win.destroy()
            self._update_headers()
            self._apply_filter()

        self._make_btn(btns, "Alle", reset_col, palette="blue", width=85, height=28).pack(side="left")
        self._make_btn(btns, "Übernehmen", apply_col, palette="primary", width=115, height=28).pack(side="right")

    def _update_headers(self) -> None:
        cols = list(self.tree["columns"])
        for c in cols:
            label = f"{c} ▾" if c in self.column_filters else c
            self.tree.heading(
                c,
                text=label,
                command=lambda col=c: self._open_column_filter_popup(col, self.winfo_pointerx(), self.winfo_pointery()),
            )

    def _on_tree_click(self, event) -> None:
        if self.tree.identify_region(event.x, event.y) == "heading":
            return
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        try:
            idx = int(row_id)
        except ValueError:
            return
        rec_key = self._record_key(self.records[idx])
        if idx in self.selected_indices:
            self.selected_indices.remove(idx)
            self.selected_record_keys.discard(rec_key)
            self.tree.item(row_id, text="☐")
        else:
            self.selected_indices.add(idx)
            self.selected_record_keys.add(rec_key)
            self.tree.item(row_id, text="☑")
        self._update_rec_count_label()

    def _select_all_records(self) -> None:
        if not self.records:
            return
        self.selected_indices = set(range(len(self.records)))
        self._sync_selected_keys_from_indices()
        for idx in self.visible_indices:
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☑")
        self._update_rec_count_label()

    def _deselect_all_records(self) -> None:
        if not self.records:
            return
        self.selected_indices.clear()
        self.selected_record_keys.clear()
        for idx in self.visible_indices:
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☐")
        self._update_rec_count_label()

    def _select_visible_records(self) -> None:
        for idx in self.visible_indices:
            self.selected_indices.add(idx)
            self.selected_record_keys.add(self._record_key(self.records[idx]))
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☑")
        self._update_rec_count_label()

    def _deselect_visible_records(self) -> None:
        for idx in self.visible_indices:
            self.selected_indices.discard(idx)
            self.selected_record_keys.discard(self._record_key(self.records[idx]))
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☐")
        self._update_rec_count_label()

    def _load_records_from_path(
        self, file_path: Path, activate_serie: bool = True, preserve_selection: bool = False
    ) -> None:
        if not preserve_selection:
            self.selected_record_keys.clear()
        self.records = read_records(file_path)
        self.column_filters.clear()
        self._sync_selected_indices_from_keys()
        self.visible_indices = list(range(len(self.records)))
        cols = list(self.records[0].keys()) if self.records else []
        self.cmb_filter_col["values"] = ["Alle Spalten"] + cols
        self.v_filter_col.set("Alle Spalten")
        self.v_filter_text.set("")
        self._populate_tree()
        if activate_serie:
            self.v_einzel_aktiv.set(False)
            self._on_einzel_toggle()
        self._update_rec_count_label()
        write_log("INFO", f"{len(self.records)} Datensätze importiert aus {file_path}")

    def _browse_import_file(self) -> None:
        init_dir = self.v_dir_import.get() or str(Path.home())
        p = filedialog.askopenfilename(
            parent=self,
            initialdir=init_dir,
            filetypes=[("Tabellen (CSV/Excel)", "*.csv *.xlsx *.xlsm *.xltx"), ("Alle Dateien", "*.*")],
        )
        if not p:
            return
        self.v_import_file.set(p)
        try:
            self._load_records_from_path(Path(p), activate_serie=True, preserve_selection=False)
        except Exception as exc:
            messagebox.showerror("Import-Fehler", str(exc), parent=self)
            write_log("ERROR", f"Import-Fehler bei {p}: {exc}")

    def _populate_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        if not self.records:
            self.tree["columns"] = []
            return
        cols = [c for c in self.records[0].keys() if c != "id"]
        self.tree["columns"] = cols
        self.tree.heading("#0", text="Aktiv")
        self.tree.column("#0", width=62, minwidth=62, stretch=False, anchor="center")
        self._update_headers()
        for c in cols:
            self.tree.column(c, width=135, anchor="w", stretch=False)
        for idx in self.visible_indices:
            rec = self.records[idx]
            mark = "☑" if idx in self.selected_indices else "☐"
            self.tree.insert("", "end", iid=str(idx), text=mark, values=[rec.get(c, "") for c in cols])

    # ------------------------------------------------------ Tab 3: Anlagen & Profile
    def _build_tab_anhang(self) -> None:
        f = self.tab_anhang
        f.columnconfigure(1, weight=1)
        f.rowconfigure(2, weight=1)

        prof_box = ttk.LabelFrame(f, text="Absender / Fußzeile (Team aus data.db, Privat aus me.db)", padding=8)
        prof_box.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 8))
        prof_box.columnconfigure(1, weight=1)

        self.v_profile_choice = tk.StringVar()
        ttk.Label(prof_box, text="Profil:").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.cmb_profile = ttk.Combobox(prof_box, textvariable=self.v_profile_choice, state="readonly")
        self.cmb_profile.grid(row=0, column=1, sticky="ew", padx=(0, 6))
        self.cmb_profile.bind("<<ComboboxSelected>>", lambda _e: self._on_profile_selected())

        self._make_btn(
            prof_box, "Als Standard speichern", self._save_default_profile, palette="blue", width=165, height=28
        ).grid(row=0, column=2, padx=(0, 4))
        self._make_btn(
            prof_box, "Anpassen (nur Lauf)…", self._open_temp_profile_override, palette="blue", width=156, height=28
        ).grid(row=0, column=3)

        self.lbl_profile_preview = ttk.Label(prof_box, text="(Kein Profil geladen)", foreground="#486581")
        self.lbl_profile_preview.grid(row=1, column=0, columnspan=4, sticky="w", pady=(4, 0))

        ttk.Label(f, text="Anlagen (werden ohne Kopf-/Fußzeile & Seitenzahl angehängt):").grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(0, 4)
        )
        self.lst_anhang = tk.Listbox(f, height=6)
        self.lst_anhang.grid(row=2, column=0, columnspan=2, sticky="nsew")
        ab = ttk.Frame(f)
        ab.grid(row=2, column=2, sticky="n", padx=(8, 0))
        self._make_btn(ab, "Hinzufügen…", self._add_attachment, palette="blue", width=124, height=28).pack(
            fill="x", pady=(0, 4)
        )
        self._make_btn(ab, "Entfernen", self._remove_attachment, palette="red", width=124, height=28).pack(fill="x")

        self.v_num_anhang = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            f, text="Anlagen mitnummerieren (Kopf-/Fußzeile behalten)", variable=self.v_num_anhang
        ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(6, 2))

        self.v_center_anhang = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            f,
            text="Anlagen vertikal mittig ausrichten (PageSetup.VerticalAlignment)",
            variable=self.v_center_anhang,
        ).grid(row=4, column=0, columnspan=3, sticky="w", pady=(0, 10))

        self.v_out_pdf = tk.BooleanVar(value=False)
        self.v_out_print = tk.BooleanVar(value=False)
        self.v_out_mail = tk.BooleanVar(value=False)
        self.v_pdf_dir = tk.StringVar()

        ttk.Label(f, text="PDF-Exportordner:").grid(row=5, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(f, textvariable=self.v_pdf_dir).grid(row=5, column=1, sticky="ew")
        self._make_btn(
            f, "Wählen…", lambda: self._browse_dir_into(self.v_pdf_dir), palette="blue", width=105, height=28
        ).grid(row=5, column=2, padx=(6, 0))

        self.v_printer_choice = tk.StringVar(value=SYSTEM_DEFAULT_PRINTER_LABEL)
        ttk.Label(f, text="Drucker (physisch):").grid(row=6, column=0, sticky="w", padx=(0, 8), pady=(8, 0))
        self.cmb_printer = ttk.Combobox(f, textvariable=self.v_printer_choice, state="readonly")
        self.cmb_printer.grid(row=6, column=1, sticky="ew", pady=(8, 0))
        pr_btns = ttk.Frame(f)
        pr_btns.grid(row=6, column=2, padx=(6, 0), pady=(8, 0))
        self._make_btn(pr_btns, "Standard speichern", self._save_default_printer, palette="blue", width=142, height=28).pack(
            side="left", padx=(0, 4)
        )
        self._make_btn(pr_btns, "↻", self._refresh_printer_choices, palette="blue", width=38, height=28).pack(
            side="left"
        )

        opts = ttk.Frame(f)
        opts.grid(row=7, column=0, columnspan=3, sticky="w", pady=(10, 0))
        ttk.Checkbutton(opts, text="Als PDF speichern", variable=self.v_out_pdf, command=self._sync_footer_actions).pack(
            side="left", padx=(0, 16)
        )
        ttk.Checkbutton(
            opts,
            text="Druck im Anschluss",
            variable=self.v_out_print,
            command=self._sync_footer_actions,
        ).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(
            opts,
            text="Direkt per Outlook senden (zentrale .oft)",
            variable=self.v_out_mail,
            command=self._sync_footer_actions,
        ).pack(side="left")

        self.v_mail_tpl_info = tk.StringVar(value="")
        ttk.Label(f, textvariable=self.v_mail_tpl_info, foreground="#486581").grid(
            row=8, column=0, columnspan=3, sticky="w", pady=(8, 0)
        )
        self._refresh_mail_tpl_hint()

    def _refresh_printer_choices(self) -> None:
        cfg = self._get_me_settings()
        saved = (cfg.get("default_printer_name") or "").strip()
        physical = list_physical_printers()
        values = [SYSTEM_DEFAULT_PRINTER_LABEL] + physical
        if saved and saved not in values:
            values.append(saved)
        self.cmb_printer["values"] = values

        if saved and saved in physical:
            self.v_printer_choice.set(saved)
        elif saved and saved not in physical:
            write_log("WARN", f"Gespeicherter Drucker '{saved}' nicht gefunden – Fallback auf Systemstandarddrucker.")
            self.v_printer_choice.set(SYSTEM_DEFAULT_PRINTER_LABEL)
            self.status_var_set(f"Drucker '{saved}' fehlt – Systemstandarddrucker aktiv.")
        else:
            self.v_printer_choice.set(SYSTEM_DEFAULT_PRINTER_LABEL)

    def _save_default_printer(self) -> None:
        choice = self.v_printer_choice.get().strip()
        to_save = "" if (not choice or choice == SYSTEM_DEFAULT_PRINTER_LABEL) else choice
        self._save_me_settings({"default_printer_name": to_save})
        self.status_var_set(f"Standarddrucker gespeichert: {to_save or SYSTEM_DEFAULT_PRINTER_LABEL}")

    def _get_active_printer_name(self) -> str | None:
        choice = self.v_printer_choice.get().strip()
        if not choice or choice == SYSTEM_DEFAULT_PRINTER_LABEL:
            return None
        physical = list_physical_printers()
        if physical and choice not in physical:
            write_log("WARN", f"Drucker '{choice}' nicht mehr vorhanden – Fallback auf Systemstandarddrucker.")
            return None
        return choice

    def _get_personal_profile_data(self) -> dict[str, str]:
        cfg = self._get_me_settings()
        return {
            "profilname": PERSONAL_PROFILE_LABEL,
            "absenderzeile": (cfg.get("personal_absenderzeile") or "").strip(),
            "fuss_links": (cfg.get("personal_fuss_links") or "").strip(),
            "fuss_mitte": (cfg.get("personal_fuss_mitte") or "").strip(),
            "fuss_rechts": (cfg.get("personal_fuss_rechts") or "").strip(),
            "logo_dateiname": self.v_logo_file.get().strip() if hasattr(self, "v_logo_file") else "",
        }

    def _reload_profiles(self) -> None:
        self.profiles = []
        if self.data_db_path and self.data_db_path.exists():
            try:
                conn = connect_sqlite(self.data_db_path, read_only=True)
                try:
                    rows = conn.execute("SELECT * FROM absender_profile ORDER BY profilname").fetchall()
                    self.profiles = [dict(r) for r in rows]
                finally:
                    conn.close()
            except Exception:
                self.profiles = []

        names = [p["profilname"] for p in self.profiles]
        personal = self._get_personal_profile_data()
        if (
            personal.get("absenderzeile")
            or personal.get("fuss_links")
            or personal.get("fuss_mitte")
            or personal.get("fuss_rechts")
        ):
            names.append(PERSONAL_PROFILE_LABEL)

        self.cmb_profile["values"] = names
        cfg = self._get_me_settings()
        default_name = cfg.get("default_profile_name", "")
        if default_name in names:
            self.v_profile_choice.set(default_name)
        elif names:
            self.v_profile_choice.set(names[0])
        else:
            self.v_profile_choice.set("")
        self.temp_profile_override = None
        self._update_profile_preview_label()

    def _on_profile_selected(self) -> None:
        self.temp_profile_override = None
        self._update_profile_preview_label()

    def _save_default_profile(self) -> None:
        name = self.v_profile_choice.get().strip()
        self._save_me_settings({"default_profile_name": name})
        self.status_var_set(f"Persönliches Standard-Profil gespeichert: {name or '(keins)'}")

    def _get_active_profile_data(self) -> dict[str, str]:
        choice = self.v_profile_choice.get().strip()
        if choice == PERSONAL_PROFILE_LABEL:
            base = self._get_personal_profile_data()
        else:
            base = {
                "profilname": choice,
                "absenderzeile": "",
                "fuss_links": "",
                "fuss_mitte": "",
                "fuss_rechts": "",
                "logo_dateiname": self.v_logo_file.get().strip() if hasattr(self, "v_logo_file") else "",
            }
            for p in self.profiles:
                if p.get("profilname") == choice:
                    base = {
                        "profilname": str(p.get("profilname") or ""),
                        "absenderzeile": str(p.get("absenderzeile") or ""),
                        "fuss_links": str(p.get("fuss_links") or ""),
                        "fuss_mitte": str(p.get("fuss_mitte") or ""),
                        "fuss_rechts": str(p.get("fuss_rechts") or ""),
                        "logo_dateiname": str(p.get("logo_dateiname") or base["logo_dateiname"]),
                    }
                    break
        if self.temp_profile_override:
            base.update(self.temp_profile_override)
        return base

    def _update_profile_preview_label(self) -> None:
        prof = self._get_active_profile_data()
        tag = " (temporär angepasst)" if self.temp_profile_override else ""
        summary = prof.get("absenderzeile") or prof.get("profilname") or "(kein Profil – Standard-Logo aktiv)"
        self.lbl_profile_preview.configure(text=f"Aktiv{tag}: {summary}")

    def _open_temp_profile_override(self) -> None:
        prof = self._get_active_profile_data()
        dlg = tk.Toplevel(self)
        dlg.title("Absender & Fußzeile temporär anpassen (nur dieser Lauf)")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("560x360")

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        v_abs = tk.StringVar(value=prof.get("absenderzeile", ""))
        ttk.Label(frm, text="Absenderzeile:").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_abs).grid(row=0, column=1, sticky="ew", pady=4)

        def make_txt(row_idx: int, label: str, initial: str) -> scrolledtext.ScrolledText:
            ttk.Label(frm, text=label).grid(row=row_idx, column=0, sticky="nw", pady=4)
            t = scrolledtext.ScrolledText(frm, height=4, wrap="word")
            t.insert("1.0", initial)
            t.grid(row=row_idx, column=1, sticky="ew", pady=4)
            return t

        t_l = make_txt(1, "Fuß links:", prof.get("fuss_links", ""))
        t_m = make_txt(2, "Fuß mitte:", prof.get("fuss_mitte", ""))
        t_r = make_txt(3, "Fuß rechts:", prof.get("fuss_rechts", ""))

        def apply() -> None:
            self.temp_profile_override = {
                "absenderzeile": v_abs.get().strip(),
                "fuss_links": t_l.get("1.0", "end-1c").strip(),
                "fuss_mitte": t_m.get("1.0", "end-1c").strip(),
                "fuss_rechts": t_r.get("1.0", "end-1c").strip(),
            }
            self._update_profile_preview_label()
            dlg.destroy()

        btns = ttk.Frame(dlg, padding=(12, 0, 12, 12))
        btns.pack(fill=tk.X)
        self._make_btn(btns, "Abbrechen", dlg.destroy, palette="blue", width=110, height=30).pack(
            side="right", padx=(6, 0)
        )
        self._make_btn(btns, "Nur für diesen Lauf übernehmen", apply, palette="primary", width=215, height=30).pack(
            side="right"
        )

    def _open_personal_address_dialog(self) -> None:
        prof = self._get_personal_profile_data()
        dlg = tk.Toplevel(self)
        dlg.title("Persönliche Absenderzeile & Fußzeilen (me.db)")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("560x380")

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(
            frm,
            text="Wird lokal in me.db gespeichert und im Dropdown als [Privat] angezeigt.",
            foreground="#486581",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))

        v_abs = tk.StringVar(value=prof.get("absenderzeile", ""))
        ttk.Label(frm, text="Absenderzeile:").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(frm, textvariable=v_abs).grid(row=1, column=1, sticky="ew", pady=4)

        def make_txt(row_idx: int, label: str, initial: str) -> scrolledtext.ScrolledText:
            ttk.Label(frm, text=label).grid(row=row_idx, column=0, sticky="nw", pady=4)
            t = scrolledtext.ScrolledText(frm, height=4, wrap="word")
            t.insert("1.0", initial)
            t.grid(row=row_idx, column=1, sticky="ew", pady=4)
            return t

        t_l = make_txt(2, "Fuß links:", prof.get("fuss_links", ""))
        t_m = make_txt(3, "Fuß mitte:", prof.get("fuss_mitte", ""))
        t_r = make_txt(4, "Fuß rechts:", prof.get("fuss_rechts", ""))

        def save_personal(set_default: bool = False) -> None:
            payload = {
                "personal_absenderzeile": v_abs.get().strip(),
                "personal_fuss_links": t_l.get("1.0", "end-1c").strip(),
                "personal_fuss_mitte": t_m.get("1.0", "end-1c").strip(),
                "personal_fuss_rechts": t_r.get("1.0", "end-1c").strip(),
            }
            if set_default:
                payload["default_profile_name"] = PERSONAL_PROFILE_LABEL
            self._save_me_settings(payload)
            self._reload_profiles()
            self.status_var_set("Persönliche Absenderzeile in me.db gespeichert.")
            dlg.destroy()

        btns = ttk.Frame(dlg, padding=(12, 0, 12, 12))
        btns.pack(fill=tk.X)
        self._make_btn(btns, "Abbrechen", dlg.destroy, palette="blue", width=105, height=30).pack(
            side="right", padx=(6, 0)
        )
        self._make_btn(btns, "Speichern", lambda: save_personal(False), palette="blue", width=105, height=30).pack(
            side="right", padx=(6, 0)
        )
        self._make_btn(
            btns, "Speichern & als Standard", lambda: save_personal(True), palette="primary", width=185, height=30
        ).pack(side="right")

    def _open_profile_manager(self) -> None:
        if not self.data_db_path or not self.data_db_path.exists():
            messagebox.showwarning("Keine data.db", "Bitte zuerst eine data.db verbinden.", parent=self)
            return
        if self.data_db_readonly:
            messagebox.showwarning(
                "Nur lesend",
                "data.db ist schreibgeschützt (Read-only). Entsperre sie für diese Sitzung im Tab „Profil, Pfade & Logos“.",
                parent=self,
            )
            return

        init_data_db(self.data_db_path)

        dlg = tk.Toplevel(self)
        dlg.title("Team-Absenderprofile verwalten (data.db)")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("690x540")

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(
            frm,
            text="Hinweis: Bitte vor dem Neuanlegen prüfen, ob die Absenderzeile schon existiert (Dubletten werden geprüft).",
            foreground="#486581",
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 6))

        lb = tk.Listbox(frm, height=6)
        lb.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 8))

        v_name = tk.StringVar()
        v_abs = tk.StringVar()
        v_logo = tk.StringVar()

        ttk.Label(frm, text="Profilname:").grid(row=2, column=0, sticky="w", pady=2)
        ent_name = ttk.Entry(frm, textvariable=v_name)
        ent_name.grid(row=2, column=1, sticky="ew", pady=2)
        ttk.Label(frm, text="Absenderzeile:").grid(row=3, column=0, sticky="w", pady=2)
        ttk.Entry(frm, textvariable=v_abs).grid(row=3, column=1, sticky="ew", pady=2)
        ttk.Label(frm, text="Logo-Dateiname:").grid(row=4, column=0, sticky="w", pady=2)
        ttk.Entry(frm, textvariable=v_logo).grid(row=4, column=1, sticky="ew", pady=2)

        def make_t(r: int, lbl: str) -> scrolledtext.ScrolledText:
            ttk.Label(frm, text=lbl).grid(row=r, column=0, sticky="nw", pady=2)
            t = scrolledtext.ScrolledText(frm, height=3, wrap="word")
            t.grid(row=r, column=1, sticky="ew", pady=2)
            return t

        t_l = make_t(5, "Fuß links:")
        t_m = make_t(6, "Fuß mitte:")
        t_r = make_t(7, "Fuß rechts:")

        cache: list[dict[str, Any]] = []

        def clear_fields() -> None:
            lb.selection_clear(0, tk.END)
            v_name.set("")
            v_abs.set("")
            v_logo.set("")
            for widget in (t_l, t_m, t_r):
                widget.delete("1.0", "end")
            ent_name.focus_set()

        def reload_profs() -> None:
            cache.clear()
            lb.delete(0, tk.END)
            c = connect_sqlite(self.data_db_path, read_only=True)
            try:
                for row in c.execute("SELECT * FROM absender_profile ORDER BY profilname").fetchall():
                    d = dict(row)
                    cache.append(d)
                    lb.insert(tk.END, d["profilname"])
            finally:
                c.close()

        def on_sel(_e=None) -> None:
            sel = lb.curselection()
            if not sel:
                return
            d = cache[sel[0]]
            v_name.set(str(d.get("profilname") or ""))
            v_abs.set(str(d.get("absenderzeile") or ""))
            v_logo.set(str(d.get("logo_dateiname") or ""))
            for widget, key in ((t_l, "fuss_links"), (t_m, "fuss_mitte"), (t_r, "fuss_rechts")):
                widget.delete("1.0", "end")
                widget.insert("1.0", str(d.get(key) or ""))

        lb.bind("<<ListboxSelect>>", on_sel)
        reload_profs()

        def save_prof() -> None:
            name = v_name.get().strip()
            abs_line = v_abs.get().strip()
            if not name:
                messagebox.showwarning("Hinweis", "Bitte einen Profilnamen eingeben.", parent=dlg)
                return

            norm_abs = self._normalize_text_for_dup_check(abs_line)
            if norm_abs:
                for existing in cache:
                    ex_name = str(existing.get("profilname") or "")
                    if ex_name.lower() == name.lower():
                        continue
                    ex_abs = self._normalize_text_for_dup_check(str(existing.get("absenderzeile") or ""))
                    if ex_abs and ex_abs == norm_abs:
                        if not messagebox.askyesno(
                            "Mögliches Duplikat",
                            f"Diese Absenderzeile existiert bereits im Profil „{ex_name}“.\n"
                            "Wirklich noch einmal unter neuem Namen speichern?",
                            parent=dlg,
                        ):
                            return
                        break

            try:
                c = connect_sqlite(self.data_db_path, read_only=False)
                try:
                    with c:
                        c.execute(
                            """
                            INSERT INTO absender_profile(profilname, absenderzeile, fuss_links, fuss_mitte, fuss_rechts, logo_dateiname)
                            VALUES(?, ?, ?, ?, ?, ?)
                            ON CONFLICT(profilname) DO UPDATE SET
                                absenderzeile=excluded.absenderzeile,
                                fuss_links=excluded.fuss_links,
                                fuss_mitte=excluded.fuss_mitte,
                                fuss_rechts=excluded.fuss_rechts,
                                logo_dateiname=excluded.logo_dateiname,
                                aktualisiert_am=datetime('now','localtime')
                            """,
                            (
                                name,
                                abs_line,
                                t_l.get("1.0", "end-1c").strip(),
                                t_m.get("1.0", "end-1c").strip(),
                                t_r.get("1.0", "end-1c").strip(),
                                v_logo.get().strip(),
                            ),
                        )
                finally:
                    c.close()
                reload_profs()
                self._reload_profiles()
                self.status_var_set(f"Team-Profil gespeichert: {name}")
            except Exception as exc:
                write_log("ERROR", f"Team-Profil konnte nicht gespeichert werden ({name}): {exc}")
                messagebox.showerror("Speicherfehler", f"data.db konnte nicht beschrieben werden:\n{exc}", parent=dlg)

        def delete_prof() -> None:
            name = v_name.get().strip()
            if not name:
                return
            try:
                c = connect_sqlite(self.data_db_path, read_only=False)
                try:
                    with c:
                        c.execute("DELETE FROM absender_profile WHERE profilname=?", (name,))
                finally:
                    c.close()
                clear_fields()
                reload_profs()
                self._reload_profiles()
            except Exception as exc:
                write_log("ERROR", f"Team-Profil konnte nicht gelöscht werden ({name}): {exc}")
                messagebox.showerror("Fehler", str(exc), parent=dlg)

        btns = ttk.Frame(frm)
        btns.grid(row=8, column=0, columnspan=2, sticky="ew", pady=(10, 0))
        self._make_btn(btns, "Neu", clear_fields, palette="blue", width=85, height=28).pack(side="left", padx=(0, 6))
        self._make_btn(btns, "Speichern", save_prof, palette="primary", width=110, height=28).pack(
            side="left", padx=(0, 6)
        )
        self._make_btn(btns, "Löschen", delete_prof, palette="red", width=95, height=28).pack(side="left")
        self._make_btn(btns, "Schließen", dlg.destroy, palette="blue", width=105, height=28).pack(side="right")

    def _resolve_mail_template_path(self) -> Path:
        custom = self.v_mail_tpl_path.get().strip() if hasattr(self, "v_mail_tpl_path") else ""
        if custom:
            return Path(custom)
        if self.data_db_path:
            candidate = self.data_db_path.parent / MAIL_TEMPLATE_FILENAME
            if candidate.exists():
                return candidate
        bundled = resource_path(MAIL_TEMPLATE_FILENAME)
        if bundled.exists():
            return bundled
        if self.data_db_path:
            return self.data_db_path.parent / MAIL_TEMPLATE_FILENAME
        return self.me_db_path.parent / MAIL_TEMPLATE_FILENAME

    def _resolve_signature_path(self) -> Path | None:
        rel_sign = self.v_sign_rel.get().strip()
        if not rel_sign:
            return None
        p_rel = Path(rel_sign)
        if p_rel.is_absolute() and p_rel.exists():
            return p_rel
        candidates = [
            self.images_dir / p_rel.name,
            self.me_db_path.parent / p_rel,
            self.me_db_path.parent / "images" / p_rel.name,
            resource_path(rel_sign),
        ]
        for c in candidates:
            if c.exists():
                return c
        return None

    def _resolve_active_logo_path(self) -> Path | None:
        prof = self._get_active_profile_data()
        logo_name = prof.get("logo_dateiname") or self.v_logo_file.get().strip()
        return resolve_logo_path(logo_name, data_db_path=self.data_db_path, me_db_path=self.me_db_path)

    def _get_logo_height_pt(self) -> float:
        try:
            val = float(self.v_logo_height_pt.get())
        except Exception:
            val = DEFAULT_LOGO_HEIGHT_PT
        return max(16.0, min(140.0, val))

    def _refresh_mail_tpl_hint(self) -> None:
        if hasattr(self, "v_mail_tpl_info"):
            resolved = self._resolve_mail_template_path()
            state_txt = "vorhanden" if resolved.exists() else "nicht gefunden"
            self.v_mail_tpl_info.set(f"Aktive Mailvorlage ({state_txt}): {resolved}")

    def _add_attachment(self) -> None:
        init_dir = self.v_dir_anhang.get() or str(Path.home())
        paths = filedialog.askopenfilenames(
            parent=self,
            initialdir=init_dir,
            filetypes=[("Anlagen", "*.pdf *.docx *.doc *.jpg *.jpeg *.png *.bmp"), ("Alle Dateien", "*.*")],
        )
        for p in paths:
            path_obj = Path(p)
            self.attachments.append(path_obj)
            self.lst_anhang.insert("end", path_obj.name)

    def _remove_attachment(self) -> None:
        sel = self.lst_anhang.curselection()
        if not sel:
            return
        idx = sel[0]
        self.lst_anhang.delete(idx)
        del self.attachments[idx]

    # --------------------------------------- Tab 4: Profil, Pfade, Logos & Backup
    def _build_tab_cfg(self) -> None:
        outer = self.tab_cfg
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(0, weight=1)

        canvas = tk.Canvas(outer, bg="#f4f7f9", highlightthickness=0)
        vsb = ModernScrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)

        canvas.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        f = ttk.Frame(canvas, padding=(2, 2, 8, 8))
        win_id = canvas.create_window((0, 0), window=f, anchor="nw")
        f.columnconfigure(1, weight=1)

        def _on_frame_configure(_e=None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _on_canvas_configure(event) -> None:
            canvas.itemconfigure(win_id, width=event.width)

        def _on_mousewheel(event) -> None:
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        f.bind("<Configure>", _on_frame_configure)
        canvas.bind("<Configure>", _on_canvas_configure)
        canvas.bind("<Enter>", lambda _e: canvas.bind_all("<MouseWheel>", _on_mousewheel))
        canvas.bind("<Leave>", lambda _e: canvas.unbind_all("<MouseWheel>"))

        db_box = ttk.LabelFrame(f, text="Datenbanken (data.db & me.db sauber getrennt)", padding=8)
        db_box.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 8))
        db_box.columnconfigure(1, weight=1)

        self.db_path_var = tk.StringVar(value=str(self.data_db_path) if self.data_db_path else "")
        ttk.Label(db_box, text="data.db:").grid(row=0, column=0, sticky="w", padx=(0, 6))
        ttk.Entry(db_box, textvariable=self.db_path_var, state="readonly").grid(
            row=0, column=1, sticky="ew", padx=(0, 6)
        )
        self._make_btn(db_box, "data.db wählen…", self._choose_data_db, palette="blue", width=136, height=28).grid(
            row=0, column=2
        )

        self.readonly_var = tk.BooleanVar(value=self.data_db_readonly)
        ttk.Checkbutton(
            db_box,
            text="Nur lesend öffnen (Abteilungs-Share – Entsperrung gilt nur für diese Sitzung)",
            variable=self.readonly_var,
            command=self._on_readonly_toggle,
        ).grid(row=1, column=1, sticky="w", pady=(6, 0))

        self.local_link_var = tk.BooleanVar(value=False)
        self.local_link_chk = ttk.Checkbutton(
            db_box,
            text="Im Programmverzeichnis verknüpft",
            variable=self.local_link_var,
            command=self._on_local_link_toggle,
        )
        self.local_link_chk.grid(row=1, column=2, sticky="w", pady=(6, 0))
        self.local_link_chk.grid_remove()

        self.me_db_path_var = tk.StringVar(value=str(self.me_db_path))
        ttk.Label(db_box, text="me.db:").grid(row=2, column=0, sticky="w", padx=(0, 6), pady=(8, 0))
        ttk.Entry(db_box, textvariable=self.me_db_path_var, state="readonly").grid(
            row=2, column=1, sticky="ew", padx=(0, 6), pady=(8, 0)
        )
        self._make_btn(db_box, "me.db wählen…", self._choose_me_db, palette="blue", width=136, height=28).grid(
            row=2, column=2, pady=(8, 0)
        )

        ops_box = ttk.Frame(db_box)
        ops_box.grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self._make_btn(ops_box, "Team-Profile (data.db)…", self._open_profile_manager, palette="red", width=165, height=28).pack(
            side="left", padx=(0, 6)
        )
        self._make_btn(
            ops_box, "Eigene Absenderzeile (me.db)…", self._open_personal_address_dialog, palette="blue", width=205, height=28
        ).pack(side="left", padx=(0, 6))
        self._make_btn(ops_box, "Sperr-Log…", self._open_lock_audit_dialog, palette="blue", width=102, height=28).pack(
            side="left", padx=(0, 6)
        )
        self._make_btn(ops_box, "DB-Backup erstellen", self._create_db_backup, palette="blue", width=142, height=28).pack(
            side="left", padx=(0, 6)
        )
        self._make_btn(
            ops_box, "Backup wiederherstellen…", self._restore_db_backup, palette="blue", width=178, height=28
        ).pack(side="left", padx=(0, 6))
        self._make_btn(ops_box, "Umgebung prüfen", self._run_env_check, palette="blue", width=132, height=28).pack(
            side="left", padx=(0, 6)
        )
        self._make_btn(ops_box, "ⓘ Info", self._show_info_dialog, palette="blue", width=74, height=28).pack(
            side="left", padx=(0, 6)
        )

        self.lbl_paths_info = ttk.Label(
            ops_box,
            text="ℹ Pfade",
            foreground="#0b57d0",
            cursor="hand2",
            font=("Segoe UI", 9, "bold"),
        )
        self.lbl_paths_info.pack(side="left", padx=(4, 0))
        _HoverTooltip(self.lbl_paths_info, self._build_paths_status_tooltip)

        self.v_backup_status = tk.StringVar(value="Letztes Backup: noch keins vorhanden")
        ttk.Label(db_box, textvariable=self.v_backup_status, foreground="#486581").grid(
            row=4, column=0, columnspan=3, sticky="w", pady=(6, 0)
        )

        self.v_me_name = tk.StringVar()
        self.v_me_pos = tk.StringVar()
        self.v_me_abt = tk.StringVar()
        self.v_me_tel = tk.StringVar()
        self.v_me_fax = tk.StringVar()
        self.v_me_mail = tk.StringVar()
        self.v_dir_import = tk.StringVar()
        self.v_dir_anhang = tk.StringVar()
        self.v_tpl_path = tk.StringVar(value=str(self.tpl_path) if self.tpl_path else "")
        self.v_mail_tpl_path = tk.StringVar()
        self.v_sign_rel = tk.StringVar()
        self.v_sign_enabled = tk.BooleanVar(value=True)
        self.v_logo_file = tk.StringVar()
        self.v_logo_height_pt = tk.IntVar(value=int(DEFAULT_LOGO_HEIGHT_PT))

        rows = [
            ("Name (Ansprechpartner):", self.v_me_name),
            ("Position / Funktion:", self.v_me_pos),
            ("Abteilung:", self.v_me_abt),
            ("Telefonnummer:", self.v_me_tel),
            ("Faxnummer:", self.v_me_fax),
            ("E-Mail-Adresse:", self.v_me_mail),
            ("Standardordner CSV/Excel:", self.v_dir_import),
            ("Standardordner Anlagen:", self.v_dir_anhang),
            ("Word-Vorlage (vorlage.docm):", self.v_tpl_path),
            ("Zentrale Mailvorlage (.oft):", self.v_mail_tpl_path),
        ]
        for idx, (label, var) in enumerate(rows, start=1):
            ttk.Label(f, text=label).grid(row=idx, column=0, sticky="w", pady=2, padx=(0, 8))
            entry = ttk.Entry(f, textvariable=var)
            entry.grid(row=idx, column=1, sticky="ew", pady=2)
            entry.bind("<KeyRelease>", lambda _e: self._mark_dirty())
            if "Standardordner" in label:
                self._make_btn(f, "…", lambda v=var: self._browse_dir_into(v), palette="blue", width=44, height=26).grid(
                    row=idx, column=2, padx=(6, 0)
                )
            elif "Word-Vorlage" in label:
                self._make_btn(f, "…", self._choose_template, palette="blue", width=44, height=26).grid(
                    row=idx, column=2, padx=(6, 0)
                )
            elif "Mailvorlage" in label:
                self._make_btn(f, "…", self._choose_mail_template, palette="blue", width=44, height=26).grid(
                    row=idx, column=2, padx=(6, 0)
                )

        media_box = ttk.LabelFrame(f, text="Unterschrift & Firmenlogo (company_images/)", padding=8)
        media_box.grid(row=12, column=0, columnspan=3, sticky="ew", pady=(8, 4))
        media_box.columnconfigure(1, weight=1)

        ttk.Label(media_box, text="Unterschrift:").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(media_box, textvariable=self.v_sign_rel, state="readonly").grid(row=0, column=1, sticky="ew", padx=(0, 6))
        self._make_btn(media_box, "Bild hochladen…", self._upload_signature, palette="blue", width=136, height=28).grid(
            row=0, column=2
        )

        ttk.Checkbutton(
            media_box,
            text="Unterschrift in Brief & Mail einsetzen (wenn Haken aus, wird [bm_Unterschrift] leer entfernt)",
            variable=self.v_sign_enabled,
            command=self._mark_dirty,
        ).grid(row=1, column=1, columnspan=2, sticky="w", pady=(4, 0))

        ttk.Label(media_box, text="Logo-Datei:").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=(6, 0))
        self.cmb_logo = ttk.Combobox(
            media_box,
            textvariable=self.v_logo_file,
            state="readonly",
            postcommand=self._refresh_logo_choices,
        )
        self.cmb_logo.grid(row=2, column=1, sticky="ew", padx=(0, 6), pady=(6, 0))
        self.cmb_logo.bind("<<ComboboxSelected>>", lambda _e: self._on_logo_combo_changed())

        logo_btns = ttk.Frame(media_box)
        logo_btns.grid(row=2, column=2, pady=(6, 0))
        self._make_btn(logo_btns, "Logo hinzufügen…", self._upload_logo, palette="blue", width=132, height=28).pack(
            side="left", padx=(0, 4)
        )
        self._make_btn(logo_btns, "Leeren", self._clear_logo, palette="red", width=78, height=28).pack(side="left")

        prev_row = ttk.Frame(media_box)
        prev_row.grid(row=3, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self.sign_preview_lbl = ttk.Label(prev_row, text="(Keine Unterschrift)", relief=tk.GROOVE)
        self.sign_preview_lbl.pack(side="left", padx=(0, 12), ipadx=8, ipady=2)

        logo_frame = ttk.Frame(prev_row, relief=tk.GROOVE, borderwidth=1, width=200, height=72)
        logo_frame.pack(side="left", padx=(0, 10))
        logo_frame.pack_propagate(False)
        self.logo_preview_lbl = ttk.Label(logo_frame, text="(Kein Logo)", anchor="center")
        self.logo_preview_lbl.pack(fill=tk.BOTH, expand=True)

        logo_scale_box = ttk.Frame(prev_row)
        logo_scale_box.pack(side="left", padx=(4, 0), anchor="center")
        ttk.Label(logo_scale_box, text="Logo-Höhe (pt):").pack(side="left", padx=(0, 4))
        self.spin_logo_height = ttk.Spinbox(
            logo_scale_box,
            from_=16,
            to=140,
            increment=2,
            width=5,
            textvariable=self.v_logo_height_pt,
            command=self._on_logo_height_changed,
        )
        self.spin_logo_height.pack(side="left")
        self.spin_logo_height.bind("<KeyRelease>", lambda _e: self._on_logo_height_changed())

        self.v_active_me_info = tk.StringVar(value=f"Aktive me.db: {self.me_db_path}")
        ttk.Label(f, textvariable=self.v_active_me_info, foreground="#486581").grid(
            row=13, column=0, columnspan=3, sticky="w", pady=(4, 0)
        )
        ttk.Label(f, text=f"Lokales Log (PC): {get_log_path()}", foreground="#486581").grid(
            row=14, column=0, columnspan=3, sticky="w"
        )

    def _build_paths_status_tooltip(self) -> str:
        logo_dir = resolve_company_images_dir(self.data_db_path)
        tpl_path = Path(self.v_tpl_path.get().strip()) if self.v_tpl_path.get().strip() else self.tpl_path
        oft_path = self._resolve_mail_template_path()
        log_path = get_log_path()

        def fmt_item(label: str, path: Path | None) -> str:
            if path is None:
                return f"• {label}: [nicht gesetzt]"
            status = "OK (erreichbar)" if path.exists() else "FEHLT"
            return f"• {label}: [{status}]\n  {path}"

        lines = [
            fmt_item("me.db", self.me_db_path),
            fmt_item("data.db", self.data_db_path),
            fmt_item("Word-Vorlage (.docm)", tpl_path),
            fmt_item("Outlook-Vorlage (.oft)", oft_path),
            fmt_item("Logo-Ordner (company_images/)", logo_dir),
            fmt_item("Preview-Ordner (24h TTL)", PREVIEW_DIR),
            fmt_item("Log-Datei (pc.log)", log_path),
        ]
        return "\n".join(lines)

    def _refresh_backup_status(self) -> None:
        if not hasattr(self, "v_backup_status"):
            return
        candidates: list[Path] = []
        me_bdir = self.me_db_path.parent / "backups"
        if me_bdir.exists():
            candidates.extend(me_bdir.glob("*_backup_*.db"))
        if self.data_db_path and self.data_db_path.exists():
            data_bdir = self.data_db_path.parent / "backups"
            if data_bdir.exists():
                candidates.extend(data_bdir.glob("*_backup_*.db"))
        if not candidates:
            self.v_backup_status.set("Letztes Backup: noch keins vorhanden")
            return
        newest = max(candidates, key=lambda p: p.stat().st_mtime)
        ts = datetime.datetime.fromtimestamp(newest.stat().st_mtime).strftime("%d.%m.%Y %H:%M")
        self.v_backup_status.set(f"Letztes Backup am {ts} ({newest.name})")

    def _on_logo_height_changed(self) -> None:
        self._refresh_logo_preview()
        self._mark_dirty()

    def _refresh_logo_choices(self) -> None:
        logo_dir = resolve_company_images_dir(self.data_db_path)
        files: list[str] = []
        if logo_dir.exists():
            for ext in ("*.png", "*.jpg", "*.jpeg", "*.bmp"):
                files.extend(p.name for p in logo_dir.glob(ext))
        files = sorted(set(files))
        self.cmb_logo["values"] = files
        cur = self.v_logo_file.get().strip()
        if cur and cur not in files and files:
            self.v_logo_file.set(files[0])
        elif not cur and files:
            self.v_logo_file.set(files[0])
        self._refresh_logo_preview()

    def _upload_logo(self) -> None:
        src = filedialog.askopenfilename(
            parent=self,
            title="Firmenlogo wählen",
            filetypes=[("Bilder", "*.png *.jpg *.jpeg *.bmp"), ("Alle Dateien", "*.*")],
        )
        if not src:
            return
        src_path = Path(src)
        logo_dir = resolve_company_images_dir(self.data_db_path)
        try:
            logo_dir.mkdir(parents=True, exist_ok=True)
            dest = logo_dir / src_path.name
            shutil.copy2(src_path, dest)
            clear_image_cache()
            self.v_logo_file.set(dest.name)
            self._refresh_logo_choices()
            self._mark_dirty()
            self.status_var_set(f"Logo abgelegt: {dest}")
        except Exception as exc:
            messagebox.showerror("Logo-Fehler", f"Logo konnte nicht kopiert werden:\n{exc}", parent=self)

    def _clear_logo(self) -> None:
        self.v_logo_file.set("")
        self._refresh_logo_preview()
        self._mark_dirty()

    def _on_logo_combo_changed(self) -> None:
        self._refresh_logo_preview()
        self._mark_dirty()

    def _refresh_logo_preview(self) -> None:
        logo_path = resolve_logo_path(
            self.v_logo_file.get().strip(),
            data_db_path=self.data_db_path,
            me_db_path=self.me_db_path,
        )
        if not logo_path or not logo_path.exists():
            self.logo_preview_lbl.configure(text="(Kein Logo)", image="")
            return
        target_h_px = max(24, min(64, int(round(self._get_logo_height_pt() * 1.1))))
        max_w_px = 186
        img = Image.open(logo_path).convert("RGBA")
        orig_w, orig_h = img.size
        if orig_h > 0:
            scale = target_h_px / float(orig_h)
            new_w = max(1, int(round(orig_w * scale)))
            new_h = max(1, target_h_px)
            if new_w > max_w_px:
                w_scale = max_w_px / float(new_w)
                new_w = max_w_px
                new_h = max(1, int(round(new_h * w_scale)))
            img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
        self.logo_preview_img = ImageTk.PhotoImage(img)
        self.logo_preview_lbl.configure(image=self.logo_preview_img, text="")

    def _create_db_backup(self) -> None:
        created: list[str] = []
        try:
            b_me = backup_sqlite_db(self.me_db_path)
            created.append(b_me.name)
            if self.data_db_path and self.data_db_path.exists():
                b_data = backup_sqlite_db(self.data_db_path)
                created.append(b_data.name)
            self._refresh_backup_status()
            msg = "Backup erstellt: " + ", ".join(created)
            self.status_var_set(msg)
            messagebox.showinfo("Backup fertig", msg, parent=self)
        except Exception as exc:
            messagebox.showerror("Backup-Fehler", str(exc), parent=self)

    def _restore_db_backup(self) -> None:
        backup_dir = self.me_db_path.parent / "backups"
        p = filedialog.askopenfilename(
            parent=self,
            title="Backup-Datei (.db) wählen",
            initialdir=str(backup_dir if backup_dir.exists() else self.me_db_path.parent),
            filetypes=[("SQLite Backup", "*.db"), ("Alle Dateien", "*.*")],
        )
        if not p:
            return
        src = Path(p)
        target = (
            self.data_db_path
            if ("data_db_backup" in src.name and self.data_db_path and not self.data_db_readonly)
            else self.me_db_path
        )
        if not messagebox.askyesno("Wiederherstellen", f"„{target.name}“ aus „{src.name}“ überschreiben?", parent=self):
            return
        clear_image_cache()
        shutil.copy2(src, target)
        self._load_settings_into_ui()
        self._refresh_printer_choices()
        self._reload_profiles()
        self._reload_textbausteine()
        self._refresh_backup_status()
        self._reload_stamm_view()
        self.preise_tab.refresh_buffer_status()
        messagebox.showinfo("Erledigt", f"{target.name} wurde wiederhergestellt.", parent=self)

    @staticmethod
    def _check_com_app(prog_id: str) -> str:
        if not HAS_WIN32 or win32com is None or pythoncom is None:
            return "FEHLT (pywin32 nicht installiert)"
        initialized = False
        try:
            pythoncom.CoInitialize()
            initialized = True
            app = win32com.client.DispatchEx(prog_id)
            version = str(getattr(app, "Version", "") or "").strip()
            if prog_id == "Word.Application":
                try:
                    app.Quit(SaveChanges=0)
                except Exception:
                    pass
            return f"OK ({version})" if version else "OK"
        except Exception as exc:
            return f"FEHLER ({exc})"
        finally:
            if initialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    def _run_env_check(self) -> None:
        logo_dir = resolve_company_images_dir(self.data_db_path)
        tpl_ok = bool(self.tpl_path and self.tpl_path.exists())
        oft_ok = self._resolve_mail_template_path().exists()
        data_ok = bool(self.data_db_path and self.data_db_path.exists())
        word_status = self._check_com_app("Word.Application")
        outlook_status = self._check_com_app("Outlook.Application")
        pdf_assoc_ok, pdf_assoc_info = get_pdf_print_association()
        lines = [
            f"me.db: {'OK' if self.me_db_path.exists() else 'FEHLT'} ({self.me_db_path})",
            f"data.db: {'OK' if data_ok else 'NICHT VERBUNDEN'} ({self.data_db_path or '-'})",
            f"company_images/: {'OK' if logo_dir.exists() else 'FEHLT'} ({logo_dir})",
            f"Preview-Ordner: {PREVIEW_DIR} (TTL {PREVIEW_MAX_AGE_HOURS:.0f}h)",
            f"Word-Vorlage: {'OK' if tpl_ok else 'FEHLT'} ({self.tpl_path or '-'})",
            f"Mailvorlage (.oft): {'OK' if oft_ok else 'FEHLT'} ({self._resolve_mail_template_path()})",
            f"PDF-Druckzuordnung: {'OK' if pdf_assoc_ok else 'FEHLT'} ({pdf_assoc_info})",
            f"Word-COM: {word_status}",
            f"Outlook-COM: {outlook_status}",
        ]
        messagebox.showinfo("Umgebungs-Check", "\n".join(lines), parent=self)

    def _show_info_dialog(self) -> None:
        info = (
            "Trennung der Daten:\n"
            "• me.db: Persönliche Einstellungen, Standard-Profil, eigene Absenderzeile ([Privat]), Standard-Drucker, eigene Textbausteine.\n"
            "• data.db: Gemeinsame Kunden, Rabatt-/Skontogruppen, Team-Absenderprofile (mit Dublettenprüfung & Lease-Schreibsperre).\n"
            "• company_images/: Zentrale Firmenlogos (Word + Outlook inline per cid).\n"
            "• [bm_Absenderzeile] & [bm_Fuss_Links/Mitte/Rechts]: Leere Blöcke werden sauber entfernt."
        )
        messagebox.showinfo("DokuDings – Kurzinfo", info, parent=self)

    def _resolve_viewer_label(self) -> str:
        ok, info = get_pdf_print_association()
        if not ok or not info:
            return "Standard-Betrachter"
        prog_id = info.split("(", 1)[0].strip()
        lower = prog_id.lower()
        if "pdf24" in lower:
            return "PDF24"
        if "edge" in lower or "msedge" in lower:
            return "Microsoft Edge"
        if "chrome" in lower:
            return "Browser (Chrome)"
        if "acrobat" in lower or "reader" in lower:
            return "Adobe Acrobat"
        return prog_id or "Standard-Betrachter"

    def _staged_price_change_map(self) -> dict[int, dict[str, Any]]:
        """Normalisiert VersandPuffer.price_change_customers (list[dict]) auf {kunde_id: entry}."""
        staged_map: dict[int, dict[str, Any]] = {}
        raw = self.versand_puffer.price_change_customers
        if isinstance(raw, list):
            for entry in raw:
                if not isinstance(entry, dict) or "id" not in entry:
                    continue
                try:
                    kid = int(entry["id"])
                except (TypeError, ValueError):
                    continue
                staged_map[kid] = entry
        elif isinstance(raw, dict):
            for k, v in raw.items():
                try:
                    kid = int(k)
                except (TypeError, ValueError):
                    continue
                if isinstance(v, dict):
                    staged_map[kid] = v
                else:
                    staged_map[kid] = {"id": kid, "positions": v if isinstance(v, list) else []}
        return staged_map

    def _format_changed_positions_text(self, kunde_id: Any) -> str:
        if self.versand_puffer.mode != "price_change":
            return ""
        try:
            kid = int(kunde_id)
        except (TypeError, ValueError):
            return ""
        entry = self._staged_price_change_map().get(kid)
        if not entry:
            return ""
        positions = entry.get("positions")
        if not isinstance(positions, list) or not positions:
            return ""
        lines: list[str] = []
        for pos in positions:
            if isinstance(pos, dict):
                label = str(pos.get("label") or pos.get("position_label") or "Position").strip()
                price = str(pos.get("base_price") or "").strip()
                lines.append(f"- {label} ({format_eur(price)})" if price else f"- {label}")
            else:
                label = str(getattr(pos, "position_label", "") or "Position").strip()
                price = str(getattr(pos, "base_price", "") or "").strip()
                lines.append(f"- {label} ({format_eur(price)})" if price else f"- {label}")
        return "\n".join(lines)

    def _build_base_and_sample_job(self) -> tuple[str, dict[str, str], str, int, bool] | None:
        logo_height_pt = self._get_logo_height_pt()
        prof = self._get_active_profile_data()
        body_text = self.txt_body.get("1.0", "end-1c").strip()
        betreff = self.v_betreff.get().strip() or "Muster-Vorschau"
        datum = self.v_datum.get().strip() or format_german_date()
        anlage_names = ", ".join(p.stem for p in self.attachments)

        base_data = {
            "bm_Bearbeiter": self.v_me_name.get().strip(),
            "bm_GrussName": self.v_me_name.get().strip(),
            "bm_Position": self.v_me_pos.get().strip(),
            "bm_Abteilung": self.v_me_abt.get().strip(),
            "bm_Telefon": self.v_me_tel.get().strip(),
            "bm_Fax": self.v_me_fax.get().strip() or "--",
            "bm_EMail": self.v_me_mail.get().strip(),
            "bm_Datum": datum,
            "bm_Betreff": betreff,
            "bm_Text": body_text,
            "bm_Anlage": f"Anlage: {anlage_names}" if anlage_names else "",
            "bm_Anlagen": f"Anlage: {anlage_names}" if anlage_names else "",
            "bm_Absenderzeile": prof.get("absenderzeile", ""),
            "bm_Fuss_Links": prof.get("fuss_links", ""),
            "bm_Fuss_Mitte": prof.get("fuss_mitte", ""),
            "bm_Fuss_Rechts": prof.get("fuss_rechts", ""),
            "bm_neuerPreis": "",
            "bm_AlterPreis": "",
            "bm_Steigerung_Prozent": "",
            "bm_Geaenderte_Positionen": "",
        }

        is_serie = not self.v_einzel_aktiv.get()
        if is_serie:
            staged_map = self._staged_price_change_map()
            if self.versand_puffer.mode == "price_change" and staged_map:
                records_by_id = {
                    int(rec["id"]): rec
                    for rec in self.records
                    if rec.get("id") is not None and str(rec.get("id")).isdigit()
                }
                chosen: list[dict[str, Any]] = []
                for kid, entry in staged_map.items():
                    rec = dict(records_by_id.get(kid) or {})
                    rec.setdefault("id", kid)
                    if entry.get("firma") and not rec.get("Firma"):
                        rec["Firma"] = entry["firma"]
                    if "alt" in entry and not rec.get("AlterPreis"):
                        rec["AlterPreis"] = entry["alt"]
                    if "neu" in entry and not rec.get("NeuerPreis"):
                        rec["NeuerPreis"] = entry["neu"]
                    if "steigerung" in entry and not rec.get("Steigerung_Prozent"):
                        rec["Steigerung_Prozent"] = entry["steigerung"]
                    chosen.append(rec)
            else:
                self._sync_selected_indices_from_keys()
                chosen = [rec for i, rec in enumerate(self.records) if i in self.selected_indices]
            if not chosen:
                return None
            rec = chosen[0]
            d = dict(base_data)
            d["bm_Anschrift"] = build_address_block(rec)
            d["bm_Anrede"] = build_salutation(rec)
            d["bm_neuerPreis"] = format_eur(pick_value(rec, "NeuerPreis", "Neuer Preis", "bm_neuerPreis"))
            d["bm_AlterPreis"] = format_eur(pick_value(rec, "AlterPreis", "Alter Preis", "bm_AlterPreis"))
            d["bm_Steigerung_Prozent"] = format_percent(
                pick_value(rec, "Steigerung_Prozent", "Steigerung", "Erhoehung", "bm_Steigerung_Prozent")
            )
            d["bm_Geaenderte_Positionen"] = self._format_changed_positions_text(rec.get("id"))
            label = pick_value(rec, "Firma", "Person", "Name", "Nachname", "Vorname") or "Empfaenger"
            mail_to = pick_value(rec, "Mail", "EMail", "E-Mail")
            d["bm_Mail"] = mail_to
            return label, d, mail_to, len(chosen), True

        d = dict(base_data)
        lines = [
            self.v_firma.get().strip(),
            self.v_person.get().strip(),
            self.v_abteilung_e.get().strip(),
            self.v_strasse.get().strip(),
            self.v_plz_ort.get().strip(),
        ]
        d["bm_Anschrift"] = "\r".join([ln for ln in lines if ln])
        d["bm_Anrede"] = self.v_anrede.get().strip()
        mail_to = self.v_mail_to.get().strip()
        d["bm_Mail"] = mail_to
        label = self.v_firma.get().strip() or self.v_person.get().strip() or "Einzelbrief"
        _ = logo_height_pt
        return label, d, mail_to, 1, False

    @staticmethod
    def _preview_worker(
        tpl_path: Path,
        out_pdf: Path,
        sample_data: dict[str, str],
        attachments: list[Path],
        number_attachments: bool,
        center_attachments: bool,
        signature_path: Path | None,
        logo_path: Path | None,
        logo_height_pt: float,
        out_q: queue.Queue[tuple[str, Any]],
    ) -> None:
        try:
            with WordEngine(tpl_path) as engine:
                engine.generate_letter(
                    data=sample_data,
                    attachments=attachments,
                    number_attachments=number_attachments,
                    center_attachments=center_attachments,
                    pdf_output=out_pdf,
                    signature_path=signature_path,
                    logo_path=logo_path,
                    logo_height_pt=logo_height_pt,
                )
            if not out_pdf.exists():
                raise FileNotFoundError(f"Muster-PDF wurde nicht erstellt: {out_pdf}")
            out_q.put(("preview_ready", out_pdf))
        except Exception as exc:
            out_q.put(("preview_error", str(exc)))

    def _open_dry_run_preview(self) -> None:
        sample_info = self._build_base_and_sample_job()
        if sample_info is None:
            count = 0
            sample_label = "-"
            sample_data: dict[str, str] = {}
            is_serie = not self.v_einzel_aktiv.get()
        else:
            sample_label, sample_data, _mail_to, count, is_serie = sample_info

        viewer_label = self._resolve_viewer_label()
        logo = self._resolve_active_logo_path()
        sig = self._resolve_signature_path() if self.v_sign_enabled.get() else None
        sig_label = sig.name if sig else ("(deaktiviert)" if not self.v_sign_enabled.get() else "(keine)")
        betreff = self.v_betreff.get().strip() or "(leer – Fallback greift)"
        printer_lbl = self._get_active_printer_name() or SYSTEM_DEFAULT_PRINTER_LABEL
        staged_cnt = len(self._staged_price_change_map())
        mode_lbl = (
            f"Preisänderung ({staged_cnt} vorgemerkt)"
            if (is_serie and self.versand_puffer.mode == "price_change" and staged_cnt > 0)
            else ("Serienbrief" if is_serie else "Einzelbrief")
        )

        dlg = tk.Toplevel(self)
        dlg.title("Vorschau / Dry-Run")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("640x430")

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)

        summary = (
            f"Modus: {mode_lbl}\n"
            f"Empfänger gesamt: {count}\n"
            f"Muster-Ziel: {sample_label}\n"
            f"Betreff: {betreff}\n"
            f"Betrachter (variabel): {viewer_label}\n"
            f"Als PDF speichern: {'ja' if self.v_out_pdf.get() else 'nein'}\n"
            f"Druck im Anschluss: {'ja' if self.v_out_print.get() else 'nein'} (Blockgröße {PRINT_BATCH_SIZE})\n"
            f"Drucker: {printer_lbl}\n"
            f"Vorlage (.docm): {self.tpl_path or '(nicht gesetzt)'}\n"
            f"Logo: {logo.name if logo else '(keins)'} ({self._get_logo_height_pt():.0f} pt)\n"
            f"Unterschrift: {sig_label}\n"
            f"Anlagen: {len(self.attachments)}\n"
            f"Preview-Ordner (24h TTL): {get_preview_dir()}"
        )
        ttk.Label(frm, text=summary, justify=tk.LEFT).grid(row=0, column=0, sticky="w")

        preview_state: dict[str, Any] = {"pdf": None, "opened": False, "busy": False, "poll_id": None}
        lbl_pdf = ttk.Label(
            frm,
            text=f"Muster-PDF: noch nicht erzeugt (Startlauf wird nach Öffnen in {viewer_label} freigegeben)",
            foreground="#486581",
            wraplength=600,
        )
        lbl_pdf.grid(row=1, column=0, sticky="w", pady=(12, 0))

        preview_q: queue.Queue[tuple[str, Any]] = queue.Queue()

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, sticky="ew", pady=(18, 0))

        btn_start_run = self._make_btn(
            btns,
            "Serienlauf starten",
            lambda: (close_dlg(), self._run_generation()),
            palette="primary",
            width=165,
            height=32,
            state=tk.DISABLED,
        )

        btn_open_preview = self._make_btn(
            btns,
            "Muster-PDF öffnen",
            lambda: generate_and_open_preview(),
            palette="blue",
            width=165,
            height=32,
        )

        def poll_preview_queue() -> None:
            if not dlg.winfo_exists():
                return
            try:
                while True:
                    kind, payload = preview_q.get_nowait()
                    if kind == "preview_ready":
                        out_pdf = Path(payload)
                        preview_state["pdf"] = out_pdf
                        preview_state["busy"] = False
                        btn_open_preview.configure(state=tk.NORMAL)
                        dlg.configure(cursor="")
                        write_log("INFO", f"Muster-Vorschau vor os.startfile: {out_pdf}")
                        try:
                            if os.name == "nt" and hasattr(os, "startfile"):
                                os.startfile(str(out_pdf))
                            write_log("INFO", f"Muster-Vorschau nach os.startfile: OK ({out_pdf})")
                            preview_state["opened"] = True
                            btn_start_run.configure(state=tk.NORMAL)
                            lbl_pdf.configure(
                                text=f"Geöffnet in {viewer_label}: {out_pdf.name} – Serienlauf jetzt freigegeben.",
                                foreground="#166534",
                            )
                        except Exception as exc:
                            write_log("ERROR", f"Muster-Vorschau nach os.startfile: FEHLER ({exc})")
                            lbl_pdf.configure(text=f"Viewer-Fehler: {exc}", foreground="#991b1b")
                            messagebox.showerror("Viewer-Fehler", str(exc), parent=dlg)
                    elif kind == "preview_error":
                        preview_state["busy"] = False
                        btn_open_preview.configure(state=tk.NORMAL)
                        btn_start_run.configure(state=tk.DISABLED)
                        dlg.configure(cursor="")
                        lbl_pdf.configure(text=f"Fehler bei Muster-PDF: {payload}", foreground="#991b1b")
                        write_log("ERROR", f"Muster-Vorschau fehlgeschlagen: {payload}")
                        messagebox.showerror("Vorschau-Fehler", str(payload), parent=dlg)
            except queue.Empty:
                pass
            if dlg.winfo_exists():
                preview_state["poll_id"] = dlg.after(100, poll_preview_queue)

        def generate_and_open_preview() -> None:
            if preview_state["busy"]:
                return
            if sample_info is None:
                messagebox.showwarning(
                    "Kein Muster",
                    "Bitte mindestens einen Datensatz ankreuzen (☑) oder den Einzelbrief aktivieren.",
                    parent=dlg,
                )
                return
            if not self.tpl_path or not self.tpl_path.exists():
                messagebox.showwarning(
                    "Vorlage fehlt",
                    "Bitte im Tab „Profil, Pfade & Logos“ eine gültige vorlage.docm wählen.",
                    parent=dlg,
                )
                return

            prev_dir = get_preview_dir()
            fname = sanitize_filename(f"preview_{sample_label}_{uuid.uuid4().hex[:8]}") + ".pdf"
            out_pdf = prev_dir / fname

            preview_state["busy"] = True
            btn_open_preview.configure(state=tk.DISABLED)
            btn_start_run.configure(state=tk.DISABLED)
            lbl_pdf.configure(text="Erzeuge Muster-PDF im Hintergrund über Word…", foreground="#0f2942")
            dlg.configure(cursor="watch")

            threading.Thread(
                target=self._preview_worker,
                args=(
                    self.tpl_path,
                    out_pdf,
                    sample_data,
                    list(self.attachments),
                    bool(self.v_num_anhang.get()),
                    bool(self.v_center_anhang.get()),
                    sig,
                    logo,
                    self._get_logo_height_pt(),
                    preview_q,
                ),
                daemon=True,
            ).start()

        def close_dlg() -> None:
            pid = preview_state.get("poll_id")
            if pid is not None and dlg.winfo_exists():
                try:
                    dlg.after_cancel(pid)
                except Exception:
                    pass
            if dlg.winfo_exists():
                dlg.destroy()

        def discard_preview() -> None:
            pdf_path = preview_state.get("pdf")
            if pdf_path and pdf_path.exists():
                try:
                    pdf_path.unlink()
                    preview_state["pdf"] = None
                    lbl_pdf.configure(text="Muster-PDF: verworfen")
                    write_log("INFO", f"Muster-Vorschau verworfen: {pdf_path}")
                except OSError as exc:
                    messagebox.showinfo(
                        "Datei noch in Benutzung",
                        f"Die Vorschau wird gerade vom Betrachter gesperrt und später per 24h-Cleanup entfernt.\n({exc})",
                        parent=dlg,
                    )
            close_dlg()

        btn_open_preview.pack(side="left")
        self._make_btn(btns, "Verwerfen", discard_preview, palette="red", width=110, height=32).pack(
            side="right", padx=(6, 0)
        )
        btn_start_run.pack(side="right")

        dlg.protocol("WM_DELETE_WINDOW", close_dlg)
        preview_state["poll_id"] = dlg.after(100, poll_preview_queue)

    def _browse_dir_into(self, var: tk.StringVar) -> None:
        d = filedialog.askdirectory(parent=self, initialdir=var.get() or str(Path.home()))
        if d:
            var.set(d)
            self._mark_dirty()

    def _choose_template(self) -> None:
        p = filedialog.askopenfilename(
            parent=self,
            title="vorlage.docm auswählen",
            filetypes=[("Word-Vorlage mit Makros", "*.docm"), ("Word-Dokument", "*.docx")],
        )
        if not p:
            return
        self.tpl_path = Path(p)
        self.v_tpl_path.set(p)
        cfg = load_bootstrap()
        cfg["vorlage_path"] = p
        save_bootstrap(cfg)
        self._mark_dirty()
        self.status_var_set(f"Word-Vorlage gesetzt: {self.tpl_path.name}")

    def _choose_mail_template(self) -> None:
        fallback_dir = self.data_db_path.parent if self.data_db_path else self.me_db_path.parent
        init_dir = (
            str(Path(self.v_mail_tpl_path.get()).parent)
            if self.v_mail_tpl_path.get().strip()
            else str(fallback_dir)
        )
        p = filedialog.askopenfilename(
            parent=self,
            initialdir=init_dir,
            title="Zentrale Outlook-Mailvorlage (.oft) wählen",
            filetypes=[("Outlook-Vorlage", "*.oft"), ("Alle Dateien", "*.*")],
        )
        if p:
            self.v_mail_tpl_path.set(p)
            self._mark_dirty()
            self._refresh_mail_tpl_hint()

    def _upload_signature(self) -> None:
        src = filedialog.askopenfilename(
            parent=self,
            title="Unterschriftenbild wählen (PNG oder JPG)",
            filetypes=[("Bilder", "*.png *.jpg *.jpeg"), ("Alle Dateien", "*.*")],
        )
        if not src:
            return
        try:
            out_png = remove_white_background(
                source_path=src,
                output_dir=self.images_dir,
                output_name="unterschrift.png",
                threshold=240,
                soft_band=20,
            )
            clear_image_cache()
            rel_path = f"images/{out_png.name}"
            self.v_sign_rel.set(rel_path)
            self._show_signature_preview(out_png)
            self._mark_dirty()
            self.status_var_set(f"Unterschrift freigestellt & gespeichert: {rel_path}")
        except Exception as exc:
            messagebox.showerror("Fehler beim Bild-Upload", str(exc), parent=self)

    def _show_signature_preview(self, img_path: Path) -> None:
        if not img_path.exists():
            self.sign_preview_lbl.configure(text="(Keine Unterschrift)", image="")
            return
        img = Image.open(img_path).convert("RGBA")
        img.thumbnail((240, 64))
        self.sign_preview_img = ImageTk.PhotoImage(img)
        self.sign_preview_lbl.configure(image=self.sign_preview_img, text="")

    def _update_db_path_ui(self) -> None:
        self.me_db_path_var.set(str(self.me_db_path))
        self.v_active_me_info.set(f"Aktive me.db: {self.me_db_path}")
        self._refresh_mail_tpl_hint()
        self._refresh_logo_choices()
        self._refresh_backup_status()

        if self.data_db_path:
            self.db_path_var.set(str(self.data_db_path))
            if is_in_app_tree(self.data_db_path):
                self.local_link_var.set(True)
                self.local_link_chk.grid()
            else:
                self.local_link_var.set(False)
                self.local_link_chk.grid_remove()
        else:
            self.db_path_var.set("(keine data.db verbunden)")
            self.local_link_var.set(False)
            self.local_link_chk.grid_remove()

    def _choose_data_db(self) -> None:
        path_str = filedialog.askopenfilename(
            parent=self,
            title="data.db auswählen",
            initialdir=str(self.data_dir),
            filetypes=[("SQLite Datenbank", "*.db"), ("Alle Dateien", "*.*")],
        )
        if not path_str:
            return
        self._release_data_db_lock()
        self.data_db_readonly = True
        self.readonly_var.set(True)

        chosen = Path(path_str)
        self.data_db_path = chosen
        cfg = load_bootstrap()
        cfg["data_db_path"] = str(chosen)
        cfg["data_db_readonly"] = True
        save_bootstrap(cfg)
        self._refresh_placeholders()
        self._update_db_path_ui()
        self._reload_profiles()
        self._reload_groups_ui()
        self._reload_textbausteine()
        self._reload_stamm_view()
        self.preise_tab.refresh_buffer_status()
        self.v_source_mode.set("Datenbank (data.db)")
        self._apply_source_visibility()
        self._load_records_from_db(preserve_selection=False)
        self.status_var_set(f"Verbunden mit {chosen.name} | {APP_VERSION}")

    def _choose_me_db(self) -> None:
        if self.dirty:
            choice = confirm_unsaved_changes(self, action_label="me.db wechseln")
            if choice == "cancel":
                return
            if choice == "save":
                self._save_settings_from_ui()

        path_str = filedialog.asksaveasfilename(
            parent=self,
            title="me.db auswählen oder neu anlegen",
            initialdir=str(self.me_db_path.parent),
            initialfile=self.me_db_path.name,
            defaultextension=".db",
            confirmoverwrite=False,
            filetypes=[("SQLite Datenbank", "*.db"), ("Alle Dateien", "*.*")],
        )
        if not path_str:
            return

        chosen = Path(path_str)
        init_me_db(chosen)
        self.me_db_path = chosen

        cfg = load_bootstrap()
        cfg["me_db_path"] = str(chosen)
        save_bootstrap(cfg)

        self._load_settings_into_ui()
        self._refresh_printer_choices()
        self._update_db_path_ui()
        self._reload_profiles()
        self._reload_textbausteine()
        self.dirty = False
        self.status_var_set(f"me.db gewechselt zu {chosen.name} | {APP_VERSION}")
        write_log("INFO", f"me.db gewechselt zu {chosen}")

    def _on_readonly_toggle(self) -> None:
        locked = bool(self.readonly_var.get())
        if not locked:
            if not self._acquire_data_db_lock():
                self.data_db_readonly = True
                self.readonly_var.set(True)
                self._reload_stamm_view()
                return
            self.data_db_readonly = False
            if self.data_db_path and self.data_db_path.exists():
                try:
                    init_data_db(self.data_db_path)
                except Exception as exc:
                    write_log("ERROR", f"init_data_db beim Entsperren fehlgeschlagen: {exc}")
                    messagebox.showerror(
                        "Schreibzugriff fehlgeschlagen",
                        f"data.db konnte nicht zum Schreiben geöffnet werden:\n{exc}",
                        parent=self,
                    )
                    self._release_data_db_lock()
                    self.data_db_readonly = True
                    self.readonly_var.set(True)
                    self._reload_stamm_view()
                    return
            self.status_var_set("data.db für diese Sitzung gesperrt & entsperrt (Lease aktiv).")
        else:
            self._release_data_db_lock()
            self.data_db_readonly = True
            boot = load_bootstrap()
            boot["data_db_readonly"] = True
            save_bootstrap(boot)
            self.status_var_set("data.db wieder auf READ-ONLY gesperrt.")

        self._reload_stamm_view()
        self.preise_tab.refresh_buffer_status()
        self._mark_dirty()

    def _on_local_link_toggle(self) -> None:
        if not self.local_link_var.get() and self.data_db_path:
            if confirm_disconnect_db(self, self.data_db_path.name):
                self._release_data_db_lock()
                self.data_db_readonly = True
                self.readonly_var.set(True)
                self.data_db_path = None
                cfg = load_bootstrap()
                cfg.pop("data_db_path", None)
                save_bootstrap(cfg)
                self._refresh_placeholders()
                self._update_db_path_ui()
                self._reload_profiles()
                self._reload_groups_ui()
                self._reload_stamm_view()
                self.preise_tab.refresh_buffer_status()
                if self.v_source_mode.get() == "Datenbank (data.db)":
                    self.v_source_mode.set("CSV / Excel-Datei")
                    self._apply_source_visibility()
                self.status_var_set(f"data.db getrennt | {APP_VERSION}")
            else:
                self.local_link_var.set(True)

    def _mark_dirty(self) -> None:
        self.dirty = True

    def _load_settings_into_ui(self) -> None:
        cfg = self._get_me_settings()
        self.v_me_name.set(cfg.get("me_name", ""))
        self.v_me_pos.set(cfg.get("me_pos", ""))
        self.v_me_abt.set(cfg.get("me_abt", ""))
        self.v_me_tel.set(cfg.get("me_tel", ""))
        self.v_me_fax.set(cfg.get("me_fax", "--"))
        self.v_me_mail.set(cfg.get("me_mail", ""))
        self.v_dir_import.set(cfg.get("dir_import", ""))
        self.v_dir_anhang.set(cfg.get("dir_anhang", ""))
        self.v_pdf_dir.set(cfg.get("dir_pdf", ""))
        self.v_mail_tpl_path.set(cfg.get("mail_template_path", ""))
        self.v_logo_file.set(cfg.get("default_logo_file", ""))
        try:
            self.v_logo_height_pt.set(int(float(cfg.get("logo_height_pt", DEFAULT_LOGO_HEIGHT_PT))))
        except Exception:
            self.v_logo_height_pt.set(int(DEFAULT_LOGO_HEIGHT_PT))
        self.v_num_anhang.set(cfg.get("num_anhang", "0") == "1")
        self.v_center_anhang.set(cfg.get("center_anhang", "0") == "1")
        self.readonly_var.set(self.data_db_readonly)

        self.v_sign_enabled.set(cfg.get("unterschrift_aktiv", "1") == "1")
        rel_sign = cfg.get("unterschrift_relpath", "")
        self.v_sign_rel.set(rel_sign)
        resolved_sign = self._resolve_signature_path()
        if resolved_sign:
            self._show_signature_preview(resolved_sign)
        else:
            self.sign_preview_lbl.configure(text="(Keine Unterschrift)", image="")

        self._refresh_logo_choices()
        self._refresh_backup_status()

        last_imp = cfg.get("last_import_file", "")
        if last_imp:
            self.v_import_file.set(last_imp)
            if self.v_source_mode.get() == "CSV / Excel-Datei":
                imp_path = Path(last_imp)
                if imp_path.exists():
                    try:
                        self._load_records_from_path(imp_path, activate_serie=True, preserve_selection=False)
                    except Exception as exc:
                        write_log("WARN", f"Letzte Tabelle konnte nicht automatisch geladen werden ({imp_path}): {exc}")

        self._refresh_mail_tpl_hint()

    def _save_settings_from_ui(self) -> None:
        printer_choice = self.v_printer_choice.get().strip() if hasattr(self, "v_printer_choice") else ""
        printer_val = "" if (not printer_choice or printer_choice == SYSTEM_DEFAULT_PRINTER_LABEL) else printer_choice
        self._save_me_settings(
            {
                "me_name": self.v_me_name.get().strip(),
                "me_pos": self.v_me_pos.get().strip(),
                "me_abt": self.v_me_abt.get().strip(),
                "me_tel": self.v_me_tel.get().strip(),
                "me_fax": self.v_me_fax.get().strip() or "--",
                "me_mail": self.v_me_mail.get().strip(),
                "dir_import": self.v_dir_import.get().strip(),
                "dir_anhang": self.v_dir_anhang.get().strip(),
                "dir_pdf": self.v_pdf_dir.get().strip(),
                "mail_template_path": self.v_mail_tpl_path.get().strip(),
                "default_logo_file": self.v_logo_file.get().strip(),
                "logo_height_pt": str(int(round(self._get_logo_height_pt()))),
                "default_printer_name": printer_val,
                "num_anhang": "1" if self.v_num_anhang.get() else "0",
                "center_anhang": "1" if self.v_center_anhang.get() else "0",
                "last_import_file": self.v_import_file.get().strip(),
                "unterschrift_relpath": self.v_sign_rel.get().strip(),
                "unterschrift_aktiv": "1" if self.v_sign_enabled.get() else "0",
            }
        )

        self.data_db_readonly = bool(self.readonly_var.get())
        boot = load_bootstrap()
        if self.data_db_readonly:
            boot["data_db_readonly"] = True
        if self.v_tpl_path.get().strip():
            self.tpl_path = Path(self.v_tpl_path.get().strip())
            boot["vorlage_path"] = str(self.tpl_path)
        save_bootstrap(boot)

        if self.data_db_path and self.data_db_path.exists() and not self.data_db_readonly:
            init_data_db(self.data_db_path)

        self._update_db_path_ui()
        self._reload_stamm_view()
        self.preise_tab.refresh_buffer_status()
        self.dirty = False
        ro_txt = "READ-ONLY" if self.data_db_readonly else "Schreibzugriff (nur Sitzung)"
        self.status_var_set(f"Einstellungen gespeichert ({ro_txt}).")
        write_log("INFO", f"Persönliche Einstellungen in me.db gespeichert | data.db read_only={self.data_db_readonly}")

    def _prompt_missing_betreff(self) -> bool:
        if self.v_betreff.get().strip():
            return True
        dlg = tk.Toplevel(self)
        dlg.title("Betreff fehlt")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("460x140")
        dlg.resizable(False, False)

        result = {"ok": False}
        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)

        ttk.Label(frm, text="Bitte Betreff für den Versand/Export eingeben:").grid(row=0, column=0, sticky="w", pady=(0, 6))
        v_sub = tk.StringVar()
        ent = ttk.Entry(frm, textvariable=v_sub)
        ent.grid(row=1, column=0, sticky="ew")
        ent.focus_set()

        def accept(_e=None) -> None:
            val = v_sub.get().strip()
            if not val:
                messagebox.showwarning("Hinweis", "Bitte einen Betreff eingeben oder Abbrechen wählen.", parent=dlg)
                return
            self.v_betreff.set(val)
            result["ok"] = True
            dlg.destroy()

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, sticky="e", pady=(12, 0))
        self._make_btn(btns, "Abbrechen", dlg.destroy, palette="blue", width=105, height=30).pack(
            side="right", padx=(6, 0)
        )
        self._make_btn(btns, "Übernehmen & starten", accept, palette="primary", width=165, height=30).pack(side="right")

        dlg.bind("<Return>", accept)
        dlg.bind("<Escape>", lambda _e: dlg.destroy())
        dlg.wait_window()
        return result["ok"]

    def _set_running(self, running: bool) -> None:
        self._is_running = running
        state = tk.DISABLED if running else tk.NORMAL
        self.btn_save.configure(state=state)
        self.btn_stop.configure(state=tk.NORMAL if running else tk.DISABLED)
        self._sync_footer_actions()

    def _request_stop(self) -> None:
        if self._is_running:
            self._stop_event.set()
            self.btn_stop.configure(state=tk.DISABLED)
            self.status_var_set("Stopp angefordert – breche nach aktuellem Durchlauf ab…")
            write_log("INFO", "Abbruch durch Benutzer angefordert.")

    def _run_generation(self) -> None:
        if self._is_running:
            return

        out_pdf = bool(self.v_out_pdf.get())
        out_print = bool(self.v_out_print.get())
        need_mail = bool(self.v_out_mail.get())

        if not out_pdf and not out_print and not need_mail:
            messagebox.showwarning(
                "Keine Ausgabe",
                "Bitte „Als PDF speichern“, „Druck im Anschluss“ oder Outlook-Versand auswählen.",
                parent=self,
            )
            return

        pdf_dir = Path(self.v_pdf_dir.get().strip()) if self.v_pdf_dir.get().strip() else None
        if out_print and not out_pdf:
            messagebox.showwarning(
                "PDF erforderlich",
                "Für „Druck im Anschluss“ muss „Als PDF speichern“ aktiv sein, damit die frisch erzeugten PDFs gedruckt werden können.",
                parent=self,
            )
            return

        if out_pdf and pdf_dir is None:
            messagebox.showwarning("Kein Zielordner", "Bitte einen PDF-Exportordner auswählen.", parent=self)
            return

        need_word = out_pdf or out_print
        if not self._prompt_missing_betreff():
            return

        if need_word and (not self.tpl_path or not self.tpl_path.exists()):
            messagebox.showwarning(
                "Vorlage fehlt",
                "Bitte im Tab „Profil, Pfade & Logos“ eine gültige vorlage.docm wählen.",
                parent=self,
            )
            return

        mail_tpl_path = self._resolve_mail_template_path()
        if need_mail and not mail_tpl_path.exists():
            messagebox.showwarning(
                "Mailvorlage fehlt",
                f"Die Mailvorlage wurde nicht gefunden:\n{mail_tpl_path}",
                parent=self,
            )
            return

        self._save_settings_from_ui()
        signature_path = self._resolve_signature_path() if self.v_sign_enabled.get() else None
        logo_path = self._resolve_active_logo_path()
        logo_height_pt = self._get_logo_height_pt()
        printer_name = self._get_active_printer_name() if out_print else None
        prof = self._get_active_profile_data()

        body_text = self.txt_body.get("1.0", "end-1c").strip()
        betreff = self.v_betreff.get().strip()
        datum = self.v_datum.get().strip() or format_german_date()
        anlage_names = ", ".join(p.stem for p in self.attachments)

        base_data = {
            "bm_Bearbeiter": self.v_me_name.get().strip(),
            "bm_GrussName": self.v_me_name.get().strip(),
            "bm_Position": self.v_me_pos.get().strip(),
            "bm_Abteilung": self.v_me_abt.get().strip(),
            "bm_Telefon": self.v_me_tel.get().strip(),
            "bm_Fax": self.v_me_fax.get().strip() or "--",
            "bm_EMail": self.v_me_mail.get().strip(),
            "bm_Datum": datum,
            "bm_Betreff": betreff,
            "bm_Text": body_text,
            "bm_Anlage": f"Anlage: {anlage_names}" if anlage_names else "",
            "bm_Anlagen": f"Anlage: {anlage_names}" if anlage_names else "",
            "bm_Absenderzeile": prof.get("absenderzeile", ""),
            "bm_Fuss_Links": prof.get("fuss_links", ""),
            "bm_Fuss_Mitte": prof.get("fuss_mitte", ""),
            "bm_Fuss_Rechts": prof.get("fuss_rechts", ""),
            "bm_neuerPreis": "",
            "bm_AlterPreis": "",
            "bm_Steigerung_Prozent": "",
            "bm_Geaenderte_Positionen": "",
        }

        jobs: list[tuple[str, dict[str, str], str]] = []
        is_serie = not self.v_einzel_aktiv.get()

        if is_serie:
            staged_map = self._staged_price_change_map()
            use_price_change = self.versand_puffer.mode == "price_change" and bool(staged_map)
            if use_price_change:
                records_by_id = {
                    int(rec["id"]): rec
                    for rec in self.records
                    if rec.get("id") is not None and str(rec.get("id")).isdigit()
                }
                chosen: list[dict[str, Any]] = []
                for kid, entry in staged_map.items():
                    rec = dict(records_by_id.get(kid) or {})
                    rec.setdefault("id", kid)
                    if entry.get("firma") and not rec.get("Firma"):
                        rec["Firma"] = entry["firma"]
                    if "alt" in entry and not rec.get("AlterPreis"):
                        rec["AlterPreis"] = entry["alt"]
                    if "neu" in entry and not rec.get("NeuerPreis"):
                        rec["NeuerPreis"] = entry["neu"]
                    if "steigerung" in entry and not rec.get("Steigerung_Prozent"):
                        rec["Steigerung_Prozent"] = entry["steigerung"]
                    chosen.append(rec)
            else:
                if not self.records:
                    messagebox.showwarning(
                        "Keine Daten", "Bitte zuerst Daten laden (data.db oder CSV/Excel).", parent=self
                    )
                    return
                self._sync_selected_indices_from_keys()
                chosen = [rec for i, rec in enumerate(self.records) if i in self.selected_indices]
                if not chosen:
                    messagebox.showwarning("Keine Auswahl", "Bitte mindestens einen Datensatz ankreuzen (☑).", parent=self)
                    return
            for rec in chosen:
                d = dict(base_data)
                d["bm_Anschrift"] = build_address_block(rec)
                d["bm_Anrede"] = build_salutation(rec)
                d["bm_neuerPreis"] = format_eur(pick_value(rec, "NeuerPreis", "Neuer Preis", "bm_neuerPreis"))
                d["bm_AlterPreis"] = format_eur(pick_value(rec, "AlterPreis", "Alter Preis", "bm_AlterPreis"))
                d["bm_Steigerung_Prozent"] = format_percent(
                    pick_value(rec, "Steigerung_Prozent", "Steigerung", "Erhoehung", "bm_Steigerung_Prozent")
                )
                d["bm_Geaenderte_Positionen"] = self._format_changed_positions_text(rec.get("id"))
                label = pick_value(rec, "Firma", "Person", "Name", "Nachname", "Vorname") or "Empfaenger"
                mail_to = pick_value(rec, "Mail", "EMail", "E-Mail")
                d["bm_Mail"] = mail_to
                jobs.append((label, d, mail_to))
        else:
            d = dict(base_data)
            lines = [
                self.v_firma.get().strip(),
                self.v_person.get().strip(),
                self.v_abteilung_e.get().strip(),
                self.v_strasse.get().strip(),
                self.v_plz_ort.get().strip(),
            ]
            d["bm_Anschrift"] = "\r".join([ln for ln in lines if ln])
            d["bm_Anrede"] = self.v_anrede.get().strip()
            mail_to = self.v_mail_to.get().strip()
            d["bm_Mail"] = mail_to
            label = self.v_firma.get().strip() or self.v_person.get().strip() or "Einzelbrief"
            jobs.append((label, d, mail_to))

        self._stop_event.clear()
        self.progress.configure(maximum=len(jobs), value=0)
        self._set_running(True)

        worker = threading.Thread(
            target=self._generation_worker,
            args=(
                jobs,
                self.tpl_path,
                pdf_dir,
                out_pdf,
                out_print,
                printer_name,
                need_mail,
                mail_tpl_path,
                list(self.attachments),
                self.v_num_anhang.get(),
                self.v_center_anhang.get(),
                is_serie and len(jobs) > 1,
                betreff,
                datum,
                signature_path,
                logo_path,
                logo_height_pt,
                self._stop_event,
                self._job_queue,
            ),
            daemon=True,
        )
        worker.start()

    @staticmethod
    def _generation_worker(
        jobs: list[tuple[str, dict[str, str], str]],
        tpl_path: Path | None,
        pdf_dir: Path | None,
        out_pdf: bool,
        out_print: bool,
        printer_name: str | None,
        need_mail: bool,
        mail_tpl_path: Path,
        attachments: list[Path],
        number_attachments: bool,
        center_attachments: bool,
        use_prefix: bool,
        betreff: str,
        datum: str,
        signature_path: Path | None,
        logo_path: Path | None,
        logo_height_pt: float,
        stop_evt: threading.Event,
        out_q: queue.Queue[tuple[str, Any]],
    ) -> None:
        done_count = 0
        pending_pdfs: list[Path] = []
        sumatra_path = find_sumatra_pdf() if out_print else None

        try:
            need_word = out_pdf or out_print
            word_ctx = WordEngine(tpl_path) if (need_word and tpl_path) else None
            if word_ctx is not None:
                word_ctx.__enter__()
            try:
                for idx, (label, d, mail_to) in enumerate(jobs, start=1):
                    if stop_evt.is_set():
                        out_q.put(("stopped", (done_count, len(jobs))))
                        return

                    out_q.put(("status", f"Verarbeite {idx}/{len(jobs)}: {label} …"))
                    prefix = f"{idx:03d}_" if use_prefix else ""
                    fname = sanitize_filename(f"{prefix}{betreff}_{label}_{datum}") + ".pdf"
                    pdf_path = (pdf_dir / fname) if (pdf_dir and out_pdf) else None

                    if word_ctx is not None:
                        word_ctx.generate_letter(
                            data=d,
                            attachments=attachments,
                            number_attachments=number_attachments,
                            center_attachments=center_attachments,
                            pdf_output=pdf_path,
                            signature_path=signature_path,
                            logo_path=logo_path,
                            logo_height_pt=logo_height_pt,
                        )

                    if need_mail:
                        send_outlook_template_mail(
                            template_oft=mail_tpl_path,
                            mail_to=mail_to,
                            subject=betreff,
                            placeholders=d,
                            attachments=attachments,
                            signature_path=signature_path,
                            logo_path=logo_path,
                            logo_height_pt=logo_height_pt,
                        )

                    if out_print and pdf_path is not None and pdf_path.exists():
                        pending_pdfs.append(pdf_path)
                        if len(pending_pdfs) >= PRINT_BATCH_SIZE:
                            print_existing_pdfs_in_batches(
                                pending_pdfs,
                                printer_name=printer_name,
                                sumatra_path=sumatra_path,
                                batch_size=PRINT_BATCH_SIZE,
                                stop_evt=stop_evt,
                                on_status=lambda msg: out_q.put(("status", msg)),
                            )
                            pending_pdfs.clear()

                    done_count += 1
                    out_q.put(("progress", done_count))
                    write_log(
                        "INFO",
                        f"Verarbeitet ({idx}/{len(jobs)}): {pdf_path or label} | "
                        f"PDF={out_pdf} | Druck_im_Anschluss={out_print} ({printer_name or 'System'}) | Mail={need_mail}",
                    )

                if out_print and pending_pdfs and not stop_evt.is_set():
                    print_existing_pdfs_in_batches(
                        pending_pdfs,
                        printer_name=printer_name,
                        sumatra_path=sumatra_path,
                        batch_size=PRINT_BATCH_SIZE,
                        stop_evt=stop_evt,
                        on_status=lambda msg: out_q.put(("status", msg)),
                    )
                    pending_pdfs.clear()
            finally:
                if word_ctx is not None:
                    word_ctx.__exit__(None, None, None)

            out_q.put(("done", done_count))
        except Exception as exc:
            write_log("ERROR", f"Ausführung fehlgeschlagen: {exc}")
            out_q.put(("error", str(exc)))

    def _poll_job_queue(self) -> None:
        try:
            while True:
                kind, payload = self._job_queue.get_nowait()
                if kind == "status":
                    self.status_var_set(payload)
                elif kind == "progress":
                    self.progress.configure(value=payload)
                elif kind == "lock_lost":
                    self.data_db_readonly = True
                    self.readonly_var.set(True)
                    self._lock_token = None
                    self._lock_db_path = None
                    self._reload_stamm_view()
                    self.status_var_set("Schreibsperre verloren – data.db zurück auf READ-ONLY.")
                    messagebox.showwarning(
                        "Schreibsperre verloren",
                        f"Die Schreibsperre für {payload} konnte nicht erneuert werden.\n"
                        "data.db wurde aus Sicherheitsgründen auf READ-ONLY gesetzt.",
                        parent=self,
                    )
                elif kind == "stopped":
                    done_n, total_n = payload
                    self._set_running(False)
                    self.status_var_set(f"Gestoppt: {done_n} von {total_n} erledigt.")
                    messagebox.showinfo("Gestoppt", f"Vorgang gestoppt ({done_n} von {total_n} erledigt).", parent=self)
                elif kind == "done":
                    self._set_running(False)
                    self.status_var_set(f"Fertig: {payload} Eintrag/Einträge verarbeitet.")
                    messagebox.showinfo("Fertig", f"{payload} Eintrag/Einträge erfolgreich verarbeitet.", parent=self)
                elif kind == "error":
                    self._set_running(False)
                    self.status_var_set("Fehler aufgetreten (Details in pc.log).")
                    messagebox.showerror("Fehler", payload, parent=self)
        except queue.Empty:
            pass
        self.after(100, self._poll_job_queue)

    def _on_exit(self) -> None:
        self._close_baustein_popup()
        if self._is_running:
            self._stop_event.set()
        if self.dirty:
            choice = confirm_unsaved_changes(self, action_label="Beenden")
            if choice == "cancel":
                return
            if choice == "save":
                self._save_settings_from_ui()
        self._release_data_db_lock()
        removed_prev, locked_prev = cleanup_preview_dir(max_age_hours=PREVIEW_MAX_AGE_HOURS)
        if removed_prev or locked_prev:
            write_log("INFO", f"Preview-Cleanup beim Beenden: {removed_prev} gelöscht, {locked_prev} gesperrt.")
        self.destroy()


if __name__ == "__main__":
    try:
        _trace_boot("MAIN_LOOP_ENTER")
        app = DokuDingsApp()
        app.mainloop()
        _trace_boot("MAIN_LOOP_EXIT")
    except Exception as exc:
        log_file = get_log_path()
        tb = traceback.format_exc()
        _trace_boot(f"FATAL: {exc}")
        write_log("FATAL", f"{exc}\n{tb}", log_path=log_file)
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Startfehler", f"{exc}\n\nDetails in:\n{log_file}")
            root.destroy()
        except Exception:
            pass
