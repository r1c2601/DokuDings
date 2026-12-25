from __future__ import annotations

import tkinter as tk
from tkinter import ttk
from typing import Any, Callable, Optional

PALETTE = {
    # Warmer Papier-/Leinen-Grund statt feuchter Rauhfaser
    "bg_app": "#f4f2ed",
    "bg_surface": "#ffffff",
    "bg_subtle": "#eae6de",
    "bg_hover": "#dfd9ce",
    "border": "#cfc8bc",
    "border_strong": "#9c9385",
    "text": "#1c2430",
    "text_muted": "#5a6575",
    # Ruhiger Schiefer-/Stahlblau-Akzent + dezenter Warm-Amber-Akzent
    "accent": "#1e4e79",
    "accent_hover": "#163a5c",
    "accent_pressed": "#0f2942",
    "accent_soft": "#e3edf6",
    "accent_border": "#8fb2d1",
    "warm_soft": "#fdf4e7",
    "warm_border": "#e6c38c",
    "warm_text": "#92400e",
    "danger": "#991b1b",
    "danger_bg": "#fdf2f2",
    "danger_hover": "#f9dcdc",
    "selection_bg": "#d8e8f6",
    "selection_fg": "#0f172a",
    "zebra_bg": "#faf8f5",
    "scroll_track": "#eae6de",
    "scroll_thumb": "#a89f91",
    "scroll_thumb_hover": "#7c7366",
    "scroll_thumb_active": "#4a443c",
}


def apply_modern_theme(root: tk.Misc) -> ttk.Style:
    """Setzt ein ruhiges, warm-professionelles ttk-Theme mit gezielten Akzenten."""
    style = ttk.Style(root)
    if "clam" in style.theme_names():
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

    if isinstance(root, (tk.Tk, tk.Toplevel)):
        try:
            root.configure(bg=PALETTE["bg_app"])
        except tk.TclError:
            pass

    style.configure(".", font=("Segoe UI", 10), background=PALETTE["bg_app"], foreground=PALETTE["text"])
    style.configure("TFrame", background=PALETTE["bg_app"])
    style.configure("Card.TFrame", background=PALETTE["bg_surface"])
    style.configure("TLabel", background=PALETTE["bg_app"], foreground=PALETTE["text"])
    style.configure("Muted.TLabel", background=PALETTE["bg_app"], foreground=PALETTE["text_muted"])
    style.configure("Accent.TLabel", background=PALETTE["bg_app"], foreground=PALETTE["accent"])
    style.configure("Warn.TLabel", background=PALETTE["warm_soft"], foreground=PALETTE["warm_text"])

    style.configure(
        "TLabelframe",
        background=PALETTE["bg_surface"],
        foreground=PALETTE["text"],
        bordercolor=PALETTE["border"],
        relief="solid",
        borderwidth=1,
    )
    style.configure(
        "TLabelframe.Label",
        background=PALETTE["bg_app"],
        foreground=PALETTE["accent"],
        font=("Segoe UI", 10, "bold"),
        padding=(6, 1),
    )

    # Neutrale Sekundär-Buttons mit klarem Hover
    style.configure(
        "TButton",
        background=PALETTE["bg_surface"],
        foreground=PALETTE["text"],
        bordercolor=PALETTE["border"],
        lightcolor=PALETTE["bg_surface"],
        darkcolor=PALETTE["bg_surface"],
        relief="solid",
        borderwidth=1,
        padding=(10, 4),
    )
    style.map(
        "TButton",
        background=[
            ("disabled", PALETTE["bg_subtle"]),
            ("pressed", PALETTE["bg_hover"]),
            ("active", PALETTE["accent_soft"]),
        ],
        foreground=[("disabled", "#9ca3af"), ("active", PALETTE["accent_pressed"])],
        bordercolor=[("active", PALETTE["accent_border"]), ("disabled", PALETTE["border"])],
    )

    # Subtiler Werkzeug-Akzent (z. B. Platzhalter einfügen / Übernehmen)
    style.configure(
        "SoftAccent.TButton",
        background=PALETTE["accent_soft"],
        foreground=PALETTE["accent_pressed"],
        bordercolor=PALETTE["accent_border"],
        relief="solid",
        borderwidth=1,
        padding=(10, 4),
    )
    style.map(
        "SoftAccent.TButton",
        background=[("disabled", PALETTE["bg_subtle"]), ("pressed", "#cfe0f0"), ("active", "#d8e8f6")],
        foreground=[("disabled", "#9ca3af"), ("active", PALETTE["accent"])],
        bordercolor=[("active", PALETTE["accent"])],
    )

    # Hauptaktion (Start / Speichern)
    style.configure(
        "Primary.TButton",
        background=PALETTE["accent"],
        foreground="#ffffff",
        bordercolor=PALETTE["accent"],
        relief="solid",
        borderwidth=1,
        padding=(12, 5),
        font=("Segoe UI", 10, "bold"),
    )
    style.map(
        "Primary.TButton",
        background=[
            ("disabled", "#b8b2a8"),
            ("pressed", PALETTE["accent_pressed"]),
            ("active", PALETTE["accent_hover"]),
        ],
        foreground=[("disabled", "#f3f4f6"), ("active", "#ffffff")],
        bordercolor=[("disabled", "#b8b2a8"), ("active", PALETTE["accent_hover"])],
    )

    # Stopp / Löschen
    style.configure(
        "Danger.TButton",
        background=PALETTE["danger_bg"],
        foreground=PALETTE["danger"],
        bordercolor="#e5b4b4",
        relief="solid",
        borderwidth=1,
        padding=(10, 4),
    )
    style.map(
        "Danger.TButton",
        background=[("disabled", PALETTE["bg_subtle"]), ("pressed", "#f3c6c6"), ("active", PALETTE["danger_hover"])],
        foreground=[("disabled", "#9ca3af")],
    )

    style.configure(
        "TMenubutton",
        background=PALETTE["bg_surface"],
        foreground=PALETTE["text"],
        bordercolor=PALETTE["border"],
        relief="solid",
        borderwidth=1,
        padding=(9, 4),
    )
    style.map(
        "TMenubutton",
        background=[("disabled", PALETTE["bg_subtle"]), ("active", PALETTE["accent_soft"])],
        bordercolor=[("active", PALETTE["accent_border"])],
    )

    style.configure(
        "TEntry",
        fieldbackground=PALETTE["bg_surface"],
        foreground=PALETTE["text"],
        bordercolor=PALETTE["border"],
        lightcolor=PALETTE["border"],
        darkcolor=PALETTE["border"],
        padding=(5, 3),
    )
    style.map("TEntry", bordercolor=[("focus", PALETTE["accent"])])

    style.configure(
        "TCombobox",
        fieldbackground=PALETTE["bg_surface"],
        foreground=PALETTE["text"],
        bordercolor=PALETTE["border"],
        arrowcolor=PALETTE["accent"],
        padding=(4, 2),
    )
    style.map("TCombobox", bordercolor=[("focus", PALETTE["accent"])])

    style.configure("TCheckbutton", background=PALETTE["bg_app"], foreground=PALETTE["text"])
    style.configure("TRadiobutton", background=PALETTE["bg_app"], foreground=PALETTE["text"])

    # Tabs mit klarer aktiver Führung
    style.configure(
        "TNotebook",
        background=PALETTE["bg_app"],
        borderwidth=0,
        tabmargins=(0, 0, 0, 0),
    )
    style.configure(
        "TNotebook.Tab",
        background=PALETTE["bg_subtle"],
        foreground=PALETTE["text_muted"],
        bordercolor=PALETTE["border"],
        padding=(14, 7),
        font=("Segoe UI", 10, "bold"),
    )
    style.map(
        "TNotebook.Tab",
        background=[
            ("selected", PALETTE["bg_surface"]),
            ("active", PALETTE["accent_soft"]),
        ],
        foreground=[
            ("selected", PALETTE["accent"]),
            ("active", PALETTE["text"]),
        ],
        bordercolor=[
            ("selected", PALETTE["accent"]),
            ("active", PALETTE["accent_border"]),
        ],
    )

    # Tabellen
    style.configure(
        "Treeview",
        background=PALETTE["bg_surface"],
        fieldbackground=PALETTE["bg_surface"],
        foreground=PALETTE["text"],
        bordercolor=PALETTE["border"],
        relief="flat",
        rowheight=25,
        font=("Segoe UI", 10),
    )
    style.map(
        "Treeview",
        background=[("selected", PALETTE["selection_bg"])],
        foreground=[("selected", PALETTE["selection_fg"])],
    )
    style.configure(
        "Treeview.Heading",
        background=PALETTE["bg_subtle"],
        foreground=PALETTE["text"],
        bordercolor=PALETTE["border"],
        relief="flat",
        padding=(6, 5),
        font=("Segoe UI", 10, "bold"),
    )
    style.map("Treeview.Heading", background=[("active", PALETTE["accent_soft"])])

    style.configure(
        "TPanedwindow",
        background=PALETTE["bg_app"],
        sashwidth=5,
    )
    style.configure(
        "Horizontal.TProgressbar",
        background=PALETTE["accent"],
        troughcolor=PALETTE["bg_subtle"],
        bordercolor=PALETTE["border"],
    )

    return style


class FlatScrollbar(tk.Canvas):
    """Schmaler, flacher Scrollbar-Ersatz mit Hover-State und Auto-Hide."""

    def __init__(
        self,
        parent: tk.Widget,
        orient: str = "vertical",
        command: Optional[Callable[..., Any]] = None,
        thickness: int = 9,
        auto_hide: bool = True,
    ) -> None:
        self._orient = "horizontal" if orient == "horizontal" else "vertical"
        self._command = command
        self._thickness = max(7, int(thickness))
        self._auto_hide = bool(auto_hide)
        self._hidden = False

        kw: dict[str, Any] = {
            "highlightthickness": 0,
            "bd": 0,
            "bg": PALETTE["scroll_track"],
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

        if self._auto_hide:
            needed = (self._last - self._first) < 0.999
            mgr = self.winfo_manager()
            if not needed and mgr and not self._hidden:
                self._hidden = True
                if mgr == "grid":
                    self.grid_remove()
                elif mgr == "pack":
                    self.pack_forget()
            elif needed and self._hidden:
                self._hidden = False
                if mgr == "grid":
                    self.grid()
                elif mgr == "pack":
                    self.pack()

        self._redraw()

    def _thumb_rect(self) -> Optional[tuple[float, float, float, float]]:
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

    def _draw_pill(self, x1: float, y1: float, x2: float, y2: float, fill: str) -> None:
        r = min(4.0, abs(x2 - x1) / 2.0, abs(y2 - y1) / 2.0)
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
            PALETTE["scroll_thumb_active"]
            if self._dragging
            else (PALETTE["scroll_thumb_hover"] if self._hover else PALETTE["scroll_thumb"])
        )
        self._draw_pill(rect[0], rect[1], rect[2], rect[3], fill=color)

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
