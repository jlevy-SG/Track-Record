"""
Track Record Remittance Updater — GUI Entry Point
Premium dark-themed interface. Silicon Valley approved.
Double-click this file to launch.
"""

import customtkinter as ctk
from tkinter import filedialog, Canvas
import threading
import os
import sys
import math
import time
from pathlib import Path

# Resolve project paths relative to this script
SCRIPT_DIR = Path(__file__).resolve().parent
INPUT_FOLDER = SCRIPT_DIR / "_input"
LOG_FOLDER = SCRIPT_DIR / "_logs"

# ── Track Record Workbook Path ────────────────────────────────────────────────
# This is the live workbook that gets updated. Update this path each quarter.
_TR_ROOT = Path.home() / "Saluda Grade Advisory LLC" / "Saluda Grade CRE - Track Record"
WORKBOOK_PATH = _TR_ROOT / "Track Record.xlsx"  # update as needed

# Ensure folders exist
INPUT_FOLDER.mkdir(exist_ok=True)
LOG_FOLDER.mkdir(exist_ok=True)

import shutil

# Add script dir to path for imports
sys.path.insert(0, str(SCRIPT_DIR))
from extractor import run_update


def _load_project_fonts():
    """Load bundled TTF fonts from the fonts/ subfolder into the GDI font cache.
    Uses FR_PRIVATE so fonts are available to this process only — no install needed.
    """
    import ctypes
    fonts_dir = SCRIPT_DIR / "fonts"
    if not fonts_dir.exists():
        return
    gdi32 = ctypes.windll.gdi32
    for ttf in sorted(fonts_dir.glob("*.ttf")):
        gdi32.AddFontResourceExW(str(ttf), 0x10, 0)  # 0x10 = FR_PRIVATE


_load_project_fonts()


# ── Design Tokens (Warm Cream) ─────────────────────────────────────────────────

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

# Base palette — warm cream/ivory
BG_PRIMARY = "#FFFDF7"       # warm white
BG_SECONDARY = "#FBF8F1"    # cream
BG_TERTIARY = "#F3EDE3"     # sand
BORDER = "#E8DFD1"          # warm tan
BORDER_SUBTLE = "#F0E9DD"   # light tan

# Text — warm neutrals
TEXT_PRIMARY = "#1C1917"     # stone-900
TEXT_SECONDARY = "#57534E"  # stone-600
TEXT_MUTED = "#78716C"      # stone-500
TEXT_DIMMED = "#A8A29E"     # stone-400

# Accent — terracotta/amber warmth
ACCENT_PRIMARY = "#B45309"   # amber-700
ACCENT_SECONDARY = "#D97706" # amber-600
ACCENT_GLOW = "#F59E0B"     # amber-500
ACCENT_DEEP = "#92400E"     # amber-800
ACCENT_BG = "#FEF3C7"       # amber-100

# Semantic
SUCCESS = "#15803D"          # green-700
SUCCESS_BG = "#DCFCE7"      # green-100
WARNING = "#A16207"         # yellow-700
WARNING_BG = "#FEF9C3"      # yellow-100
ERROR = "#BE123C"           # rose-700
ERROR_BG = "#FFE4E6"        # rose-100

# Fonts — Libre Baskerville (bundled) with fallbacks
FONT_FAMILY = "Libre Baskerville"
FONT_DISPLAY = (FONT_FAMILY, 32)
FONT_HEADING = (FONT_FAMILY, 18)
FONT_BODY = (FONT_FAMILY, 13)
FONT_SMALL = (FONT_FAMILY, 11)
FONT_TINY = (FONT_FAMILY, 9)
FONT_MONO = ("JetBrains Mono, Cascadia Code, Consolas", 11)
FONT_MONO_SM = ("JetBrains Mono, Cascadia Code, Consolas", 10)

# Animation
ANIM_FPS = 60
ANIM_DURATION_MS = 300


# ── Animated Gradient Bar ─────────────────────────────────────────────────────

class GradientBar(Canvas):
    """Animated gradient progress bar with glow effect."""

    def __init__(self, parent, height=3, **kwargs):
        super().__init__(parent, height=height, highlightthickness=0, bg=BG_PRIMARY, **kwargs)
        self._phase = 0.0
        self._active = False
        self._progress = 0.0  # 0.0 to 1.0
        self._target_progress = 0.0
        self._mode = "idle"  # idle, indeterminate, progress, done

    def start_indeterminate(self):
        self._mode = "indeterminate"
        self._active = True
        self._animate()

    def set_progress(self, value: float):
        self._mode = "progress"
        self._target_progress = min(1.0, max(0.0, value))
        if not self._active:
            self._active = True
            self._animate()

    def complete(self):
        self._mode = "done"
        self._target_progress = 1.0

    def reset(self):
        self._mode = "idle"
        self._active = False
        self._progress = 0.0
        self._target_progress = 0.0
        self.delete("all")

    def _animate(self):
        if not self._active:
            return

        self.delete("all")
        w = self.winfo_width()
        h = self.winfo_height()

        if w <= 1:
            self.after(16, self._animate)
            return

        if self._mode == "indeterminate":
            self._phase += 0.03
            # Sliding highlight — warm amber sweep
            center = (math.sin(self._phase) * 0.5 + 0.5) * w
            spread = w * 0.3

            for x in range(w):
                dist = abs(x - center) / spread
                intensity = max(0, 1 - dist * dist)
                r = int(232 + intensity * 13)
                g = int(223 + intensity * -64)
                b = int(209 + intensity * -180)
                color = f"#{min(r,255):02x}{max(g,0):02x}{max(b,0):02x}"
                self.create_line(x, 0, x, h, fill=color)

        elif self._mode in ("progress", "done"):
            # Smooth progress interpolation
            self._progress += (self._target_progress - self._progress) * 0.08
            fill_w = int(self._progress * w)

            # Background track
            self.create_rectangle(0, 0, w, h, fill=BG_TERTIARY, outline="")

            # Gradient fill — amber to terracotta
            for x in range(fill_w):
                t = x / max(1, w)
                r = int(245 * (1 - t) + 180 * t)
                g = int(158 * (1 - t) + 83 * t)
                b = int(11 * (1 - t) + 9 * t)
                color = f"#{r:02x}{g:02x}{b:02x}"
                self.create_line(x, 0, x, h, fill=color)

            if self._mode == "done" and self._progress > 0.99:
                self._active = False
                return

        if self._active:
            self.after(16, self._animate)


# ── Pulsing Dot Indicator ─────────────────────────────────────────────────────

class PulsingDot(Canvas):
    """Animated pulsing status dot."""

    def __init__(self, parent, size=8, color=SUCCESS, **kwargs):
        super().__init__(parent, width=size + 8, height=size + 8,
                         highlightthickness=0, bg=BG_PRIMARY, **kwargs)
        self._size = size
        self._color = color
        self._phase = 0.0
        self._active = False
        self._draw_static()

    def _draw_static(self):
        self.delete("all")
        cx, cy = (self._size + 8) / 2, (self._size + 8) / 2
        r = self._size / 2
        self.create_oval(cx - r, cy - r, cx + r, cy + r, fill=self._color, outline="")

    def set_color(self, color):
        self._color = color
        if not self._active:
            self._draw_static()

    def start_pulse(self):
        self._active = True
        self._animate()

    def stop_pulse(self):
        self._active = False
        self._draw_static()

    def _animate(self):
        if not self._active:
            return
        self.delete("all")
        self._phase += 0.08

        cx, cy = (self._size + 8) / 2, (self._size + 8) / 2
        r = self._size / 2

        # Glow ring
        glow_scale = 1 + math.sin(self._phase) * 0.4
        glow_r = r * glow_scale * 1.8
        glow_alpha = int(80 + math.sin(self._phase) * 40)
        # Approximate alpha with color mixing
        self.create_oval(
            cx - glow_r, cy - glow_r, cx + glow_r, cy + glow_r,
            fill="", outline=self._color, width=1
        )

        # Core dot
        self.create_oval(cx - r, cy - r, cx + r, cy + r, fill=self._color, outline="")

        self.after(33, self._animate)


# ── Animated Counter ──────────────────────────────────────────────────────────

class AnimatedCounter:
    """Smoothly animate a number label from current to target value."""

    def __init__(self, label: ctk.CTkLabel, duration_ms=600):
        self._label = label
        self._duration = duration_ms
        self._current = 0
        self._target = 0
        self._start_time = 0
        self._start_val = 0
        self._animating = False

    def set(self, value: int):
        self._target = value
        self._start_val = self._current
        self._start_time = time.time() * 1000
        if not self._animating:
            self._animating = True
            self._tick()

    def _tick(self):
        elapsed = time.time() * 1000 - self._start_time
        t = min(1.0, elapsed / self._duration)
        # Ease out cubic
        t = 1 - (1 - t) ** 3

        self._current = self._start_val + (self._target - self._start_val) * t
        self._label.configure(text=str(int(self._current)))

        if t < 1.0:
            self._label.after(16, self._tick)
        else:
            self._current = self._target
            self._label.configure(text=str(self._target))
            self._animating = False


# ── Typewriter Log Effect ─────────────────────────────────────────────────────

class TypewriterLog:
    """Queue-based log that types messages character by character for flair."""

    def __init__(self, textbox: ctk.CTkTextbox, chars_per_tick=8, tick_ms=8):
        self._textbox = textbox
        self._chars_per_tick = chars_per_tick
        self._tick_ms = tick_ms
        self._queue: list[str] = []
        self._typing = False
        self._instant_mode = False

    def set_instant(self, instant: bool):
        self._instant_mode = instant

    def append(self, msg: str):
        self._queue.append(msg + "\n")
        if not self._typing:
            self._process_queue()

    def _process_queue(self):
        if not self._queue:
            self._typing = False
            return
        self._typing = True
        text = self._queue.pop(0)

        if self._instant_mode or len(text) > 200:
            self._textbox.configure(state="normal")
            self._textbox.insert("end", text)
            self._textbox.see("end")
            self._textbox.configure(state="disabled")
            self._textbox.after(1, self._process_queue)
        else:
            self._type_chars(text, 0)

    def _type_chars(self, text: str, idx: int):
        if idx >= len(text):
            self._textbox.after(1, self._process_queue)
            return
        end = min(idx + self._chars_per_tick, len(text))
        chunk = text[idx:end]
        self._textbox.configure(state="normal")
        self._textbox.insert("end", chunk)
        self._textbox.see("end")
        self._textbox.configure(state="disabled")
        self._textbox.after(self._tick_ms, self._type_chars, text, end)


# ── Main Application ──────────────────────────────────────────────────────────

class TrackRecordApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Track Record")
        self.geometry("780x720")
        self.minsize(700, 640)
        self.configure(fg_color=BG_PRIMARY)

        self.workbook_path: Path = WORKBOOK_PATH
        self._build_ui()
        self._check_workbook()

    def _build_ui(self):
        # ── Gradient top bar ──
        self.gradient_bar = GradientBar(self, height=2)
        self.gradient_bar.pack(fill="x", side="top")

        # ── Scrollable main frame ──
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.pack(fill="both", expand=True, padx=40, pady=32)

        # ── Header with animated dot ──
        header = ctk.CTkFrame(main, fg_color="transparent")
        header.pack(fill="x", pady=(0, 28))

        title_row = ctk.CTkFrame(header, fg_color="transparent")
        title_row.pack(fill="x")

        ctk.CTkLabel(
            title_row, text="Track Record",
            font=ctk.CTkFont(family=FONT_FAMILY, size=30, weight="bold"),
            text_color=TEXT_PRIMARY
        ).pack(side="left")

        # Version badge
        version_badge = ctk.CTkFrame(title_row, fg_color=ACCENT_BG, corner_radius=6)
        version_badge.pack(side="left", padx=(12, 0), pady=(4, 0))
        ctk.CTkLabel(
            version_badge, text="v1.0",
            font=ctk.CTkFont(family=FONT_FAMILY, size=10, weight="bold"),
            text_color=ACCENT_PRIMARY, padx=8, pady=2
        ).pack()

        # Status dot
        self.status_dot = PulsingDot(title_row, size=8, color=TEXT_MUTED)
        self.status_dot.pack(side="right", padx=(0, 4))

        self.status_label = ctk.CTkLabel(
            title_row, text="Idle",
            font=ctk.CTkFont(family=FONT_FAMILY, size=11),
            text_color=TEXT_MUTED
        )
        self.status_label.pack(side="right", padx=(0, 6))

        ctk.CTkLabel(
            header, text="Automated remittance ingestion for Gross Cashflows",
            font=ctk.CTkFont(family=FONT_FAMILY, size=13),
            text_color=TEXT_DIMMED
        ).pack(anchor="w", pady=(6, 0))

        # ── Divider ──
        ctk.CTkFrame(main, fg_color=BORDER_SUBTLE, height=1).pack(fill="x", pady=(0, 24))

        # ── Cards row ──
        cards = ctk.CTkFrame(main, fg_color="transparent")
        cards.pack(fill="x", pady=(0, 20))
        cards.columnconfigure(0, weight=1)
        cards.columnconfigure(1, weight=1)
        cards.columnconfigure(2, weight=1)

        # ── Workbook Card ──
        self._build_workbook_card(cards)

        # ── Input Files Card ──
        self._build_input_card(cards)

        # ── Stats Card ──
        self._build_stats_card(cards)

        # ── Action Row ──
        action_row = ctk.CTkFrame(main, fg_color="transparent")
        action_row.pack(fill="x", pady=(4, 20))

        self.run_btn = ctk.CTkButton(
            action_row, text="   Run Update", height=52, width=220,
            font=ctk.CTkFont(family=FONT_FAMILY, size=14, weight="bold"),
            fg_color=ACCENT_DEEP, hover_color=ACCENT_SECONDARY,
            text_color="#FFFDF7",
            corner_radius=12, command=self.start_update,
            state="disabled", border_width=1, border_color=ACCENT_PRIMARY
        )
        self.run_btn.pack(side="left")

        self.open_btn = ctk.CTkButton(
            action_row, text="Open Workbook", height=52,
            font=ctk.CTkFont(family=FONT_FAMILY, size=13),
            fg_color="transparent", hover_color=BG_TERTIARY,
            corner_radius=12, text_color=TEXT_SECONDARY,
            border_width=1, border_color=BORDER,
            command=self.open_workbook
        )
        # Hidden until needed

        self.summary_label = ctk.CTkLabel(
            action_row, text="",
            font=ctk.CTkFont(family=FONT_FAMILY, size=12),
            text_color=TEXT_MUTED
        )
        self.summary_label.pack(side="right", padx=(0, 4))

        # ── Log Panel ──
        log_panel = ctk.CTkFrame(main, fg_color=BG_SECONDARY, corner_radius=12,
                                  border_width=1, border_color=BORDER_SUBTLE)
        log_panel.pack(fill="both", expand=True)

        # Log header
        log_header = ctk.CTkFrame(log_panel, fg_color="transparent")
        log_header.pack(fill="x", padx=16, pady=(14, 0))

        ctk.CTkLabel(
            log_header, text="Console",
            font=ctk.CTkFont(family=FONT_FAMILY, size=11, weight="bold"),
            text_color=TEXT_MUTED
        ).pack(side="left")

        self.log_status_pill = ctk.CTkLabel(
            log_header, text=" READY ",
            font=ctk.CTkFont(family=FONT_FAMILY, size=9, weight="bold"),
            text_color=TEXT_MUTED, fg_color=BG_TERTIARY,
            corner_radius=4
        )
        self.log_status_pill.pack(side="right")

        # Subtle divider in log
        ctk.CTkFrame(log_panel, fg_color=BORDER_SUBTLE, height=1).pack(fill="x", padx=16, pady=(10, 0))

        # Log textbox
        self.log_textbox = ctk.CTkTextbox(
            log_panel, height=180,
            font=ctk.CTkFont(family="JetBrains Mono, Cascadia Code, Consolas", size=11),
            fg_color="#FAF7F0", text_color="#44403C",
            border_width=0, corner_radius=8,
            activate_scrollbars=True
        )
        self.log_textbox.pack(fill="both", expand=True, padx=12, pady=(8, 12))
        self.log_textbox.configure(state="disabled")

        # Typewriter effect for log
        self.typewriter = TypewriterLog(self.log_textbox, chars_per_tick=12, tick_ms=6)

        # Initialize input count
        self._refresh_input_count()

    # ── Card Builders ─────────────────────────────────────────────────────────

    def _build_workbook_card(self, parent):
        card = ctk.CTkFrame(parent, fg_color=BG_SECONDARY, corner_radius=12,
                            border_width=1, border_color=BORDER_SUBTLE)
        card.grid(row=0, column=0, sticky="nsew", padx=(0, 6), ipady=6)

        ctk.CTkLabel(
            card, text="📊",
            font=ctk.CTkFont(size=20)
        ).pack(anchor="w", padx=16, pady=(14, 0))

        ctk.CTkLabel(
            card, text="Track Record",
            font=ctk.CTkFont(family=FONT_FAMILY, size=10, weight="bold"),
            text_color=TEXT_DIMMED
        ).pack(anchor="w", padx=16, pady=(8, 2))

        self.wb_label = ctk.CTkLabel(
            card, text=self.workbook_path.name,
            font=ctk.CTkFont(family=FONT_FAMILY, size=12),
            text_color=TEXT_SECONDARY, anchor="w", wraplength=200
        )
        self.wb_label.pack(anchor="w", padx=16, pady=(0, 4))

        self.wb_status = ctk.CTkLabel(
            card, text="Checking...",
            font=ctk.CTkFont(family=FONT_FAMILY, size=11),
            text_color=TEXT_MUTED
        )
        self.wb_status.pack(anchor="w", padx=16, pady=(0, 14))

    def _build_input_card(self, parent):
        card = ctk.CTkFrame(parent, fg_color=BG_SECONDARY, corner_radius=12,
                            border_width=1, border_color=BORDER_SUBTLE)
        card.grid(row=0, column=1, sticky="nsew", padx=6, ipady=6)

        ctk.CTkLabel(
            card, text="📁",
            font=ctk.CTkFont(size=20)
        ).pack(anchor="w", padx=16, pady=(14, 0))

        ctk.CTkLabel(
            card, text="Remittance Files",
            font=ctk.CTkFont(family=FONT_FAMILY, size=10, weight="bold"),
            text_color=TEXT_DIMMED
        ).pack(anchor="w", padx=16, pady=(8, 2))

        self.input_count_label = ctk.CTkLabel(
            card, text="0",
            font=ctk.CTkFont(family=FONT_FAMILY, size=26, weight="bold"),
            text_color=TEXT_PRIMARY
        )
        self.input_count_label.pack(anchor="w", padx=16, pady=(0, 2))
        self.input_counter = AnimatedCounter(self.input_count_label)

        self.input_detail = ctk.CTkLabel(
            card, text="No files yet",
            font=ctk.CTkFont(family=FONT_FAMILY, size=11),
            text_color=TEXT_DIMMED
        )
        self.input_detail.pack(anchor="w", padx=16, pady=(0, 6))

        ctk.CTkButton(
            card, text="Add Files", width=90, height=28,
            font=ctk.CTkFont(family=FONT_FAMILY, size=11),
            fg_color="transparent", hover_color=BG_TERTIARY,
            border_width=1, border_color=BORDER,
            corner_radius=6, text_color=TEXT_SECONDARY,
            command=self.add_input_files
        ).pack(anchor="w", padx=16, pady=(0, 14))

    def _build_stats_card(self, parent):
        card = ctk.CTkFrame(parent, fg_color=BG_SECONDARY, corner_radius=12,
                            border_width=1, border_color=BORDER_SUBTLE)
        card.grid(row=0, column=2, sticky="nsew", padx=(6, 0), ipady=6)

        ctk.CTkLabel(
            card, text="⚡",
            font=ctk.CTkFont(size=20)
        ).pack(anchor="w", padx=16, pady=(14, 0))

        ctk.CTkLabel(
            card, text="Last Run",
            font=ctk.CTkFont(family="Auria Sans, Avenir Next, Avenir, Segoe UI, Helvetica Neue", size=10, weight="bold"),
            text_color=TEXT_DIMMED
        ).pack(anchor="w", padx=16, pady=(8, 2))

        self.stats_value = ctk.CTkLabel(
            card, text="—",
            font=ctk.CTkFont(family="Auria Sans, Avenir Next, Avenir, Segoe UI, Helvetica Neue", size=26, weight="bold"),
            text_color=TEXT_PRIMARY
        )
        self.stats_value.pack(anchor="w", padx=16, pady=(0, 2))
        self.stats_counter = AnimatedCounter(self.stats_value)

        self.stats_detail = ctk.CTkLabel(
            card, text="rows written",
            font=ctk.CTkFont(family="Auria Sans, Avenir Next, Avenir, Segoe UI, Helvetica Neue", size=11),
            text_color=TEXT_DIMMED
        )
        self.stats_detail.pack(anchor="w", padx=16, pady=(0, 14))

    # ── Logic ─────────────────────────────────────────────────────────────────

    def _check_workbook(self):
        """Check if the hardcoded workbook exists and update UI accordingly."""
        if self.workbook_path.exists():
            self.wb_label.configure(text=self.workbook_path.name, text_color=TEXT_PRIMARY)
            self.wb_status.configure(text="Found", text_color=SUCCESS)
        else:
            self.wb_label.configure(text=self.workbook_path.name, text_color=TEXT_DIMMED)
            self.wb_status.configure(text="Not found", text_color=ERROR)
        self._update_run_btn()

    def _update_run_btn(self):
        """Enable Run button only if workbook exists and input files are present."""
        files = list(INPUT_FOLDER.glob("*.xls")) + list(INPUT_FOLDER.glob("*.xlsx"))
        ready = self.workbook_path.exists() and len(files) > 0
        self.run_btn.configure(state="normal" if ready else "disabled")

    def _refresh_input_count(self):
        files = list(INPUT_FOLDER.glob("*.xls")) + list(INPUT_FOLDER.glob("*.xlsx"))
        self.input_counter.set(len(files))
        self.input_detail.configure(
            text=f"{len(files)} file(s) queued" if files else "No files yet"
        )
        self._update_run_btn()

    def add_input_files(self):
        """Open file dialog and copy selected remittance files into _input/."""
        paths = filedialog.askopenfilenames(
            title="Select Remittance File(s)",
            filetypes=[("Excel files", "*.xls *.xlsx"), ("All files", "*.*")],
        )
        if not paths:
            return
        added = 0
        for p in paths:
            src = Path(p)
            dest = INPUT_FOLDER / src.name
            shutil.copy2(src, dest)
            self.log_message(f"+ Added: {src.name}")
            added += 1
        self._refresh_input_count()
        if added:
            self._set_status("ready", "Ready")

    def log_message(self, msg):
        self.typewriter.append(msg)

    def _set_status(self, state: str, text: str):
        colors = {
            "idle":    (TEXT_MUTED, BG_TERTIARY, TEXT_MUTED),
            "ready":   (SUCCESS, SUCCESS_BG, SUCCESS),
            "running": (WARNING, WARNING_BG, WARNING),
            "done":    (SUCCESS, SUCCESS_BG, SUCCESS),
            "error":   (ERROR, ERROR_BG, ERROR),
        }
        dot_color, pill_bg, pill_text = colors.get(state, colors["idle"])

        self.status_dot.set_color(dot_color)
        self.status_label.configure(text=text, text_color=dot_color)
        self.log_status_pill.configure(
            text=f" {text.upper()} ",
            text_color=pill_text, fg_color=pill_bg
        )

        if state == "running":
            self.status_dot.start_pulse()
        else:
            self.status_dot.stop_pulse()

    def start_update(self):
        self._refresh_input_count()

        if not self.workbook_path.exists():
            self.log_message("Workbook not found. Update WORKBOOK_PATH in gui.py.")
            self._set_status("error", "Error")
            return

        input_files = list(INPUT_FOLDER.glob("*.xls")) + list(INPUT_FOLDER.glob("*.xlsx"))
        if not input_files:
            self.log_message("No remittance files in _input/")
            self._set_status("error", "No Files")
            return

        # Enter running state
        self.run_btn.configure(state="disabled", text="   Processing...")
        self._set_status("running", "Running")
        self.gradient_bar.start_indeterminate()
        self.typewriter.set_instant(True)  # Fast mode during processing
        self.open_btn.pack_forget()

        # Clear log
        self.log_textbox.configure(state="normal")
        self.log_textbox.delete("1.0", "end")
        self.log_textbox.configure(state="disabled")

        threading.Thread(target=self._run_worker, daemon=True).start()

    def _run_worker(self):
        try:
            stats = run_update(
                workbook_path=self.workbook_path,
                input_folder=INPUT_FOLDER,
                log_fn=self.log_message,
            )
            self.typewriter.set_instant(False)
            self.log_message("")
            self.log_message("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")
            self.log_message("  ✓  Update completed successfully")
            self.log_message("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")

            self._set_status("done", "Complete")
            self.gradient_bar.complete()

            if stats:
                self.stats_counter.set(stats["written"])
                self.stats_detail.configure(text="rows written")
                self.summary_label.configure(
                    text=f"{stats['written']} written  ·  {stats['skipped_duplicate']} skipped  ·  {len(stats['deals_updated'])} deals",
                    text_color=TEXT_SECONDARY
                )
                self.open_btn.pack(side="left", padx=(16, 0))

        except Exception as e:
            self.typewriter.set_instant(False)
            self.log_message(f"\n❌ {e}")
            self._set_status("error", "Failed")
            self.gradient_bar.reset()
        finally:
            self.run_btn.configure(state="normal", text="   Run Update")

    def open_workbook(self):
        if self.workbook_path and self.workbook_path.exists():
            os.startfile(str(self.workbook_path))


if __name__ == "__main__":
    app = TrackRecordApp()
    app.mainloop()
