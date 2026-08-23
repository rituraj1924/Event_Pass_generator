"""
gui_app.py
==========
Full GUI for the Freshers' Party 2026 Pass Generator & Email Distributor
Built with tkinter - dark themed, interactive, with live pass preview.

Features:
  - Tab 1: Excel Import (bulk process from Google Forms export)
  - Tab 2: Manual Entry (single attendee with all Google Form fields)
  - Live pass preview (thumbnail updates on generate)
  - Real-time Batch Progress Popup Modal:
      * Live sending counter & progress bar
      * Real-time attendee name & email being processed
      * Live stats (Sent, Skipped, Missing, Failed)
      * Comprehensive Completion Summary Popup showing total sent and full
        breakdown of all unsent/skipped attendees (Name, Email, Reason)
      * Copy unsent list to clipboard & open passes folder
  - SMTP configuration panel (pre-filled & saved)
  - Dry-run toggle
  - Scrollable log console
"""

from __future__ import annotations

import io
import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from pathlib import Path
from PIL import Image, ImageTk

# ── Redirect stdout/stderr to UTF-8 early ───────────────────────────────────
if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")

# ── Local imports ─────────────────────────────────────────────────────────────
try:
    import importlib.util as _ilu, sys as _sys
    _spec = _ilu.spec_from_file_location(
        "pass_gen",
        str(Path(__file__).parent / "pass.py")
    )
    pass_gen = _ilu.module_from_spec(_spec)
    _sys.modules["pass_gen"] = pass_gen
    _spec.loader.exec_module(pass_gen)
    generate_pass    = pass_gen.generate_pass
    _serial_from_utr = pass_gen._serial_from_utr
    from email_distributor import send_pass_email
    import pandas as pd
except ImportError as e:
    messagebox.showerror("Import Error", f"Missing dependency:\n{e}\n\nRun: pip install -r requirements.txt")
    sys.exit(1)

# ═══════════════════════════════════════════════════════════════════════════
# DEFAULT CONFIG  (user can change inside GUI)
# ═══════════════════════════════════════════════════════════════════════════
DEFAULT = {
    "event_name":     "Freshers' Party 2026",
    "event_subtitle": "Freshtastic Fusion",
    "event_date":     "11 September 2026",
    "event_time":     "11:00 AM - 4:00 PM",
    "event_venue":    "Kasturba DSEU Pitampura Campus",
    "dress_code":     "Casual / Traditional",
    "gates_open":     "11:00 AM",
    "banner_path":    str(Path(__file__).parent / "banner.jpg"),
    "output_dir":     str(Path(__file__).parent / "output" / "passes"),
    "smtp_host":      "smtp.gmail.com",
    "smtp_port":      "587",
    "sender_email":   "", #user must fill in their Gmail address
    "sender_password":"", #user must fill in their Gmail App Password
    "sender_name":    "Freshers' Party 2026 Committee",
    "dry_run":        False,
}

# ═══════════════════════════════════════════════════════════════════════════
# COLOUR THEME
# ═══════════════════════════════════════════════════════════════════════════
BG       = "#0a0a1e"
BG2      = "#12123a"
BG3      = "#1a1a50"
ACCENT1  = "#dc28b4"   # neon pink
ACCENT2  = "#00c8ff"   # electric cyan
GOLD     = "#ffd700"
GREEN    = "#39ff14"
WHITE    = "#e8e8f8"
GRAY     = "#808099"
RED      = "#ff4060"
FG_ENTRY = "#d0d0f0"
ENTRY_BG = "#0e0e30"

FONT_TITLE  = ("Arial", 16, "bold")
FONT_LABEL  = ("Arial", 10, "bold")
FONT_NORMAL = ("Arial", 10)
FONT_SMALL  = ("Arial",  9)
FONT_MONO   = ("Courier New", 9)
FONT_LOG    = ("Courier New", 9)


# ═══════════════════════════════════════════════════════════════════════════
# BATCH PROGRESS & COMPLETION POPUP DIALOG
# ═══════════════════════════════════════════════════════════════════════════
class BatchProgressDialog(tk.Toplevel):
    """
    Live modal dialog that displays:
      1. While sending: real-time counter, current attendee, progress bar & stats.
      2. When finished: completion status, total count sent, and a comprehensive
         list of all attendees who were NOT sent emails (with Name, Email, Reason).
    """

    def __init__(self, parent, total_count: int, dry_run: bool):
        super().__init__(parent)
        self.title("Pass Dispatch Status - Freshers' Party 2026")
        self.geometry("740x580")
        self.minsize(700, 520)
        self.configure(bg=BG)
        self.transient(parent)
        self.grab_set()

        # Center on parent window
        self.update_idletasks()
        try:
            pw = parent.winfo_width()
            ph = parent.winfo_height()
            px = parent.winfo_rootx()
            py = parent.winfo_rooty()
            w, h = 740, 580
            x = max(0, px + (pw - w) // 2)
            y = max(0, py + (ph - h) // 2)
            self.geometry(f"{w}x{h}+{x}+{y}")
        except Exception:
            pass

        self.total = max(1, total_count)
        self.dry_run = dry_run
        self.is_done = False
        self.unsent_items = []
        self.output_folder = ""

        self._build_ui()

    def _build_ui(self):
        # ── Header ──────────────────────────────────────────────────────────
        hdr = tk.Frame(self, bg=BG2, height=64)
        hdr.pack(fill="x", padx=0, pady=0)
        hdr.pack_propagate(False)

        self._lbl_icon = tk.Label(hdr, text="🚀", font=("Arial", 22), bg=BG2, fg=GOLD)
        self._lbl_icon.pack(side="left", padx=(16, 8), pady=10)

        title_frame = tk.Frame(hdr, bg=BG2)
        title_frame.pack(side="left", fill="y", pady=10)

        mode_str = "DRY RUN (No Emails Sent)" if self.dry_run else "LIVE DISPATCH (Sending Emails)"
        mode_color = GOLD if self.dry_run else GREEN

        self._lbl_title = tk.Label(title_frame, text="Dispatching Passes & Emails...",
                                   font=FONT_TITLE, bg=BG2, fg=ACCENT1)
        self._lbl_title.pack(anchor="w")

        self._lbl_subtitle = tk.Label(title_frame, text=f"Total: {self.total} attendees  |  Mode: {mode_str}",
                                      font=FONT_SMALL, bg=BG2, fg=mode_color)
        self._lbl_subtitle.pack(anchor="w")

        # ── Progress Section ────────────────────────────────────────────────
        prog_card = tk.Frame(self, bg=BG2, bd=1, relief="solid")
        prog_card.pack(fill="x", padx=14, pady=10)

        self._lbl_current = tk.Label(
            prog_card,
            text=f"Starting dispatch for {self.total} attendees...",
            font=FONT_NORMAL, bg=BG2, fg=WHITE, anchor="w",
        )
        self._lbl_current.pack(fill="x", padx=12, pady=(10, 4))

        self._progress = ttk.Progressbar(prog_card, mode="determinate", length=650)
        self._progress.pack(fill="x", padx=12, pady=4)

        self._lbl_pct = tk.Label(
            prog_card,
            text=f"0 / {self.total} (0%)",
            font=FONT_LABEL, bg=BG2, fg=ACCENT2, anchor="e",
        )
        self._lbl_pct.pack(fill="x", padx=12, pady=(2, 8))

        # ── Stats Counter Grid ──────────────────────────────────────────────
        stats_frame = tk.Frame(self, bg=BG)
        stats_frame.pack(fill="x", padx=14, pady=(0, 10))
        for i in range(4):
            stats_frame.columnconfigure(i, weight=1)

        self._stat_boxes = {}
        cards = [
            ("ok",   "✅ Sent / Ready", GREEN, "0"),
            ("skip", "⏭️ Already Exists", GOLD,  "0"),
            ("warn", "⚠️ Missing Data",   GRAY,  "0"),
            ("fail", "❌ Failed",         RED,   "0"),
        ]
        for col_idx, (key, title, col, init_val) in enumerate(cards):
            card = tk.Frame(stats_frame, bg=BG2, bd=1, relief="solid", padx=8, pady=6)
            card.grid(row=0, column=col_idx, padx=4, sticky="nsew")

            tk.Label(card, text=title, font=FONT_SMALL, bg=BG2, fg=GRAY).pack(anchor="center")
            v = tk.StringVar(value=init_val)
            self._stat_boxes[key] = v
            tk.Label(card, textvariable=v, font=("Arial", 16, "bold"), bg=BG2, fg=col).pack(anchor="center")

        # ── Details / Unsent Report Container ───────────────────────────────
        self._report_frame = tk.Frame(self, bg=BG2, bd=1, relief="solid")
        self._report_frame.pack(fill="both", expand=True, padx=14, pady=(0, 10))

        self._lbl_report_title = tk.Label(
            self._report_frame,
            text="Live Activity Feed",
            font=FONT_LABEL, bg=BG2, fg=ACCENT2, anchor="w",
        )
        self._lbl_report_title.pack(fill="x", padx=12, pady=(8, 4))

        # Text area for live ticker or table
        self._report_text = scrolledtext.ScrolledText(
            self._report_frame, height=9,
            bg="#05050f", fg=WHITE, font=FONT_MONO,
            insertbackground=ACCENT2, relief="flat", wrap="word",
        )
        self._report_text.pack(fill="both", expand=True, padx=12, pady=(0, 8))
        self._report_text.tag_config("ok",   foreground=GREEN)
        self._report_text.tag_config("warn", foreground=GOLD)
        self._report_text.tag_config("fail", foreground=RED)
        self._report_text.tag_config("info", foreground=ACCENT2)
        self._report_text.tag_config("bold", font=("Courier New", 9, "bold"))

        # ── Bottom Action Bar ───────────────────────────────────────────────
        self._btn_bar = tk.Frame(self, bg=BG)
        self._btn_bar.pack(fill="x", padx=14, pady=(0, 12))

        self._btn_copy = tk.Button(
            self._btn_bar, text="📋 Copy Unsent List",
            command=self._copy_unsent,
            bg=BG3, fg=ACCENT2, font=FONT_LABEL,
            bd=0, padx=14, pady=8,
            activebackground=ACCENT1, activeforeground=BG,
            cursor="hand2", state="disabled",
        )
        self._btn_copy.pack(side="left", padx=(0, 8))

        self._btn_open_folder = tk.Button(
            self._btn_bar, text="📂 Open Passes Folder",
            command=self._open_passes_folder,
            bg=BG3, fg=WHITE, font=FONT_LABEL,
            bd=0, padx=14, pady=8,
            activebackground=BG2, cursor="hand2",
        )
        self._btn_open_folder.pack(side="left")

        self._btn_close = tk.Button(
            self._btn_bar, text="Processing...",
            command=self._on_close_clicked,
            bg=BG3, fg=GRAY, font=FONT_LABEL,
            bd=0, padx=20, pady=8,
            activebackground=ACCENT1, activeforeground=BG,
            cursor="hand2", state="disabled",
        )
        self._btn_close.pack(side="right")

    # ── Real-time Update Method ─────────────────────────────────────────────
    def update_progress(self, current: int, name: str, email: str,
                        ok: int, skip: int, warn: int, fail: int, msg: str, tag: str = "info"):
        pct = int((current / self.total) * 100)
        self._progress.configure(value=pct)
        self._lbl_pct.configure(text=f"{current} / {self.total} ({pct}%)")

        if email:
            self._lbl_current.configure(text=f"Processing [{current}/{self.total}]: {name} <{email}>")
        else:
            self._lbl_current.configure(text=f"Processing [{current}/{self.total}]: {name}")

        self._stat_boxes["ok"].set(str(ok))
        self._stat_boxes["skip"].set(str(skip))
        self._stat_boxes["warn"].set(str(warn))
        self._stat_boxes["fail"].set(str(fail))

        # Append to live ticker
        self._report_text.insert("end", f"[{current}/{self.total}] {msg}\n", tag)
        self._report_text.see("end")

    # ── Final Completion Method ─────────────────────────────────────────────
    def finish(self, ok: int, skip: int, warn: int, fail: int,
               unsent_list: list[dict], output_dir: str):
        self.is_done = True
        self.unsent_items = unsent_list
        self.output_folder = output_dir

        self._progress.configure(value=100)
        self._lbl_pct.configure(text=f"{self.total} / {self.total} (100%)")
        self._stat_boxes["ok"].set(str(ok))
        self._stat_boxes["skip"].set(str(skip))
        self._stat_boxes["warn"].set(str(warn))
        self._stat_boxes["fail"].set(str(fail))

        self._lbl_icon.configure(text="🎉")
        self._lbl_title.configure(text="Dispatch Completed!", fg=GREEN)
        self._lbl_subtitle.configure(
            text=f"Processed {self.total} Attendees | Sent: {ok} | Not Sent: {len(unsent_list)}",
            fg=WHITE,
        )

        # Clear text area and replace with clean completion report
        self._report_text.delete("1.0", "end")

        if not unsent_list:
            self._lbl_report_title.configure(text="✨ All Emails Sent Successfully!", fg=GREEN)
            self._lbl_current.configure(text=f"Done! 100% of passes generated and sent ({ok}/{self.total}).")
            self._report_text.insert("end", "=" * 70 + "\n", "bold")
            self._report_text.insert("end", f"  🌟 PERFECT DISPATCH: All {ok} attendees received their passes!\n", "ok")
            self._report_text.insert("end", "  ✓ 0 Missing details\n", "ok")
            self._report_text.insert("end", "  ✓ 0 Email transmission failures\n", "ok")
            self._report_text.insert("end", f"  ✓ Passes saved to: {output_dir}\n", "info")
            self._report_text.insert("end", "=" * 70 + "\n", "bold")
        else:
            self._lbl_report_title.configure(
                text=f"⚠️ Attendees NOT Sent Passes ({len(unsent_list)} items)",
                fg=GOLD,
            )
            self._lbl_current.configure(
                text=f"Done: {ok} sent successfully, {len(unsent_list)} not sent.",
            )

            self._report_text.insert("end", "=" * 76 + "\n", "bold")
            self._report_text.insert("end", f"  SUMMARY: {ok} Sent  |  {len(unsent_list)} Not Sent / Skipped\n", "bold")
            self._report_text.insert("end", "=" * 76 + "\n\n", "bold")
            self._report_text.insert("end", f"{'#':<4} {'NAME':<24} {'EMAIL':<26} {'REASON / STATUS'}\n", "info")
            self._report_text.insert("end", "-" * 76 + "\n")

            for i, item in enumerate(unsent_list, 1):
                name = item.get("name", "Unknown")[:22]
                email = item.get("email", "(Missing)")[:24]
                reason = item.get("reason", "Unknown issue")
                cat = item.get("category", "warn")
                self._report_text.insert("end", f"{i:<4} {name:<24} {email:<26} {reason}\n", cat)

            self._btn_copy.configure(state="normal")

        # Enable close button
        self._btn_close.configure(
            state="normal", text="✓ Done / Close",
            bg=ACCENT1, fg=BG, font=("Arial", 10, "bold"),
        )

    def _copy_unsent(self):
        if not self.unsent_items:
            messagebox.showinfo("Copy List", "No unsent attendees to copy.")
            return

        lines = ["=== Unsent Attendees Report - Freshers' Party 2026 ==="]
        for i, item in enumerate(self.unsent_items, 1):
            name = item.get("name", "Unknown")
            email = item.get("email", "N/A")
            reason = item.get("reason", "N/A")
            lines.append(f"{i}. Name: {name} | Email: {email} | Reason: {reason}")

        text_to_copy = "\n".join(lines)
        self.clipboard_clear()
        self.clipboard_append(text_to_copy)
        messagebox.showinfo("Copied!", f"Copied {len(self.unsent_items)} unsent attendee records to clipboard.")

    def _open_passes_folder(self):
        folder = self.output_folder or DEFAULT["output_dir"]
        Path(folder).mkdir(parents=True, exist_ok=True)
        os.startfile(folder)

    def _on_close_clicked(self):
        self.destroy()


# ═══════════════════════════════════════════════════════════════════════════
# MAIN APPLICATION
# ═══════════════════════════════════════════════════════════════════════════
class PassGenApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Freshers' Party 2026 - Pass Generator & Emailer")
        self.geometry("1200x820")
        self.minsize(1050, 720)
        self.configure(bg=BG)

        # State variables
        self._preview_photo = None   # hold reference to prevent GC
        self._last_png = None        # last generated pass PNG path
        self._excel_path = tk.StringVar(value="")
        self._dry_run    = tk.BooleanVar(value=DEFAULT["dry_run"])

        # Config StringVars
        self._cfg = {k: tk.StringVar(value=str(v)) for k, v in DEFAULT.items()}

        self._style_ttk()
        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ── ttk style ──────────────────────────────────────────────────────────
    def _style_ttk(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("TNotebook",        background=BG,  borderwidth=0)
        s.configure("TNotebook.Tab",    background=BG2, foreground=WHITE,
                    padding=[14, 6], font=FONT_LABEL)
        s.map("TNotebook.Tab",
              background=[("selected", BG3)],
              foreground=[("selected", ACCENT2)])
        s.configure("TFrame",           background=BG)
        s.configure("TLabelframe",      background=BG2, foreground=ACCENT2,
                    bordercolor=ACCENT1, relief="solid")
        s.configure("TLabelframe.Label",background=BG2, foreground=ACCENT2,
                    font=FONT_LABEL)
        s.configure("Horizontal.TProgressbar",
                    troughcolor=BG3, background=ACCENT1,
                    bordercolor=BG, lightcolor=ACCENT1, darkcolor=ACCENT1)
        s.configure("TScrollbar", background=BG3, troughcolor=BG2,
                    arrowcolor=ACCENT2)

    # ── Main layout ─────────────────────────────────────────────────────────
    def _build_ui(self):
        # Title bar
        self._build_title_bar()

        # Main area: left config | centre tabs | right preview
        main = tk.Frame(self, bg=BG)
        main.pack(fill="both", expand=True, padx=10, pady=(0, 6))
        main.columnconfigure(1, weight=1)
        main.rowconfigure(0, weight=1)

        # Left sidebar
        self._build_config_sidebar(main)

        # Centre notebook
        centre = tk.Frame(main, bg=BG)
        centre.grid(row=0, column=1, sticky="nsew", padx=(8, 8))
        centre.rowconfigure(0, weight=1)
        centre.columnconfigure(0, weight=1)
        self._build_notebook(centre)

        # Right preview panel
        self._build_preview_panel(main)

        # Bottom log console
        self._build_log_console()

    # ── Title bar ────────────────────────────────────────────────────────────
    def _build_title_bar(self):
        bar = tk.Frame(self, bg=BG2, height=56)
        bar.pack(fill="x", padx=0, pady=0)
        bar.pack_propagate(False)

        tk.Label(bar, text="🎉", font=("Arial", 22), bg=BG2, fg=GOLD).pack(side="left", padx=(14, 4), pady=8)
        tk.Label(bar, text="FRESHERS' PARTY 2026", font=("Arial", 17, "bold"),
                 bg=BG2, fg=ACCENT1).pack(side="left", pady=8)
        tk.Label(bar, text="  —  Pass Generator & Email Distributor",
                 font=("Arial", 12), bg=BG2, fg=ACCENT2).pack(side="left", pady=8)

        # Dry run toggle on right
        dry_frame = tk.Frame(bar, bg=BG2)
        dry_frame.pack(side="right", padx=16)
        tk.Label(dry_frame, text="DRY RUN:", font=FONT_LABEL, bg=BG2, fg=GRAY).pack(side="left")
        tk.Checkbutton(dry_frame, variable=self._dry_run, bg=BG2, fg=ACCENT2,
                       activebackground=BG2, activeforeground=GOLD,
                       selectcolor=BG3, font=FONT_LABEL,
                       text="(no emails sent)").pack(side="left")

    # ── Config sidebar ───────────────────────────────────────────────────────
    def _build_config_sidebar(self, parent):
        sidebar = tk.Frame(parent, bg=BG2, width=270)
        sidebar.grid(row=0, column=0, sticky="ns", pady=4)
        sidebar.pack_propagate(False)

        # SMTP section
        self._section_header(sidebar, "SMTP CONFIG")
        self._cfg_field(sidebar, "Host:",         "smtp_host")
        self._cfg_field(sidebar, "Port:",         "smtp_port")
        self._cfg_field(sidebar, "Your Email:",   "sender_email")
        self._cfg_field(sidebar, "App Password:", "sender_password", show="*")
        self._cfg_field(sidebar, "Sender Name:",  "sender_name")

        tk.Frame(sidebar, bg=ACCENT1, height=2).pack(fill="x", padx=12, pady=8)

        # Event section
        self._section_header(sidebar, "EVENT INFO")
        self._cfg_field(sidebar, "Event Name:",  "event_name")
        self._cfg_field(sidebar, "Subtitle:",    "event_subtitle")
        self._cfg_field(sidebar, "Date:",        "event_date")
        self._cfg_field(sidebar, "Time:",        "event_time")
        self._cfg_field(sidebar, "Venue:",       "event_venue")
        self._cfg_field(sidebar, "Dress Code:",  "dress_code")
        self._cfg_field(sidebar, "Gates Open:",  "gates_open")

        tk.Frame(sidebar, bg=ACCENT2, height=2).pack(fill="x", padx=12, pady=8)

        # Banner image
        self._section_header(sidebar, "BANNER IMAGE")
        bf = tk.Frame(sidebar, bg=BG2)
        bf.pack(fill="x", padx=12, pady=2)
        e = tk.Entry(bf, textvariable=self._cfg["banner_path"],
                     bg=ENTRY_BG, fg=FG_ENTRY, font=FONT_SMALL,
                     insertbackground=ACCENT2, width=22, bd=0)
        e.pack(side="left", fill="x", expand=True)
        tk.Button(bf, text="...", command=self._browse_banner,
                  bg=BG3, fg=ACCENT2, bd=0, padx=4,
                  activebackground=ACCENT1, activeforeground=BG,
                  font=FONT_SMALL).pack(side="right")

    def _section_header(self, parent, text):
        tk.Label(parent, text=text, font=FONT_LABEL, bg=BG2, fg=ACCENT2,
                 pady=6).pack(fill="x", padx=12)

    def _cfg_field(self, parent, label, key, show=None):
        f = tk.Frame(parent, bg=BG2)
        f.pack(fill="x", padx=12, pady=1)
        tk.Label(f, text=label, font=FONT_SMALL, bg=BG2, fg=GRAY,
                 width=13, anchor="w").pack(side="left")
        e = tk.Entry(f, textvariable=self._cfg[key], bg=ENTRY_BG, fg=FG_ENTRY,
                     font=FONT_SMALL, insertbackground=ACCENT2, bd=0,
                     show=show or "", width=18)
        e.pack(side="left", fill="x", expand=True)

    # ── Notebook ─────────────────────────────────────────────────────────────
    def _build_notebook(self, parent):
        nb = ttk.Notebook(parent)
        nb.pack(fill="both", expand=True)

        # Tab 1 — Excel Import
        tab_excel = tk.Frame(nb, bg=BG)
        nb.add(tab_excel, text="  Excel Import  ")
        self._build_excel_tab(tab_excel)

        # Tab 2 — Manual Entry
        tab_manual = tk.Frame(nb, bg=BG)
        nb.add(tab_manual, text="  Manual Entry  ")
        self._build_manual_tab(tab_manual)

    # ── Excel Import tab ─────────────────────────────────────────────────────
    def _build_excel_tab(self, parent):
        parent.columnconfigure(0, weight=1)

        # File picker
        fp = ttk.LabelFrame(parent, text="Google Forms Excel Export (.xlsx)", padding=10)
        fp.pack(fill="x", padx=12, pady=(12, 6))
        fp.columnconfigure(1, weight=1)

        tk.Label(fp, text="File:", font=FONT_LABEL, bg=BG2, fg=GRAY).grid(row=0, column=0, sticky="w")
        e = tk.Entry(fp, textvariable=self._excel_path, bg=ENTRY_BG, fg=FG_ENTRY,
                     font=FONT_NORMAL, insertbackground=ACCENT2, bd=0)
        e.grid(row=0, column=1, sticky="ew", padx=6)
        tk.Button(fp, text="Browse...", command=self._browse_excel,
                  bg=BG3, fg=ACCENT2, bd=0, padx=10, pady=4,
                  activebackground=ACCENT1, activeforeground=BG,
                  font=FONT_LABEL).grid(row=0, column=2, padx=(6, 0))

        # Status label for file info
        self._lbl_excel_info = tk.Label(
            fp, text="Select an Excel (.xlsx) file exported from Google Forms.",
            font=FONT_SMALL, bg=BG2, fg=ACCENT2, anchor="w",
        )
        self._lbl_excel_info.grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))

        # Column mapping info
        info = ttk.LabelFrame(parent, text="Expected Google Form Columns", padding=8)
        info.pack(fill="x", padx=12, pady=6)
        cols_text = ("Full Name   |   Branch   |   Year   |   Phone Number   |"
                     "   Transaction ID   |   Email Address   |   UTR Number")
        tk.Label(info, text=cols_text, font=FONT_SMALL, bg=BG2,
                 fg=GRAY, wraplength=500, justify="left").pack(anchor="w")
        tk.Label(info, text="* Column names are matched automatically (case-insensitive)",
                 font=FONT_SMALL, bg=BG2, fg=ACCENT2).pack(anchor="w", pady=(2, 0))

        # Progress
        prog_frame = ttk.LabelFrame(parent, text="Progress", padding=10)
        prog_frame.pack(fill="x", padx=12, pady=6)
        prog_frame.columnconfigure(0, weight=1)

        self._progress_label = tk.Label(prog_frame, text="Ready.", font=FONT_NORMAL,
                                        bg=BG2, fg=WHITE)
        self._progress_label.grid(row=0, column=0, sticky="w")
        self._progress = ttk.Progressbar(prog_frame, mode="determinate", length=400)
        self._progress.grid(row=1, column=0, sticky="ew", pady=4)

        # Stats row
        stats = tk.Frame(prog_frame, bg=BG2)
        stats.grid(row=2, column=0, sticky="ew")
        self._stat_vars = {}
        for label, color, key in [
            ("Processed:", GREEN, "ok"),
            ("Skipped:",   GOLD,  "skip"),
            ("Missing:",   GRAY,  "warn"),
            ("Failed:",    RED,   "fail"),
        ]:
            f = tk.Frame(stats, bg=BG2)
            f.pack(side="left", padx=12)
            tk.Label(f, text=label, font=FONT_SMALL, bg=BG2, fg=GRAY).pack(side="left")
            v = tk.StringVar(value="0")
            self._stat_vars[key] = v
            tk.Label(f, textvariable=v, font=("Arial", 11, "bold"),
                     bg=BG2, fg=color, width=4).pack(side="left")

        # Buttons
        btn_row = tk.Frame(parent, bg=BG)
        btn_row.pack(fill="x", padx=12, pady=10)
        self._btn_process = tk.Button(
            btn_row, text="🚀 Generate & Send Passes",
            command=self._run_excel_import,
            bg=ACCENT1, fg=BG, font=("Arial", 12, "bold"),
            bd=0, padx=18, pady=10,
            activebackground=ACCENT2, activeforeground=BG,
            cursor="hand2",
        )
        self._btn_process.pack(side="left", padx=(0, 10))

        tk.Button(
            btn_row, text="Clear Log",
            command=self._clear_log,
            bg=BG3, fg=GRAY, font=FONT_LABEL,
            bd=0, padx=12, pady=10,
            activebackground=BG2,
        ).pack(side="left")

    # ── Manual Entry tab ─────────────────────────────────────────────────────
    def _build_manual_tab(self, parent):
        canvas = tk.Canvas(parent, bg=BG, bd=0, highlightthickness=0)
        sb = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        inner = tk.Frame(canvas, bg=BG)
        inner_id = canvas.create_window((0, 0), window=inner, anchor="nw")

        def _resize(e):
            canvas.itemconfigure(inner_id, width=e.width)
        canvas.bind("<Configure>", _resize)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        # ── Form fields ──────────────────────────────────────────────────────
        form = ttk.LabelFrame(inner, text="Attendee Details (Google Form Fields)", padding=14)
        form.pack(fill="x", padx=16, pady=(12, 6))
        form.columnconfigure(1, weight=1)
        form.columnconfigure(3, weight=1)

        self._manual_vars = {}
        fields = [
            ("Full Name",       "full_name",       0, 0),
            ("Branch",          "branch",           1, 0),
            ("Year",            "year",             2, 0),
            ("Phone Number",    "phone",            3, 0),
            ("Transaction ID",  "transaction_id",   0, 2),
            ("Email Address",   "email_address",    1, 2),
            ("UTR Number",      "utr_number",       2, 2),
        ]

        for label, key, row, col_offset in fields:
            v = tk.StringVar()
            self._manual_vars[key] = v
            tk.Label(form, text=label + ":", font=FONT_LABEL,
                     bg=BG2, fg=ACCENT2).grid(row=row, column=col_offset,
                                               sticky="w", pady=4, padx=(0, 8))
            e = tk.Entry(form, textvariable=v, bg=ENTRY_BG, fg=FG_ENTRY,
                         font=FONT_NORMAL, insertbackground=ACCENT2,
                         bd=0, relief="flat", highlightthickness=1,
                         highlightcolor=ACCENT1, highlightbackground=BG3)
            e.grid(row=row, column=col_offset + 1, sticky="ew", pady=4)

        # ── Action buttons ───────────────────────────────────────────────────
        btn_frame = tk.Frame(inner, bg=BG)
        btn_frame.pack(fill="x", padx=16, pady=8)

        tk.Button(
            btn_frame, text="Preview Pass",
            command=self._manual_preview,
            bg=BG3, fg=ACCENT2, font=("Arial", 11, "bold"),
            bd=0, padx=14, pady=9,
            activebackground=ACCENT2, activeforeground=BG,
            cursor="hand2",
        ).pack(side="left", padx=(0, 10))

        tk.Button(
            btn_frame, text="Generate & Send Email",
            command=self._manual_send,
            bg=ACCENT1, fg=BG, font=("Arial", 12, "bold"),
            bd=0, padx=18, pady=9,
            activebackground=ACCENT2, activeforeground=BG,
            cursor="hand2",
        ).pack(side="left", padx=(0, 10))

        tk.Button(
            btn_frame, text="Clear Form",
            command=self._manual_clear,
            bg=BG3, fg=GRAY, font=FONT_LABEL,
            bd=0, padx=12, pady=9,
        ).pack(side="left")

    # ── Pass Preview panel ────────────────────────────────────────────────────
    def _build_preview_panel(self, parent):
        panel = tk.Frame(parent, bg=BG2, width=300)
        panel.grid(row=0, column=2, sticky="ns", pady=4, padx=(0, 4))
        panel.pack_propagate(False)

        tk.Label(panel, text="PASS PREVIEW", font=FONT_LABEL,
                 bg=BG2, fg=ACCENT2, pady=8).pack()

        self._preview_label = tk.Label(panel, bg=BG2,
                                       text="Generate a pass\nto see preview",
                                       fg=GRAY, font=FONT_NORMAL,
                                       justify="center")
        self._preview_label.pack(expand=True)

        # Open folder button
        tk.Button(panel, text="Open Output Folder",
                  command=self._open_output,
                  bg=BG3, fg=ACCENT2, font=FONT_SMALL,
                  bd=0, padx=8, pady=6,
                  activebackground=ACCENT1, activeforeground=BG,
                  cursor="hand2").pack(side="bottom", pady=10, padx=10, fill="x")

    # ── Log console ───────────────────────────────────────────────────────────
    def _build_log_console(self):
        log_frame = ttk.LabelFrame(self, text="Activity Log", padding=(6, 4))
        log_frame.pack(fill="x", padx=10, pady=(0, 8), side="bottom")

        self._log = scrolledtext.ScrolledText(
            log_frame, height=7,
            bg="#05050f", fg=WHITE, font=FONT_LOG,
            insertbackground=ACCENT2,
            selectbackground=ACCENT1,
            relief="flat", wrap="word",
        )
        self._log.pack(fill="both", expand=True)
        self._log.tag_config("ok",   foreground=GREEN)
        self._log.tag_config("warn", foreground=GOLD)
        self._log.tag_config("fail", foreground=RED)
        self._log.tag_config("info", foreground=ACCENT2)
        self._log.tag_config("head", foreground=ACCENT1)

        self._log_msg("head", "=== Freshers' Party 2026 - Pass Generator ready ===")

    # ── Logging ──────────────────────────────────────────────────────────────
    def _log_msg(self, tag: str, msg: str):
        from datetime import datetime
        ts = datetime.now().strftime("%H:%M:%S")
        self._log.configure(state="normal")
        self._log.insert("end", f"[{ts}]  {msg}\n", tag)
        self._log.see("end")
        self._log.configure(state="disabled")

    def _clear_log(self):
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

    # ── Preview updater ──────────────────────────────────────────────────────
    def _update_preview(self, png_path: Path):
        try:
            img = Image.open(str(png_path))
            # Scale to fit preview panel (approx 260x440)
            max_w, max_h = 260, 440
            ratio = min(max_w / img.width, max_h / img.height)
            new_size = (int(img.width * ratio), int(img.height * ratio))
            img = img.resize(new_size, Image.LANCZOS)
            photo = ImageTk.PhotoImage(img)
            self._preview_photo = photo   # prevent GC
            self._preview_label.configure(image=photo, text="")
            self._last_png = png_path
        except Exception as e:
            self._log_msg("warn", f"Preview error: {e}")

    # ── Config helpers ────────────────────────────────────────────────────────
    def _get_cfg(self, key: str) -> str:
        return self._cfg[key].get().strip()

    def _event_kwargs(self) -> dict:
        return {
            "event_name":     self._get_cfg("event_name"),
            "event_subtitle": self._get_cfg("event_subtitle"),
            "event_date":     self._get_cfg("event_date"),
            "event_time":     self._get_cfg("event_time"),
            "event_venue":    self._get_cfg("event_venue"),
            "banner_path":    self._get_cfg("banner_path"),
        }

    # ── Browse buttons ────────────────────────────────────────────────────────
    def _browse_excel(self):
        path = filedialog.askopenfilename(
            title="Select Google Forms Excel Export",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")],
        )
        if path:
            self._excel_path.set(path)
            try:
                df = pd.read_excel(path)
                count = len(df)
                self._lbl_excel_info.configure(
                    text=f"📁 Loaded: {Path(path).name} ({count} attendee rows found)",
                    fg=GREEN,
                )
                self._log_msg("info", f"Selected Excel file: {path} ({count} records)")
            except Exception as ex:
                self._lbl_excel_info.configure(
                    text=f"📁 Selected: {Path(path).name} (Could not parse row count: {ex})",
                    fg=GOLD,
                )

    def _browse_banner(self):
        path = filedialog.askopenfilename(
            title="Select Banner Image",
            filetypes=[("Image files", "*.jpg *.jpeg *.png *.bmp"), ("All files", "*.*")],
        )
        if path:
            self._cfg["banner_path"].set(path)

    def _open_output(self):
        folder = self._get_cfg("output_dir")
        Path(folder).mkdir(parents=True, exist_ok=True)
        os.startfile(folder)

    # ── Manual tab actions ────────────────────────────────────────────────────
    def _get_manual_data(self) -> dict | None:
        data = {k: v.get().strip() for k, v in self._manual_vars.items()}
        if not data.get("full_name"):
            messagebox.showwarning("Missing Field", "Full Name is required.")
            return None
        if not data.get("email_address"):
            messagebox.showwarning("Missing Field", "Email Address is required.")
            return None
        if not data.get("utr_number") and not data.get("transaction_id"):
            messagebox.showwarning("Missing Field", "Either UTR Number or Transaction ID is required.")
            return None
        return data

    def _manual_preview(self):
        data = self._get_manual_data()
        if not data:
            return
        self._log_msg("info", f"Generating preview for {data['full_name']}...")
        def _gen():
            try:
                result = generate_pass(
                    full_name=data["full_name"],
                    branch=data.get("branch", ""),
                    year=data.get("year", ""),
                    phone=data.get("phone", ""),
                    transaction_id=data.get("transaction_id", ""),
                    email=data.get("email_address", ""),
                    utr_number=data.get("utr_number", ""),
                    output_dir=self._get_cfg("output_dir"),
                    **self._event_kwargs(),
                )
                self.after(0, lambda: self._update_preview(result["png"]))
                self.after(0, lambda: self._log_msg("ok",
                    f"[OK] Pass preview ready: {result['png'].name}"))
            except Exception as e:
                self.after(0, lambda: self._log_msg("fail", f"[FAIL] Preview error: {e}"))
        threading.Thread(target=_gen, daemon=True).start()

    def _manual_send(self):
        data = self._get_manual_data()
        if not data:
            return
        dry = self._dry_run.get()
        if not dry:
            pw = self._get_cfg("sender_password")
            if not pw:
                messagebox.showerror("SMTP Config", "App Password is required to send emails.\nEnable Dry Run or add credentials.")
                return
        self._log_msg("info", f"Processing: {data['full_name']} <{data['email_address']}>")

        def _work():
            try:
                result = generate_pass(
                    full_name=data["full_name"],
                    branch=data.get("branch", ""),
                    year=data.get("year", ""),
                    phone=data.get("phone", ""),
                    transaction_id=data.get("transaction_id", ""),
                    email=data.get("email_address", ""),
                    utr_number=data.get("utr_number", ""),
                    output_dir=self._get_cfg("output_dir"),
                    **self._event_kwargs(),
                )
                self.after(0, lambda: self._update_preview(result["png"]))
                self.after(0, lambda: self._log_msg("ok",
                    f"[PASS] Generated: {result['png'].name}"))

                # Send email
                send_pass_email(
                    smtp_host=self._get_cfg("smtp_host"),
                    smtp_port=int(self._get_cfg("smtp_port")),
                    sender_email=self._get_cfg("sender_email"),
                    sender_password=self._get_cfg("sender_password"),
                    sender_name=self._get_cfg("sender_name"),
                    recipient_email=data["email_address"],
                    recipient_name=data["full_name"],
                    enrollment_number=data.get("transaction_id", "N/A"),
                    utr_number=data.get("utr_number", "N/A"),
                    serial=result["serial"],
                    event_name=self._get_cfg("event_name"),
                    event_date=self._get_cfg("event_date"),
                    event_venue=self._get_cfg("event_venue"),
                    dress_code=self._get_cfg("dress_code"),
                    gates_open=self._get_cfg("gates_open"),
                    pass_png_path=result["png"],
                    pass_pdf_path=result["pdf"],
                    dry_run=dry,
                )
                tag = "ok"
                if dry:
                    msg = f"[DRY RUN] Pass ready (not sent): {data['full_name']}"
                else:
                    msg = f"[SENT] Email delivered to {data['full_name']} <{data['email_address']}>"
                self.after(0, lambda: self._log_msg(tag, msg))
                messagebox.showinfo("Success", f"Pass for {data['full_name']} processed successfully!\n{msg}")
            except Exception as e:
                self.after(0, lambda: self._log_msg("fail", f"[FAIL] {e}"))
                messagebox.showerror("Error", f"Could not process pass for {data['full_name']}:\n{e}")
        threading.Thread(target=_work, daemon=True).start()

    def _manual_clear(self):
        for v in self._manual_vars.values():
            v.set("")

    # ── Excel Import ─────────────────────────────────────────────────────────
    def _run_excel_import(self):
        path = self._excel_path.get().strip()
        if not path or not Path(path).exists():
            messagebox.showerror("File Not Found",
                                 "Please browse and select a valid Excel file first.")
            return
        dry = self._dry_run.get()
        if not dry:
            pw = self._get_cfg("sender_password")
            if not pw:
                messagebox.showerror("SMTP Config",
                                     "App Password is required.\nEnable Dry Run for testing or enter credentials.")
                return

        self._btn_process.configure(state="disabled", text="Processing...")
        self._progress["value"] = 0
        for k in self._stat_vars:
            self._stat_vars[k].set("0")

        def _work():
            try:
                self._process_excel(path, dry)
            finally:
                self.after(0, lambda: self._btn_process.configure(
                    state="normal", text="🚀 Generate & Send Passes"))
        threading.Thread(target=_work, daemon=True).start()

    def _process_excel(self, excel_path: str, dry_run: bool):
        _COLUMN_MAP = {
            "full_name":       ["full name", "name", "student name", "attendee name"],
            "branch":          ["branch", "department", "dept"],
            "year":            ["year", "year of study"],
            "phone":           ["phone number", "phone", "mobile", "mobile number", "contact number"],
            "transaction_id":  ["transaction id", "transaction", "payment id", "txn id", "txn"],
            "email_address":   ["email address", "email", "e-mail", "e-mail address"],
            "utr_number":      ["utr number", "utr", "utr ref", "payment reference"],
        }

        try:
            df = pd.read_excel(excel_path, dtype=str)
        except Exception as e:
            self.after(0, lambda: messagebox.showerror("Read Error", f"Could not read Excel file:\n{e}"))
            return

        col_lower = {c.lower().strip(): c for c in df.columns}
        rename = {}
        for std, variants in _COLUMN_MAP.items():
            for v in variants:
                if v in col_lower:
                    rename[col_lower[v]] = std
                    break
        df = df.rename(columns=rename)

        def get(row, field):
            val = row.get(field, "")
            if pd.isna(val):
                return ""
            return str(val).strip()

        total = len(df)
        ok = skip = warn = fail = 0
        unsent_list: list[dict] = []

        # Create the progress popup modal on the GUI thread
        dialog_container = {}
        def _open_popup():
            dialog_container["popup"] = BatchProgressDialog(self, total, dry_run)
        self.after(0, _open_popup)

        # Wait a moment for popup creation
        import time
        time.sleep(0.3)

        self.after(0, lambda: self._log_msg("head",
            f"=== Excel import started: {total} rows ==="))

        output_dir = self._get_cfg("output_dir")

        for idx, row in df.iterrows():
            current_num = idx + 1
            full_name      = get(row, "full_name") or f"Row {current_num}"
            branch         = get(row, "branch")
            year           = get(row, "year")
            phone          = get(row, "phone")
            transaction_id = get(row, "transaction_id")
            email_address  = get(row, "email_address")
            utr_number     = get(row, "utr_number")

            # 1. Validate Email
            if not email_address:
                warn += 1
                reason = "No email address provided in sheet"
                unsent_list.append({
                    "name": full_name,
                    "email": "(Missing)",
                    "reason": reason,
                    "category": "warn",
                })
                self._sync_progress(dialog_container, current_num, full_name, "",
                                    ok, skip, warn, fail, f"[SKIPPED] Missing email for {full_name}", "warn")
                continue

            # 2. Validate UTR / Transaction ID
            if not utr_number and not transaction_id:
                warn += 1
                reason = "Missing UTR Number and Transaction ID"
                unsent_list.append({
                    "name": full_name,
                    "email": email_address,
                    "reason": reason,
                    "category": "warn",
                })
                self._sync_progress(dialog_container, current_num, full_name, email_address,
                                    ok, skip, warn, fail, f"[SKIPPED] Missing UTR/TxnID: {full_name}", "warn")
                continue

            # 3. Resume Check (Existing Pass)
            unique_key = utr_number or transaction_id
            safe_key = "".join(c if c.isalnum() or c in "-_" else "_" for c in unique_key)
            png_path = Path(output_dir) / f"pass_{safe_key}.png"
            if png_path.exists():
                skip += 1
                reason = "Pass file already generated previously (Skipped)"
                unsent_list.append({
                    "name": full_name,
                    "email": email_address,
                    "reason": reason,
                    "category": "warn",
                })
                self._sync_progress(dialog_container, current_num, full_name, email_address,
                                    ok, skip, warn, fail, f"[SKIP] Already exists: {full_name}", "warn")
                continue

            # 4. Generate Pass
            try:
                result = generate_pass(
                    full_name=full_name, branch=branch, year=year,
                    phone=phone, transaction_id=transaction_id,
                    email=email_address, utr_number=utr_number,
                    output_dir=output_dir,
                    **self._event_kwargs(),
                )
                self.after(0, lambda r=result: self._update_preview(r["png"]))
            except Exception as exc:
                fail += 1
                reason = f"Pass Generator Error: {exc}"
                unsent_list.append({
                    "name": full_name,
                    "email": email_address,
                    "reason": reason,
                    "category": "fail",
                })
                self._sync_progress(dialog_container, current_num, full_name, email_address,
                                    ok, skip, warn, fail, f"[FAIL] Pass gen error for {full_name}: {exc}", "fail")
                continue

            # 5. Send Email
            try:
                send_pass_email(
                    smtp_host=self._get_cfg("smtp_host"),
                    smtp_port=int(self._get_cfg("smtp_port")),
                    sender_email=self._get_cfg("sender_email"),
                    sender_password=self._get_cfg("sender_password"),
                    sender_name=self._get_cfg("sender_name"),
                    recipient_email=email_address,
                    recipient_name=full_name,
                    enrollment_number=transaction_id or "N/A",
                    utr_number=utr_number,
                    serial=result["serial"],
                    event_name=self._get_cfg("event_name"),
                    event_date=self._get_cfg("event_date"),
                    event_venue=self._get_cfg("event_venue"),
                    dress_code=self._get_cfg("dress_code"),
                    gates_open=self._get_cfg("gates_open"),
                    pass_png_path=result["png"],
                    pass_pdf_path=result["pdf"],
                    dry_run=dry_run,
                )
                ok += 1
                tag = "ok"
                status_str = "[DRY RUN] Pass Ready" if dry_run else "[SENT] Email delivered"
                self._sync_progress(dialog_container, current_num, full_name, email_address,
                                    ok, skip, warn, fail, f"{status_str}: {full_name} <{email_address}>", tag)
            except Exception as exc:
                fail += 1
                reason = f"Email SMTP Error: {exc}"
                unsent_list.append({
                    "name": full_name,
                    "email": email_address,
                    "reason": reason,
                    "category": "fail",
                })
                self._sync_progress(dialog_container, current_num, full_name, email_address,
                                    ok, skip, warn, fail, f"[FAIL] Email error for {full_name}: {exc}", "fail")

        # Finish batch
        mode = "DRY RUN" if dry_run else "LIVE"
        self.after(0, lambda: self._log_msg("head",
            f"=== Done [{mode}] | Processed:{ok} Skipped:{skip} Missing:{warn} Failed:{fail} ==="))
        self.after(0, lambda: self._progress_label.configure(
            text=f"Done! Processed:{ok}  Skipped:{skip}  Missing:{warn}  Failed:{fail}"))

        def _finish_popup():
            popup = dialog_container.get("popup")
            if popup and popup.winfo_exists():
                popup.finish(ok, skip, warn, fail, unsent_list, output_dir)
        self.after(0, _finish_popup)

    def _sync_progress(self, dialog_container: dict, current: int, name: str, email: str,
                       ok: int, skip: int, warn: int, fail: int, msg: str, tag: str):
        # Update main window widgets & log
        self._update_stats(ok, skip, warn, fail)
        pct = int((current / max(1, current)) * 100)
        self.after(0, lambda: self._log_msg(tag, msg))

        # Update popup dialog
        def _update_dlg():
            popup = dialog_container.get("popup")
            if popup and popup.winfo_exists():
                popup.update_progress(current, name, email, ok, skip, warn, fail, msg, tag)
        self.after(0, _update_dlg)

    def _update_stats(self, ok, skip, warn, fail):
        self.after(0, lambda: [
            self._stat_vars["ok"].set(str(ok)),
            self._stat_vars["skip"].set(str(skip)),
            self._stat_vars["warn"].set(str(warn)),
            self._stat_vars["fail"].set(str(fail)),
        ])

    def _on_close(self):
        self.destroy()


# ═══════════════════════════════════════════════════════════════════════════
# Entry point
# ═══════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = PassGenApp()
    app.mainloop()
