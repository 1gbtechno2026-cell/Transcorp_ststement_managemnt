"""Transcorp Statement Downloader: desktop app.

1. Upload an Excel/CSV of accounts (mobile_number, password, kit_number).
2. Pick the date range and an output folder.
3. Click Start: it logs in to every mobile number, downloads each statement and extracts the
   transactions into one Excel file (PDFs optional).
"""
from __future__ import annotations

import json
import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from datetime import date, datetime, timedelta
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from app import downloader

APP_NAME = "Transcorp Statement Downloader"
VERSION = "1.6"
SETTINGS = Path(os.environ.get("APPDATA", Path.home())) / "TranscorpStatement" / "settings.json"
DATE_FMT = "%d-%m-%Y"
PRESETS = ["This month", "Last month", "Last 3 months", "Last 6 months", "This financial year", "Custom"]
MODES = ["Statements", "Card balance"]


def inr(v: float) -> str:
    return f"₹ {v:,.2f}"

# ---- Brand palette (Transcorp purple) ----
PRIMARY = "#7B1FA2"
PRIMARY_HOVER = "#6A1B9A"
PRIMARY_DARK = "#4A148C"
PRIMARY_SOFT = "#F3E5F5"
BG = "#F5F3F8"
CARD = "#FFFFFF"
BORDER = "#E7E1EE"
TEXT = "#1F1A24"
MUTED = "#6E6578"
SUCCESS, SUCCESS_SOFT = "#1E7E34", "#E6F4EA"
WARN, WARN_SOFT = "#9A5B00", "#FFF4DE"
DANGER, DANGER_SOFT = "#C62828", "#FDECEA"
NEUTRAL_SOFT = "#EFECF3"

STATUS_STYLE = {  # status -> (text colour, badge colour)
    "Ready": (MUTED, NEUTRAL_SOFT),
    "Waiting": (MUTED, NEUTRAL_SOFT),
    "Running": (PRIMARY, PRIMARY_SOFT),
    "Done": (SUCCESS, SUCCESS_SOFT),
    "No data": (WARN, WARN_SOFT),
    "Failed": (DANGER, DANGER_SOFT),
    "Skipped": (MUTED, NEUTRAL_SOFT),
}
SPIN_FRAMES = "◐◓◑◒"
FONT = "Segoe UI"


def _month_start(d: date, back: int = 0) -> date:
    y, m = d.year, d.month - back
    while m <= 0:
        m += 12
        y -= 1
    return date(y, m, 1)


def preset_range(name: str) -> tuple[date, date]:
    t = date.today()
    if name == "This month":
        return _month_start(t), t
    if name == "Last month":
        return _month_start(t, 1), _month_start(t) - timedelta(days=1)
    if name == "Last 3 months":
        return _month_start(t, 3), _month_start(t) - timedelta(days=1)
    if name == "Last 6 months":
        return _month_start(t, 6), _month_start(t) - timedelta(days=1)
    if name == "This financial year":  # Indian FY: 1 Apr - 31 Mar
        return date(t.year if t.month >= 4 else t.year - 1, 4, 1), t
    raise ValueError(name)


def F(size=12, weight="normal"):
    return ctk.CTkFont(family=FONT, size=size, weight=weight)


# ---------------------------------------------------------------- widgets
class Spinner(tk.Canvas):
    """Animated ring loader."""

    def __init__(self, master, size=44, width=5, color=PRIMARY, track=PRIMARY_SOFT, bg=CARD):
        super().__init__(master, width=size, height=size, bg=bg, highlightthickness=0, bd=0)
        pad = width
        self.create_oval(pad, pad, size - pad, size - pad, outline=track, width=width)
        self._arc = self.create_arc(pad, pad, size - pad, size - pad, start=90, extent=100,
                                    style="arc", outline=color, width=width)
        self._ok = self.create_text(size / 2, size / 2, text="", fill=SUCCESS, font=(FONT, int(size / 2.6), "bold"))
        self._angle, self._job = 90, None

    def start(self):
        self.itemconfigure(self._arc, state="normal")
        self.itemconfigure(self._ok, text="")
        if self._job is None:
            self._tick()

    def _tick(self):
        self._angle = (self._angle - 12) % 360
        self.itemconfigure(self._arc, start=self._angle)
        self._job = self.after(30, self._tick)

    def stop(self, mark: str = "", color: str = SUCCESS):
        if self._job:
            self.after_cancel(self._job)
            self._job = None
        self.itemconfigure(self._arc, state="hidden")
        self.itemconfigure(self._ok, text=mark, fill=color)


class Card(ctk.CTkFrame):
    def __init__(self, master, **kw):
        super().__init__(master, fg_color=CARD, corner_radius=12, border_width=1, border_color=BORDER, **kw)


class StatTile(Card):
    def __init__(self, master, label: str, color: str):
        super().__init__(master)
        self.value = ctk.CTkLabel(self, text="0", font=F(24, "bold"), text_color=color)
        self.value.pack(anchor="w", padx=16, pady=(10, 0))
        self.label = ctk.CTkLabel(self, text=label, font=F(12), text_color=MUTED)
        self.label.pack(anchor="w", padx=16, pady=(0, 10))

    def set(self, n):
        self.value.configure(text=str(n))

    def set_label(self, text: str):
        self.label.configure(text=text)


class AccountRow(ctk.CTkFrame):
    COLS = (44, 190, 104)  # #, Mobile, Status; Details stretches

    def __init__(self, master, n: int, mobile: str, stripe: bool):
        super().__init__(master, fg_color="#FBFAFD" if stripe else CARD, corner_radius=0, height=38)
        self.grid_columnconfigure(3, weight=1)
        for col, (txt, w) in enumerate(zip((str(n), mobile), self.COLS)):
            ctk.CTkLabel(self, text=txt, width=w, anchor="w", font=F(12), text_color=TEXT if col else MUTED
                         ).grid(row=0, column=col, padx=(12 if col == 0 else 4, 4), pady=6, sticky="w")
        self.badge = ctk.CTkLabel(self, text="Ready", width=104, height=24, corner_radius=12, font=F(11, "bold"))
        self.badge.grid(row=0, column=2, padx=4, pady=6, sticky="w")
        self.detail = ctk.CTkLabel(self, text="", anchor="w", font=F(12), text_color=MUTED)
        self.detail.grid(row=0, column=3, padx=(8, 12), pady=6, sticky="ew")
        self.status = "Ready"
        self.set("Ready", "")

    def set(self, status: str, detail: str):
        self.status = status
        fg, bg = STATUS_STYLE.get(status, (MUTED, NEUTRAL_SOFT))
        self.badge.configure(text=status, text_color=fg, fg_color=bg)
        self.detail.configure(text=detail[:140], text_color=DANGER if status == "Failed" else MUTED)

    def spin(self, frame: str):
        if self.status == "Running":
            self.badge.configure(text=f"{frame}  Running")


# ---------------------------------------------------------------- app
class App(ctk.CTk):
    def __init__(self):
        ctk.set_appearance_mode("light")
        super().__init__(fg_color=BG)
        self.title(APP_NAME)
        self.geometry("1180x760")
        self.minsize(980, 600)
        self.after(0, lambda: self.state("zoomed") if os.name == "nt" else None)  # fill the screen

        self.q: queue.Queue = queue.Queue()
        self.cancel = threading.Event()
        self.worker: threading.Thread | None = None
        self.accounts: list[downloader.Card] = []
        self.rows: list[AccountRow] = []
        self.excel_path: Path | None = None
        self.started_at = 0.0
        self._spin_i = 0

        s = self._load_settings()
        self.out_var = tk.StringVar(value=s.get("out", str(Path.home() / "Documents" / "Transcorp Statements")))
        self.parallel = tk.StringVar(value=str(min(max(int(s.get("parallel", 3)), 1), downloader.MAX_PARALLEL)))
        self.keep_pdf = tk.BooleanVar(value=bool(s.get("keep_pdf", False)))
        self.mode = tk.StringVar(value=s.get("mode", MODES[0]) if s.get("mode") in MODES else MODES[0])
        self.balance_total = 0.0
        self.preset = tk.StringVar(value="Last month")
        f, t = preset_range("Last month")
        self.from_var = tk.StringVar(value=f.strftime(DATE_FMT))
        self.to_var = tk.StringVar(value=t.strftime(DATE_FMT))

        self._build_header()
        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=18, pady=(14, 14))
        body.grid_columnconfigure(1, weight=1)
        body.grid_rowconfigure(0, weight=1)
        self._build_sidebar(body)
        self._build_main(body)

        self.after(120, self._drain)
        self.after(120, self._animate)
        self.report_callback_exception = self._callback_error
        self._mode_changed()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---------------- layout ----------------
    def _build_header(self):
        bar = ctk.CTkFrame(self, fg_color=PRIMARY_DARK, corner_radius=0, height=68)
        bar.pack(fill="x")
        bar.pack_propagate(False)
        ctk.CTkLabel(bar, text="TRANSCORP", font=ctk.CTkFont(family=FONT, size=24, weight="bold", slant="italic"),
                     text_color="white").pack(side="left", padx=(24, 14))
        ctk.CTkFrame(bar, width=2, height=30, fg_color="#8E5DB0").pack(side="left")
        ctk.CTkLabel(bar, text="Statement Downloader", font=F(16), text_color="#EBDDF3").pack(side="left", padx=14)
        ctk.CTkLabel(bar, text=f"Prepaid card statements  •  runs locally on this PC  •  v{VERSION}",
                     font=F(12), text_color="#C9B3DA").pack(side="right", padx=24)

    def _section(self, parent, step: str, title: str, hint: str = ""):
        box = Card(parent)
        box.pack(fill="x", pady=(0, 12))
        head = ctk.CTkFrame(box, fg_color="transparent")
        head.pack(fill="x", padx=16, pady=(14, 6))
        ctk.CTkLabel(head, text=step, width=26, height=26, corner_radius=13, fg_color=PRIMARY,
                     text_color="white", font=F(12, "bold")).pack(side="left")
        ctk.CTkLabel(head, text=title, font=F(14, "bold"), text_color=TEXT).pack(side="left", padx=10)
        if hint:
            ctk.CTkLabel(box, text=hint, font=F(11), text_color=MUTED, justify="left", wraplength=300
                         ).pack(anchor="w", padx=16, pady=(0, 6))
        inner = ctk.CTkFrame(box, fg_color="transparent")
        inner.pack(fill="x", padx=16, pady=(0, 14))
        return inner

    def _btn(self, parent, text, cmd, primary=True, **kw):
        if primary:
            return ctk.CTkButton(parent, text=text, command=cmd, fg_color=PRIMARY, hover_color=PRIMARY_HOVER,
                                 text_color_disabled="#CDB8DC", corner_radius=8, height=34, font=F(12, "bold"), **kw)
        return ctk.CTkButton(parent, text=text, command=cmd, fg_color=CARD, hover_color=PRIMARY_SOFT,
                             text_color=PRIMARY, border_color=PRIMARY, border_width=1, corner_radius=8,
                             height=34, font=F(12), **kw)

    def _build_sidebar(self, body):
        holder = ctk.CTkFrame(body, fg_color="transparent")
        holder.grid(row=0, column=0, sticky="ns", padx=(0, 14))
        holder.grid_rowconfigure(0, weight=1)
        side = ctk.CTkScrollableFrame(holder, width=340, fg_color="transparent",
                                      scrollbar_button_color="#D6CCE2", scrollbar_button_hover_color="#BBA8CF")
        side.grid(row=0, column=0, sticky="ns")
        runbox = ctk.CTkFrame(holder, fg_color="transparent")
        runbox.grid(row=1, column=0, sticky="ew", pady=(10, 0))

        # 1. Accounts
        sec = self._section(side, "1", "Accounts", "Excel or CSV with columns: mobile_number, password, kit_number (optional)")
        row = ctk.CTkFrame(sec, fg_color="transparent")
        row.pack(fill="x")
        self._btn(row, "Upload Excel / CSV", self._upload).pack(side="left", fill="x", expand=True)
        self._btn(row, "Template", self._save_template, primary=False, width=90).pack(side="left", padx=(8, 0))
        self.file_lbl = ctk.CTkLabel(sec, text="No file loaded", font=F(11), text_color=MUTED, anchor="w")
        self.file_lbl.pack(fill="x", pady=(8, 0))

        # 2. Period
        sec = self._section(side, "2", "Statement period")
        ctk.CTkOptionMenu(sec, variable=self.preset, values=PRESETS, command=self._apply_preset,
                          fg_color=PRIMARY, button_color=PRIMARY_HOVER, button_hover_color=PRIMARY_DARK,
                          dropdown_hover_color=PRIMARY_SOFT, font=F(12), dropdown_font=F(12), height=34,
                          corner_radius=8).pack(fill="x")
        dates = ctk.CTkFrame(sec, fg_color="transparent")
        dates.pack(fill="x", pady=(10, 0))
        dates.grid_columnconfigure((0, 1), weight=1)
        for col, (lbl, var) in enumerate((("From", self.from_var), ("To", self.to_var))):
            ctk.CTkLabel(dates, text=lbl, font=F(11), text_color=MUTED).grid(row=0, column=col, sticky="w",
                                                                              padx=(0 if col == 0 else 6, 0))
            e = ctk.CTkEntry(dates, textvariable=var, height=34, corner_radius=8, border_color=BORDER, font=F(12),
                             placeholder_text="DD-MM-YYYY")
            e.grid(row=1, column=col, sticky="ew", padx=(0 if col == 0 else 6, 0))
            e.bind("<Key>", lambda _e: self.preset.set("Custom"))
        ctk.CTkLabel(sec, text="Format: DD-MM-YYYY", font=F(11), text_color=MUTED).pack(anchor="w", pady=(6, 0))

        # 3. Output
        sec = self._section(side, "3", "Output folder")
        ctk.CTkEntry(sec, textvariable=self.out_var, height=34, corner_radius=8, border_color=BORDER,
                     font=F(11)).pack(fill="x")
        row = ctk.CTkFrame(sec, fg_color="transparent")
        row.pack(fill="x", pady=(8, 0))
        self._btn(row, "Browse", self._pick_out, primary=False).pack(side="left", fill="x", expand=True)
        self._btn(row, "Open folder", self._open_out, primary=False).pack(side="left", fill="x", expand=True,
                                                                          padx=(8, 0))

        # 4. Options
        sec = self._section(side, "4", "Options")
        ctk.CTkLabel(sec, text="What to fetch", font=F(11), text_color=MUTED).pack(anchor="w")
        ctk.CTkSegmentedButton(sec, values=MODES, variable=self.mode, command=self._mode_changed,
                               selected_color=PRIMARY, selected_hover_color=PRIMARY_HOVER,
                               unselected_color="#B9A3CC", unselected_hover_color="#A68BBE",
                               text_color="white", font=F(12, "bold"), height=32, corner_radius=8
                               ).pack(fill="x", pady=(6, 4))
        self.mode_hint = ctk.CTkLabel(sec, text="", font=F(11), text_color=MUTED, justify="left", wraplength=300)
        self.mode_hint.pack(anchor="w", pady=(0, 12))
        ctk.CTkLabel(sec, text="Parallel windows (faster with more; 3 recommended)", font=F(11),
                     text_color=MUTED).pack(anchor="w")
        ctk.CTkSegmentedButton(sec, values=[str(n) for n in range(1, downloader.MAX_PARALLEL + 1)],
                               variable=self.parallel, selected_color=PRIMARY, selected_hover_color=PRIMARY_HOVER,
                               unselected_color="#B9A3CC", unselected_hover_color="#A68BBE",
                               text_color="white", font=F(12, "bold"), height=32, corner_radius=8
                               ).pack(fill="x", pady=(6, 12))
        self.pdf_switch = ctk.CTkSwitch(sec, text="Also save PDF statements", variable=self.keep_pdf,
                                        progress_color=PRIMARY, font=F(12), text_color=TEXT)
        self.pdf_switch.pack(anchor="w")
        ctk.CTkLabel(sec, text="Results are always saved to one Excel file.", font=F(11),
                     text_color=MUTED).pack(anchor="w", pady=(4, 0))

        # Run
        self.start_btn = ctk.CTkButton(runbox, text="Start download", command=self._start, height=46, corner_radius=10,
                                       fg_color=PRIMARY, hover_color=PRIMARY_HOVER, font=F(15, "bold"),
                                       text_color_disabled="#E3D3EE")
        self.start_btn.pack(fill="x", pady=(0, 8))
        self.stop_btn = ctk.CTkButton(runbox, text="Stop", command=self._stop, height=36, corner_radius=10,
                                      fg_color=CARD, hover_color=DANGER_SOFT, text_color=DANGER,
                                      border_color=DANGER, border_width=1, font=F(12, "bold"), state="disabled")
        self.stop_btn.pack(fill="x")

    def _build_main(self, body):
        main = ctk.CTkFrame(body, fg_color="transparent")
        main.grid(row=0, column=1, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(2, weight=1)

        # Stats
        stats = ctk.CTkFrame(main, fg_color="transparent")
        stats.grid(row=0, column=0, sticky="ew")
        stats.grid_columnconfigure((0, 1, 2, 3), weight=2, uniform="s")
        stats.grid_columnconfigure(4, weight=3, uniform="b")
        self.t_total = StatTile(stats, "Accounts", TEXT)
        self.t_done = StatTile(stats, "Downloaded", SUCCESS)
        self.t_nodata = StatTile(stats, "No transactions", WARN)
        self.t_failed = StatTile(stats, "Failed", DANGER)
        self.t_balance = StatTile(stats, "Total INR balance (all cards)", PRIMARY_DARK)
        self.t_balance.set("—")
        tiles = (self.t_total, self.t_done, self.t_nodata, self.t_failed, self.t_balance)
        for i, t in enumerate(tiles):
            t.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 6, 0 if i == 4 else 6))

        # Progress / loader
        prog = Card(main)
        prog.grid(row=1, column=0, sticky="ew", pady=12)
        prog.grid_columnconfigure(1, weight=1)
        self.spinner = Spinner(prog)
        self.spinner.grid(row=0, column=0, rowspan=2, padx=(16, 12), pady=14)
        self.spinner.stop("•", MUTED)
        self.status_lbl = ctk.CTkLabel(prog, text="Upload the accounts file to begin.", font=F(14, "bold"),
                                       text_color=TEXT, anchor="w")
        self.status_lbl.grid(row=0, column=1, sticky="ew", pady=(14, 0))
        self.sub_lbl = ctk.CTkLabel(prog, text="", font=F(11), text_color=MUTED, anchor="w")
        self.sub_lbl.grid(row=1, column=1, sticky="ew", pady=(0, 4))
        self.bar = ctk.CTkProgressBar(prog, height=8, corner_radius=4, progress_color=PRIMARY, fg_color=NEUTRAL_SOFT)
        self.bar.grid(row=2, column=0, columnspan=3, sticky="ew", padx=16, pady=(0, 14))
        self.bar.set(0)
        acts = ctk.CTkFrame(prog, fg_color="transparent")
        acts.grid(row=0, column=2, rowspan=2, padx=16)
        self.excel_btn = self._btn(acts, "Open Excel", self._open_excel, width=110)
        self._excel_enabled(False)
        self.excel_btn.pack(side="left")
        self._btn(acts, "Output folder", self._open_out, primary=False, width=110).pack(side="left", padx=(8, 0))

        # Accounts list (scroller)
        lst = Card(main)
        lst.grid(row=2, column=0, sticky="nsew")
        lst.grid_columnconfigure(0, weight=1)
        lst.grid_rowconfigure(1, weight=1)
        head = ctk.CTkFrame(lst, fg_color=PRIMARY_SOFT, corner_radius=0, height=36)
        head.grid(row=0, column=0, sticky="ew", padx=1, pady=(1, 0))
        head.grid_columnconfigure(3, weight=1)
        for col, (txt, w) in enumerate(zip(("#", "MOBILE", "STATUS", "DETAILS"), AccountRow.COLS + (0,))):
            ctk.CTkLabel(head, text=txt, width=w, anchor="w", font=F(11, "bold"), text_color=PRIMARY_DARK
                         ).grid(row=0, column=col, padx=(12 if col == 0 else 4, 4) if col < 3 else (8, 12),
                                pady=8, sticky="w")
        self.list = ctk.CTkScrollableFrame(lst, fg_color=CARD, corner_radius=0, scrollbar_button_color="#D6CCE2",
                                           scrollbar_button_hover_color="#BBA8CF")
        self.list.grid(row=1, column=0, sticky="nsew", padx=1, pady=(0, 1))
        self.list.grid_columnconfigure(0, weight=1)
        self.empty_lbl = ctk.CTkLabel(self.list, text="No accounts yet.\nUpload an Excel / CSV file to see them here.",
                                      font=F(13), text_color=MUTED)
        self.empty_lbl.grid(row=0, column=0, pady=60)

        # Activity log (collapsible)
        logbar = ctk.CTkFrame(main, fg_color="transparent")
        logbar.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        self.log_toggle = ctk.CTkButton(logbar, text="▸ Activity log", command=self._toggle_log, fg_color="transparent",
                                        hover_color=PRIMARY_SOFT, text_color=PRIMARY, font=F(12, "bold"),
                                        width=120, height=26, anchor="w")
        self.log_toggle.pack(side="left")
        self.log = ctk.CTkTextbox(main, height=130, font=("Consolas", 11), fg_color="#1E1A24", text_color="#E6DDF0",
                                  corner_radius=10, state="disabled")
        self._log_visible = False

    # ---------------- helpers ----------------
    def _callback_error(self, exc, val, tb):
        import traceback
        text = "".join(traceback.format_exception(exc, val, tb))
        try:
            LOG_DIR.mkdir(parents=True, exist_ok=True)
            with (LOG_DIR / "error.log").open("a", encoding="utf-8") as f:
                f.write(f"\n===== {datetime.now():%Y-%m-%d %H:%M:%S}  ui error  v{VERSION} =====\n{text}")
        except Exception:
            pass
        messagebox.showerror(APP_NAME, f"Unexpected error: {val}\n\nDetails: {LOG_DIR / 'error.log'}")

    def _excel_enabled(self, on: bool):
        self.excel_btn.configure(state="normal" if on else "disabled",
                                 fg_color=PRIMARY if on else "#DCD0E6")
    def _toggle_log(self):
        self._log_visible = not self._log_visible
        if self._log_visible:
            self.log.grid(row=4, column=0, sticky="ew", pady=(6, 0))
            self.log_toggle.configure(text="▾ Activity log")
        else:
            self.log.grid_forget()
            self.log_toggle.configure(text="▸ Activity log")

    def _write(self, msg: str):
        self.log.configure(state="normal")
        self.log.insert("end", f"{datetime.now():%H:%M:%S}  {msg}\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _is_balance(self) -> bool:
        return self.mode.get() == "Card balance"

    def _start_text(self) -> str:
        return "Check balances" if self._is_balance() else "Start download"

    def _mode_changed(self, _value=None):
        bal = self._is_balance()
        self.mode_hint.configure(text=(
            "Logs in to every account and reads its Card Balance (INR, FUEL, FOOD, ...). "
            "Gives one Excel with each card's balance and the total. Dates are not used."
            if bal else
            "Downloads each statement for the chosen period and extracts all transactions into one Excel."))
        self.pdf_switch.configure(state="disabled" if bal else "normal")
        self.t_done.set_label("Balances read" if bal else "Downloaded")
        self.t_nodata.set_label("No data" if bal else "No transactions")
        if not (self.worker and self.worker.is_alive()):
            self.start_btn.configure(text=self._start_text())

    def _refresh_stats(self):
        st = [r.status for r in self.rows]
        self.t_total.set(len(st))
        self.t_done.set(st.count("Done"))
        self.t_nodata.set(st.count("No data"))
        self.t_failed.set(st.count("Failed"))
        finished = sum(s in ("Done", "No data", "Failed") for s in st)
        self.bar.set(finished / len(st) if st else 0)
        return finished

    def _animate(self):
        """Spinner on running rows + elapsed time while a job runs."""
        if self.worker and self.worker.is_alive():
            self._spin_i = (self._spin_i + 1) % len(SPIN_FRAMES)
            for r in self.rows:
                r.spin(SPIN_FRAMES[self._spin_i])
            el = int(time.time() - self.started_at)
            finished = sum(r.status in ("Done", "No data", "Failed") for r in self.rows)
            running = sum(r.status == "Running" for r in self.rows)
            self.sub_lbl.configure(text=f"{finished} of {len(self.rows)} finished  •  {running} in progress  •  "
                                        f"elapsed {el // 60:02d}:{el % 60:02d}")
        self.after(150, self._animate)

    # ---------------- actions ----------------
    def _build_rows(self, accounts):
        for r in self.rows:
            r.destroy()
        self.empty_lbl.grid_forget()
        self.rows = []
        for i, a in enumerate(accounts):
            who = downloader.mask_id(a.card_number) + (f"  kit {a.kit}" if a.kit else "")
            row = AccountRow(self.list, i + 1, who, stripe=bool(i % 2))
            row.grid(row=i, column=0, sticky="ew")
            self.rows.append(row)

    def _upload(self):
        p = filedialog.askopenfilename(title="Select accounts file (mobile_number, password, kit_number)",
                                       filetypes=[("Excel or CSV", "*.xlsx *.csv"), ("All files", "*.*")])
        if not p:
            return
        try:
            accounts = downloader.load_cards(Path(p))
        except Exception as e:
            return messagebox.showerror(APP_NAME, str(e))
        self.accounts = accounts
        self._build_rows(accounts)
        self.file_lbl.configure(text=f"✓  {Path(p).name}  •  {len(accounts)} account(s)", text_color=SUCCESS)
        self._refresh_stats()
        self.status_lbl.configure(text="Ready. Choose the period and click Start download.")
        self.sub_lbl.configure(text="")
        self._write(f"Loaded {len(accounts)} account(s) from {Path(p).name}")

    def _save_template(self):
        p = filedialog.asksaveasfilename(title="Save template", defaultextension=".xlsx",
                                         initialfile="accounts_template.xlsx",
                                         filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")])
        if not p:
            return
        rows = [["mobile_number", "password", "kit_number"],
                ["9876543210", "password1", "1486"],
                ["9876543210", "password1", "2210"],
                ["9123456789", "password2", ""]]
        if p.lower().endswith(".csv"):
            Path(p).write_text("\n".join(",".join(r) for r in rows) + "\n", encoding="utf-8")
        else:
            from openpyxl import Workbook
            wb = Workbook()
            ws = wb.active
            ws.title = "Accounts"
            for r in rows:
                ws.append(r)
            for col in ("A", "B", "C"):
                ws.column_dimensions[col].width = 20
                for c in ws[col]:
                    c.number_format = "@"  # text, so Excel keeps mobile numbers intact
            wb.save(p)
        self._write(f"Template saved: {p}")
        messagebox.showinfo(APP_NAME, f"Template saved:\n{p}")

    def _apply_preset(self, _value=None):
        if self.preset.get() == "Custom":
            return
        f, t = preset_range(self.preset.get())
        self.from_var.set(f.strftime(DATE_FMT))
        self.to_var.set(t.strftime(DATE_FMT))

    def _pick_out(self):
        p = filedialog.askdirectory(title="Select output folder", initialdir=self.out_var.get() or str(Path.home()))
        if p:
            self.out_var.set(p)

    def _open_path(self, p: Path):
        if os.name == "nt":
            os.startfile(p)
        else:
            subprocess.run(["xdg-open", str(p)])

    def _open_out(self):
        p = Path(self.out_var.get())
        p.mkdir(parents=True, exist_ok=True)
        self._open_path(p)

    def _open_excel(self):
        if self.excel_path and self.excel_path.exists():
            self._open_path(self.excel_path)

    # ---------------- run ----------------
    def _start(self):
        if not self.accounts:
            return messagebox.showerror(APP_NAME, "Upload the accounts file (mobile_number, password, kit_number) first.")
        balance_mode = self._is_balance()
        if balance_mode:
            d_from = d_to = date.today()  # balances are "as of now"; dates are not used
        else:
            try:
                d_from = datetime.strptime(self.from_var.get().strip(), DATE_FMT).date()
                d_to = datetime.strptime(self.to_var.get().strip(), DATE_FMT).date()
            except ValueError:
                return messagebox.showerror(APP_NAME, "Enter dates as DD-MM-YYYY.")
            if d_from > d_to:
                return messagebox.showerror(APP_NAME, "'From' date must be on or before 'To' date.")
            if d_to > date.today():
                d_to = date.today()
                self.to_var.set(d_to.strftime(DATE_FMT))
        if not self.out_var.get().strip():
            return messagebox.showerror(APP_NAME, "Choose an output folder.")
        out = Path(self.out_var.get().strip())
        try:
            downloader.load_config()
            out.mkdir(parents=True, exist_ok=True)
        except Exception as e:
            return messagebox.showerror(APP_NAME, str(e))

        self._save_settings()
        accounts = downloader.dedupe_cards(list(self.accounts))
        self._build_rows(accounts)
        self.cancel.clear()
        self.excel_path = None
        self._excel_enabled(False)
        for r in self.rows:
            r.set("Waiting", "")
        self._refresh_stats()
        self.balance_total = 0.0
        self.t_balance.set(inr(0) if balance_mode else "—")
        self.start_btn.configure(state="disabled", text="Checking balances..." if balance_mode else "Downloading...")
        self.stop_btn.configure(state="normal")
        self.status_lbl.configure(text="Checking card balances" if balance_mode else
                                  f"Downloading statements  •  {d_from:%d %b %Y} to {d_to:%d %b %Y}")
        self.spinner.start()
        self.started_at = time.time()
        parallel, keep_pdf = int(self.parallel.get()), self.keep_pdf.get()
        mode = "balance" if balance_mode else "statement"

        def work():
            try:
                res = downloader.run(d_from, d_to, log=lambda m: self.q.put(("log", m)), out_dir=out,
                                     cancel=self.cancel, cards=accounts, parallel=parallel, keep_pdf=keep_pdf,
                                     mode=mode, on_result=lambda i, r: self.q.put(("result", (i, r))),
                                     on_status=lambda i, st, msg: self.q.put(("row", (i, st, msg))))
                self.q.put(("done", (res, len(accounts))))
            except Exception as e:
                self.q.put(("error", str(e)))

        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()

    def _stop(self):
        self.cancel.set()
        self.stop_btn.configure(state="disabled")
        self.status_lbl.configure(text="Stopping after the accounts in progress...")

    def _drain(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == "log":
                    self._write(val)
                    if val.startswith("First run") or val.startswith("Browser engine"):
                        self.status_lbl.configure(text=val)
                elif kind == "row":
                    i, st, msg = val
                    if 0 <= i < len(self.rows):
                        self.rows[i].set(st, msg)
                    self._refresh_stats()
                elif kind == "result":
                    _, r = val
                    if r.balances and r.balances.get("INR") is not None:
                        self.balance_total += r.balances["INR"]
                        self.t_balance.set(inr(self.balance_total))
                elif kind == "done":
                    self._on_done(*val)
                elif kind == "error":
                    self._write("ERROR: " + val)
                    self._finish_ui("Stopped with an error", val, "!", DANGER)
                    messagebox.showerror(APP_NAME, val)
        except queue.Empty:
            pass
        self.after(120, self._drain)

    def _on_done(self, res, total):
        for r in self.rows:  # with parallel windows, skipped rows can be anywhere
            if r.status in ("Waiting", "Running"):
                r.set("Skipped", "stopped by user")
        self._refresh_stats()
        saved = sum(bool(r.ok and r.has_output) for r in res)
        nodata = sum(bool(r.ok and not r.has_output) for r in res)
        failed = sum(not r.ok for r in res)
        el = int(time.time() - self.started_at)
        self.excel_path = getattr(res, "excel_path", None)
        if self.excel_path:
            self._excel_enabled(True)
            self._write(f"Excel: {self.excel_path}")
        totals = getattr(res, "balance_totals", None)
        took = f"took {el // 60:02d}:{el % 60:02d}"
        if totals is not None:
            self.t_balance.set(inr(totals.get("INR", 0.0)))
            sub = f"{saved} balance(s) read  •  {failed} failed  •  total INR {inr(totals.get('INR', 0.0))}  •  {took}"
        else:
            sub = f"{saved} downloaded  •  {nodata} no transactions  •  {failed} failed  •  {took}"
        if failed:
            self._finish_ui("Completed with some failures", sub, "!", WARN)
        else:
            self._finish_ui("All done", sub, "✓", SUCCESS)
        if totals is not None:
            msg = f"Balances read for {saved} of {total} card(s).\n\nTotal INR balance: {inr(totals.get('INR', 0.0))}"
            others = {k: v for k, v in totals.items() if k != "INR" and v}
            if others:
                msg += "\n" + "\n".join(f"Total {k}: {inr(v)}" for k, v in others.items())
        else:
            msg = f"{saved} of {total} account(s) downloaded."
        if self.excel_path:
            msg += f"\n\nSaved to:\n{self.excel_path}"
        if nodata:
            msg += f"\n\n{nodata} account(s) had no transactions in this period."
        if failed:
            msg += f"\n\n{failed} failed: see the Details column. Screenshots are in the _errors folder."
        (messagebox.showwarning if failed or len(res) < total else messagebox.showinfo)(APP_NAME, msg)

    def _finish_ui(self, title: str, sub: str, mark: str, color: str):
        self.spinner.stop(mark, color)
        self.status_lbl.configure(text=title)
        self.sub_lbl.configure(text=sub)
        self.start_btn.configure(state="normal", text=self._start_text())
        self.stop_btn.configure(state="disabled")

    # ---------------- settings (no passwords stored) ----------------
    def _load_settings(self) -> dict:
        try:
            return json.loads(SETTINGS.read_text(encoding="utf-8"))
        except Exception:
            return {}

    def _save_settings(self):
        try:
            SETTINGS.parent.mkdir(parents=True, exist_ok=True)
            SETTINGS.write_text(json.dumps({"out": self.out_var.get(), "parallel": int(self.parallel.get()),
                                            "keep_pdf": self.keep_pdf.get(), "mode": self.mode.get()}),
                                encoding="utf-8")
        except Exception:
            pass

    def _on_close(self):
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno(APP_NAME, "A download is running. Quit anyway?"):
                return
        self.destroy()


def run_cli(argv: list[str]) -> int:
    """No-window mode, e.g. for Windows Task Scheduler:
    TranscorpStatement.exe --cards accounts.xlsx --out D:\\Statements --preset "Last month"
    TranscorpStatement.exe --cards accounts.xlsx --out D:\\Statements --from 01-10-2026 --to 31-10-2026 [--pdf]
    Log is written to <out>\\run_log.txt.
    """
    import argparse
    ap = argparse.ArgumentParser(prog="TranscorpStatement")
    ap.add_argument("--cards", required=True, type=Path)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--from", dest="d_from")
    ap.add_argument("--to", dest="d_to")
    ap.add_argument("--preset", default="Last month")
    ap.add_argument("--config", type=Path)
    ap.add_argument("--parallel", type=int, default=3)
    ap.add_argument("--pdf", action="store_true", help="also save the statement PDFs")
    ap.add_argument("--balance", action="store_true", help="only read card balances (Excel with totals)")
    a = ap.parse_args(argv)
    if a.d_from and a.d_to:
        d_from, d_to = (datetime.strptime(x, DATE_FMT).date() for x in (a.d_from, a.d_to))
    else:
        d_from, d_to = preset_range(a.preset)
    a.out.mkdir(parents=True, exist_ok=True)
    with (a.out / "run_log.txt").open("a", encoding="utf-8") as logf:
        def log(m):
            logf.write(f"{datetime.now():%Y-%m-%d %H:%M:%S}  {m}\n")
            logf.flush()
        try:
            res = downloader.run(d_from, d_to, cards=downloader.load_cards(a.cards), log=log, out_dir=a.out, config_path=a.config,
                                 parallel=a.parallel, keep_pdf=a.pdf,
                                 mode="balance" if a.balance else "statement")
        except Exception as e:
            log(f"ERROR: {e}")
            return 2
    return 0 if all(r.ok for r in res) else 1


LOG_DIR = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "TranscorpStatement"


def _report_crash(where: str) -> None:
    """A windowed .exe has no console: write the error to a file and show it in a message box."""
    import platform
    import traceback
    tb = traceback.format_exc()
    log = LOG_DIR / "error.log"
    try:
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        with log.open("a", encoding="utf-8") as f:
            f.write(f"\n===== {datetime.now():%Y-%m-%d %H:%M:%S}  {where}  v{VERSION}  "
                    f"{platform.platform()}  Python {platform.python_version()} =====\n{tb}")
    except Exception:
        pass
    msg = f"{APP_NAME} could not {where}.\n\n{tb.strip().splitlines()[-1]}\n\nDetails saved to:\n{log}"
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(None, msg, APP_NAME, 0x10)
    except Exception:
        print(msg, file=sys.stderr)


if __name__ == "__main__":
    if len(sys.argv) > 1:
        try:
            sys.exit(run_cli(sys.argv[1:]))
        except SystemExit:
            raise
        except Exception:
            _report_crash("run")
            sys.exit(3)
    try:
        App().mainloop()
    except Exception:
        _report_crash("start")
        sys.exit(3)
