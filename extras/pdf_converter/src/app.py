"""
TRANSCORP Statement to Excel Converter

Small desktop GUI: pick one or more TRANSCORP PDF statements, convert all
of them into a single Excel workbook. Every transaction row is tagged
with the cardholder name and card number read from its own PDF.
"""

from __future__ import annotations

import os
import sys
import threading
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from statement_parser import parse_statement, StatementParseError, Statement
from excel_export import export_statements


class ConverterApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("TRANSCORP Statement to Excel Converter")
        self.geometry("640x480")
        self.minsize(560, 420)

        self.selected_files: list[str] = []

        self._build_widgets()

    # ------------------------------------------------------------------ UI
    def _build_widgets(self) -> None:
        pad = {"padx": 12, "pady": 8}

        top_frame = ttk.Frame(self)
        top_frame.pack(fill="x", **pad)

        ttk.Label(
            top_frame,
            text="1. Choose one or more statement PDFs",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w")

        btn_row = ttk.Frame(top_frame)
        btn_row.pack(fill="x", pady=(6, 0))
        ttk.Button(btn_row, text="Add PDF Files...", command=self.add_files).pack(side="left")
        ttk.Button(btn_row, text="Add Folder...", command=self.add_folder).pack(side="left", padx=6)
        ttk.Button(btn_row, text="Remove Selected", command=self.remove_selected).pack(side="left")
        ttk.Button(btn_row, text="Clear All", command=self.clear_files).pack(side="left", padx=6)

        list_frame = ttk.Frame(self)
        list_frame.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        scrollbar = ttk.Scrollbar(list_frame, orient="vertical")
        self.listbox = tk.Listbox(
            list_frame, selectmode="extended", yscrollcommand=scrollbar.set
        )
        scrollbar.config(command=self.listbox.yview)
        self.listbox.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.count_label = ttk.Label(self, text="0 file(s) selected")
        self.count_label.pack(anchor="w", padx=12)

        ttk.Separator(self).pack(fill="x", padx=12, pady=8)

        bottom_frame = ttk.Frame(self)
        bottom_frame.pack(fill="x", padx=12, pady=(0, 12))

        ttk.Label(
            bottom_frame,
            text="2. Convert to a single Excel file",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w")

        self.convert_btn = ttk.Button(
            bottom_frame, text="Convert to Excel...", command=self.on_convert
        )
        self.convert_btn.pack(anchor="w", pady=(6, 6))

        self.progress = ttk.Progressbar(bottom_frame, mode="determinate")
        self.progress.pack(fill="x", pady=(0, 6))

        self.status_label = ttk.Label(bottom_frame, text="Ready.")
        self.status_label.pack(anchor="w")

    # ------------------------------------------------------------- actions
    def add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Select TRANSCORP statement PDFs",
            filetypes=[("PDF files", "*.pdf")],
        )
        self._add_paths(paths)

    def add_folder(self) -> None:
        folder = filedialog.askdirectory(title="Select folder containing PDFs")
        if not folder:
            return
        paths = [
            os.path.join(folder, name)
            for name in sorted(os.listdir(folder))
            if name.lower().endswith(".pdf")
        ]
        self._add_paths(paths)

    def _add_paths(self, paths) -> None:
        added = False
        for p in paths:
            if p not in self.selected_files:
                self.selected_files.append(p)
                self.listbox.insert("end", os.path.basename(p))
                added = True
        if added:
            self._refresh_count()

    def remove_selected(self) -> None:
        selected_indices = list(self.listbox.curselection())
        for idx in reversed(selected_indices):
            self.listbox.delete(idx)
            del self.selected_files[idx]
        self._refresh_count()

    def clear_files(self) -> None:
        self.listbox.delete(0, "end")
        self.selected_files.clear()
        self._refresh_count()

    def _refresh_count(self) -> None:
        self.count_label.config(text=f"{len(self.selected_files)} file(s) selected")

    def on_convert(self) -> None:
        if not self.selected_files:
            messagebox.showwarning("No files", "Please add at least one PDF file first.")
            return

        output_path = filedialog.asksaveasfilename(
            title="Save Excel file as",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialfile="Statements.xlsx",
        )
        if not output_path:
            return

        self.convert_btn.config(state="disabled")
        self.progress.config(maximum=len(self.selected_files), value=0)
        self.status_label.config(text="Converting...")

        thread = threading.Thread(
            target=self._run_conversion, args=(list(self.selected_files), output_path), daemon=True
        )
        thread.start()

    # ------------------------------------------------------------- worker
    def _run_conversion(self, files: list[str], output_path: str) -> None:
        statements: list[Statement] = []
        errors: list[str] = []

        for i, path in enumerate(files, start=1):
            try:
                statements.append(parse_statement(path))
            except StatementParseError as e:
                errors.append(f"{os.path.basename(path)}: {e}")
            except Exception as e:  # noqa: BLE001
                errors.append(f"{os.path.basename(path)}: unexpected error ({e})")
            self.after(0, self._update_progress, i)

        if not statements:
            self.after(0, self._conversion_failed, "No files could be parsed.\n\n" + "\n".join(errors))
            return

        try:
            total_rows = export_statements(statements, output_path)
        except Exception as e:  # noqa: BLE001
            self.after(0, self._conversion_failed, f"Failed to write Excel file:\n{e}")
            return

        self.after(0, self._conversion_done, output_path, len(statements), total_rows, errors)

    def _update_progress(self, done: int) -> None:
        self.progress.config(value=done)
        self.status_label.config(text=f"Processed {done} of {len(self.selected_files)} file(s)...")

    def _conversion_done(self, output_path: str, num_files: int, total_rows: int, errors: list[str]) -> None:
        self.convert_btn.config(state="normal")
        self.status_label.config(text=f"Done. {num_files} file(s), {total_rows} transaction rows.")
        msg = f"Excel file saved:\n{output_path}\n\n{num_files} statement(s), {total_rows} transactions."
        if errors:
            msg += "\n\nSome files were skipped:\n" + "\n".join(errors)
            messagebox.showwarning("Completed with warnings", msg)
        else:
            messagebox.showinfo("Success", msg)

    def _conversion_failed(self, message: str) -> None:
        self.convert_btn.config(state="normal")
        self.status_label.config(text="Failed.")
        messagebox.showerror("Conversion failed", message)


def main() -> None:
    try:
        app = ConverterApp()
        app.mainloop()
    except Exception:
        traceback.print_exc()
        input("An error occurred. Press Enter to exit...")
        sys.exit(1)


if __name__ == "__main__":
    main()
