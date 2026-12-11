"""
Affiliate Order Validator - desktop app (Windows / macOS / Linux).

Pick the OMS export, click Run, get ValidatorFile.xlsx.
Replaces: reorder columns to Ref.xlsx -> save as Data.xlsx -> Step1.exe -> Step2.exe.
"""
from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import validator_core as vc

APP_TITLE = "Affiliate Order Validator"
FILETYPES = [("Excel or CSV", "*.xlsx *.xls *.csv"), ("All files", "*.*")]


def open_path(path: Path) -> None:
    if sys.platform.startswith("win"):
        os.startfile(path)  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("760x560")
        self.minsize(640, 480)
        self.q: queue.Queue = queue.Queue()
        self.result_df = None

        self.oms = tk.StringVar()
        self.ref = tk.StringVar()
        self.prev = tk.StringVar()
        self.out = tk.StringVar()

        pad = {"padx": 10, "pady": 4}
        frm = ttk.Frame(self, padding=12)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(frm, text=APP_TITLE, font=("Segoe UI", 15, "bold")).grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(frm, text="Upload the OMS export and click Run. No need to reorder columns or rename the file.",
                  foreground="#555").grid(row=1, column=0, columnspan=3, sticky="w", pady=(0, 10))

        self._file_row(frm, 2, "1. OMS export (required)", self.oms, self.pick_oms)
        self._file_row(frm, 3, "Ref.xlsx (optional)", self.ref, lambda: self._pick(self.ref))
        self._file_row(frm, 4, "Old ValidatorFile to compare (optional)", self.prev, lambda: self._pick(self.prev))
        self._file_row(frm, 5, "2. Save result as", self.out, self.pick_out, button="Change...")

        btns = ttk.Frame(frm)
        btns.grid(row=6, column=0, columnspan=3, sticky="w", pady=(10, 4))
        self.run_btn = ttk.Button(btns, text="Run", command=self.start, width=14)
        self.run_btn.pack(side="left")
        self.open_btn = ttk.Button(btns, text="Open file", command=lambda: open_path(Path(self.out.get())), state="disabled")
        self.open_btn.pack(side="left", padx=6)
        self.folder_btn = ttk.Button(btns, text="Open folder", command=lambda: open_path(Path(self.out.get()).parent), state="disabled")
        self.folder_btn.pack(side="left")

        self.bar = ttk.Progressbar(frm, mode="indeterminate")
        self.bar.grid(row=7, column=0, columnspan=3, sticky="ew", **pad)

        self.log = tk.Text(frm, height=14, wrap="word", font=("Consolas", 10), state="disabled", background="#fafafa")
        self.log.grid(row=8, column=0, columnspan=3, sticky="nsew", pady=(4, 0))
        frm.rowconfigure(8, weight=1)

        self.write("Ready. Choose the OMS export to begin.")
        self.after(150, self.poll)

    # ---------- UI helpers
    def _file_row(self, frm, row, label, var, cmd, button="Browse...") -> None:
        ttk.Label(frm, text=label).grid(row=row, column=0, sticky="w", pady=3)
        ttk.Entry(frm, textvariable=var).grid(row=row, column=1, sticky="ew", padx=6)
        ttk.Button(frm, text=button, command=cmd).grid(row=row, column=2)

    def _pick(self, var: tk.StringVar) -> None:
        p = filedialog.askopenfilename(filetypes=FILETYPES)
        if p:
            var.set(p)

    def pick_oms(self) -> None:
        p = filedialog.askopenfilename(title="Choose the OMS export", filetypes=FILETYPES)
        if p:
            self.oms.set(p)
            self.out.set(str(Path(p).with_name("ValidatorFile.xlsx")))
            ref = Path(p).with_name("Ref.xlsx")
            if ref.exists() and not self.ref.get():
                self.ref.set(str(ref))

    def pick_out(self) -> None:
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="ValidatorFile.xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if p:
            self.out.set(p)

    def write(self, msg: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    # ---------- work
    def start(self) -> None:
        oms, out = self.oms.get().strip(), self.out.get().strip()
        if not oms or not Path(oms).exists():
            messagebox.showwarning(APP_TITLE, "Please choose the OMS export file first.")
            return
        if not out:
            messagebox.showwarning(APP_TITLE, "Please choose where to save the result.")
            return
        if Path(out).resolve() == Path(oms).resolve():
            messagebox.showwarning(APP_TITLE, "The result cannot overwrite the OMS file. Choose another name.")
            return
        self.run_btn.configure(state="disabled")
        self.open_btn.configure(state="disabled")
        self.folder_btn.configure(state="disabled")
        self.bar.start(12)
        self.write("")
        threading.Thread(target=self.work, args=(oms, out, self.ref.get().strip(), self.prev.get().strip()),
                         daemon=True).start()

    def work(self, oms: str, out: str, ref: str, prev: str) -> None:
        log = lambda m: self.q.put(("log", m))  # noqa: E731
        try:
            log("Reading OMS file (takes a few seconds)...")
            df = vc.read_table(oms)
            log(f"Read {len(df):,} lines.")
            ref_headers = vc.read_reference_headers(ref) if ref else None
            result, summary = vc.build_validator(df, ref_headers)
            for w in summary.header_warnings:
                log("Note: " + w)
            log("Saving ValidatorFile...")
            try:
                vc.write_validator(result, out)
            except PermissionError:
                raise vc.ValidationError(f"Cannot save {Path(out).name}. Close it in Excel and run again.")
            log("")
            for line in summary.lines():
                log(line)
            if prev:
                log("")
                log("Check against the old tool's file:")
                for line in vc.compare_with_previous(result, prev):
                    log(line)
            self.q.put(("done", out))
        except vc.ValidationError as e:
            self.q.put(("error", str(e)))
        except Exception as e:  # show anything unexpected instead of crashing silently
            self.q.put(("error", f"{type(e).__name__}: {e}\n\n{traceback.format_exc(limit=3)}"))

    def poll(self) -> None:
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "log":
                    self.write(payload)
                else:
                    self.bar.stop()
                    self.run_btn.configure(state="normal")
                    if kind == "done":
                        self.open_btn.configure(state="normal")
                        self.folder_btn.configure(state="normal")
                        self.write(f"\nDone. Saved: {payload}")
                        messagebox.showinfo(APP_TITLE, f"ValidatorFile is ready:\n{payload}")
                    else:
                        self.write("\nStopped: " + payload.splitlines()[0])
                        messagebox.showerror(APP_TITLE, payload)
        except queue.Empty:
            pass
        self.after(150, self.poll)


if __name__ == "__main__":
    App().mainloop()
