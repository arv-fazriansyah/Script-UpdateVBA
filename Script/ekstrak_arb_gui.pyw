#!/usr/bin/env python3
"""GUI Ekstrak VBA + Ribbon dari file .xlsb.

Mengambil xl/vbaProject.bin dan customUI/** lalu menyimpannya ke
folder ARB {YEAR}.
"""

from __future__ import annotations

import queue
import shutil
import threading
import zipfile
from pathlib import Path
from tkinter import Frame, Label, StringVar, filedialog, messagebox, ttk
from tkinterdnd2 import DND_FILES, TkinterDnD

# ============================================================
# KONFIGURASI
# ============================================================
BASE_DIR = Path(__file__).resolve().parent
YEAR = 2027
EXTRACT_DIR = BASE_DIR / f"ARB {YEAR}"
# ============================================================


def ekstrak(target: Path, log, progress) -> None:
    """Ekstrak VBA + ribbon dari .xlsb ke folder ARB."""
    if not zipfile.is_zipfile(target):
        raise RuntimeError("File bukan .xlsb yang valid")

    base = EXTRACT_DIR.resolve()
    with zipfile.ZipFile(target) as zf:
        names = zf.namelist()
        vba = [n for n in names if n.lower() == "xl/vbaproject.bin"]
        ribbon = [n for n in names if n.lower().startswith("customui/")]
        entries = vba + ribbon

        if not entries:
            raise RuntimeError("VBA/ribbon tidak ditemukan")

        progress(25)
        phase = None
        total = len(entries)

        for i, name in enumerate(entries, 1):
            new_phase = "VBA" if name in vba else "Ribbon"
            if new_phase != phase:
                log(new_phase)
                phase = new_phase

            dest = (base / name).resolve()
            if base not in dest.parents:
                raise RuntimeError(f"Path tidak aman: {name}")

            dest.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(name) as src, dest.open("wb") as out:
                shutil.copyfileobj(src, out)

            progress(25 + int(65 * i / total))


class App:
    def __init__(self):
        self.root = TkinterDnD.Tk()
        self.root.title(f"EKSTRAK ARB {YEAR}")
        self.root.resizable(False, False)
        self.root.configure(bg="#0F172A")

        self.events: queue.Queue[tuple[str | None, float | None]] = queue.Queue()
        self.running = False
        self.file_path: Path | None = None
        self.status_var = StringVar(value="Siap")
        self.file_var = StringVar(value="Belum ada file")

        self._style()
        self._make_widgets()
        self.root.update_idletasks()
        self.root.minsize(440, 0)
        self.root.geometry(f"440x{self.root.winfo_reqheight()}")
        self.root.after(100, self._poll)

    def _style(self) -> None:
        s = ttk.Style()
        s.theme_use("clam")
        s.configure("TFrame", background="#0F172A")
        s.configure("TLabel", background="#0F172A", foreground="#FFFFFF",
                    font=("Segoe UI", 10))
        s.configure("Title.TLabel", background="#0F172A", foreground="#FFFFFF",
                    font=("Segoe UI", 16, "bold"))
        s.configure("Sub.TLabel", background="#0F172A", foreground="#94A3B8",
                    font=("Segoe UI", 9))
        s.configure("TButton", font=("Segoe UI", 10, "bold"),
                    padding=(12, 7), background="#1E293B", foreground="#FFFFFF",
                    borderwidth=1, relief="flat")
        s.map("TButton",
              background=[("active", "#334155"), ("disabled", "#1E293B")],
              foreground=[("disabled", "#64748B")])
        s.configure("Accent.TButton", font=("Segoe UI", 10, "bold"),
                    padding=(14, 8), background="#2563EB", foreground="#FFFFFF",
                    borderwidth=0, relief="flat")
        s.map("Accent.TButton",
              background=[("active", "#1D4ED8"), ("disabled", "#1E3A8A")],
              foreground=[("disabled", "#CBD5E1")])
        s.configure("Horizontal.TProgressbar", troughcolor="#334155",
                    background="#2563EB", thickness=5, borderwidth=0)

    def _make_widgets(self) -> None:
        main = ttk.Frame(self.root, padding=18)
        main.pack(fill="both", expand=True)

        ttk.Label(
            main, text=f"EKSTRAK ARB {YEAR}", style="Title.TLabel",
            anchor="center", justify="center",
        ).pack(fill="x")
        ttk.Label(
            main, text="Drag & drop file atau pilih file", style="Sub.TLabel",
            anchor="center", justify="center",
        ).pack(fill="x", pady=(2, 12))

        row = ttk.Frame(main)
        row.pack(fill="x")

        card = Frame(
            row, bg="#192134", highlightbackground="#334155", highlightthickness=1
        )
        card.pack(side="left", fill="x", expand=True)
        self.file_label = Label(
            card,
            textvariable=self.file_var,
            bg="#192134",
            fg="#94A3B8",
            font=("Segoe UI", 10),
            wraplength=300,
            padx=12,
            pady=9,
            anchor="center",
            justify="center",
        )
        self.file_label.pack(fill="x")
        card.drop_target_register(DND_FILES)
        card.dnd_bind("<<Drop>>", self._on_drop)

        ttk.Button(row, text="Pilih File", command=self._browse).pack(
            side="right", padx=(8, 0)
        )

        self.root.drop_target_register(DND_FILES)
        self.root.dnd_bind("<<Drop>>", self._on_drop)

        track = Frame(main, bg="#334155", height=22)
        track.pack(fill="x", pady=(14, 0))
        track.pack_propagate(False)

        self.progress = ttk.Progressbar(
            track, orient="horizontal", mode="determinate", maximum=100
        )
        self.progress.place(relx=0, rely=0.5, anchor="w", relwidth=1)
        self.progress["value"] = 0

        Label(
            track,
            textvariable=self.status_var,
            bg="#334155",
            fg="#E2E8F0",
            font=("Segoe UI", 9),
            anchor="center",
        ).place(relx=0.5, rely=0.5, anchor="center")

        btn_frame = ttk.Frame(main)
        btn_frame.pack(fill="x", pady=(14, 0))
        self.btn_update = ttk.Button(
            btn_frame, text="Ekstrak", style="Accent.TButton", command=self._start
        )
        self.btn_update.pack()

    def _on_drop(self, event) -> None:
        data = event.data
        if data.startswith("{") and "}" in data:
            data = data[1 : data.index("}")]
        else:
            data = data.split()[0] if data.split() else ""
        self._set_file(data)

    def _browse(self) -> None:
        path = filedialog.askopenfilename(
            filetypes=[("Excel Binary", "*.xlsb"), ("Semua file", "*.*")]
        )
        if path:
            self._set_file(path)

    def _set_file(self, path: str) -> None:
        if not path.lower().endswith(".xlsb"):
            messagebox.showwarning("Perhatian", "File harus .xlsb")
            return
        if not Path(path).is_file():
            messagebox.showwarning("Perhatian", "File tidak ada")
            return
        self.file_path = Path(path)
        self.file_var.set(self.file_path.name)
        self._log("Siap")
        self._progress(0)

    def _log(self, msg: str) -> None:
        self.events.put((msg, None))

    def _progress(self, value: float) -> None:
        self.events.put((None, value))

    def _poll(self) -> None:
        while True:
            try:
                text, value = self.events.get_nowait()
            except queue.Empty:
                break
            if text is not None:
                self.status_var.set(text)
            if value is not None:
                self.progress["value"] = value
        self.root.after(100, self._poll)

    def _start(self) -> None:
        if self.running:
            return
        if self.file_path is None:
            messagebox.showwarning("Perhatian", "Pilih file dulu")
            return
        self.running = True
        self.btn_update.config(state="disabled")
        threading.Thread(
            target=self._worker, args=(self.file_path,), daemon=True
        ).start()

    def _worker(self, target: Path) -> None:
        try:
            self._log("Buka file")
            self._progress(5)

            ekstrak(target, self._log, self._progress)

            self._log("Selesai")
            self._progress(100)
        except Exception:
            self._log("Gagal")
        finally:
            self.running = False
            self.root.after(0, lambda: self.btn_update.config(state="normal"))

    def run(self) -> None:
        self.root.mainloop()


if __name__ == "__main__":
    App().run()
