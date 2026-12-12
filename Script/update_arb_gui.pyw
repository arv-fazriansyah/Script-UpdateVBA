#!/usr/bin/env python3
"""GUI Patch Update RBK VBA (ARB).

Alur:
1. Backup file .xlsb
2. Suntik VBA + ribbon dari GitHub
3. Rename menjadi {versi}-{nama file}.xlsb
"""

from __future__ import annotations

import json
import os
import queue
import re
import shutil
import sys
import tempfile
import threading
import urllib.parse
import urllib.request
import zipfile
from pathlib import Path
from tkinter import Frame, Label, StringVar, filedialog, messagebox, ttk
from tkinterdnd2 import DND_FILES, TkinterDnD

# ============================================================
# KONFIGURASI (ubah sesuai kebutuhan)
# ============================================================
# Saat dijalankan sebagai .exe (PyInstaller onefile), __file__ ada di folder temp,
# jadi pakai lokasi .exe agar folder backup tetap di sebelah aplikasi.
BASE_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
YEAR = 2027

# Server versi
VERSION_URL = "https://user.fazriansyah.eu.org/rbk2027"
NPSN = "12345"

# Source GitHub
GITHUB_REPO = "arv-fazriansyah/updateARB"
GITHUB_BRANCHES = ["main", "master"]
ARB_FOLDER = f"ARB {YEAR}"

# Backup
BACKUP_DIR = BASE_DIR / f"BACKUP ARB {YEAR}"
# ============================================================


VERSI_PREFIX_RE = re.compile(
    r"^\s*v?\d+(?:[.\-]\d+)*(?:\s*-\s*|\s*$)", re.IGNORECASE
)


def clean_versi(value: str) -> str:
    """Bersihkan versi agar aman sebagai nama file."""
    return re.sub(r'[\\/:*?"<>|]+', "-", value.strip()) or str(YEAR)


def strip_versi_prefix(stem: str) -> str:
    """Buang semua prefix versi, termasuk yang menumpuk.

    Contoh: 'v26.11.2026 -v26.11.2026 - ARB - BOS' -> 'ARB - BOS'.
    """
    stripped = stem
    while True:
        nxt = VERSI_PREFIX_RE.sub("", stripped, count=1).strip()
        if not nxt or nxt == stripped:
            break
        stripped = nxt
    return stripped or stem


def short_name(name: str, limit: int = 90) -> str:
    """Pendekkan nama file panjang (tengah dipotong) agar kartu tetap ringkas."""
    if len(name) <= limit:
        return name
    stem, suffix = os.path.splitext(name)
    keep = limit - len(suffix) - 3
    if keep < 6:
        return name[:limit]
    head = keep // 2
    tail = keep - head
    return f"{stem[:head]}...{stem[-tail:]}{suffix}"


LOCK_MSG = (
    "File masih terbuka!\n"
    "Tutup dulu file tersebut, lalu klik Update lagi."
)


class FileLockedError(Exception):
    """File target masih dipakai aplikasi lain."""


def check_internet(log, timeout: int = 20) -> bool:
    """Cek koneksi internet dengan request ke server versi atau endpoint publik."""
    try:
        log("Cek koneksi internet...")
        req = urllib.request.Request(
            VERSION_URL,
            headers={"User-Agent": "Mozilla/5.0 (compatible; ARBUpdate/1.0)"},
        )
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status == 200
    except Exception:
        try:
            # Fallback: cek ke endpoint publik yang benar-benar melayani HTTP
            with urllib.request.urlopen("http://www.google.com", timeout=timeout) as resp:
                return resp.status == 200
        except Exception:
            return False


def fetch_versi(log) -> str:
    """Ambil versi dari server (TSV/JSON); fallback ke YEAR jika gagal."""
    url = f"{VERSION_URL}?npsn={urllib.parse.quote(str(NPSN))}"
    try:
        log("Cek versi")
        req = urllib.request.Request(
            url,
            headers={
                "User-Agent": "Mozilla/5.0 (compatible; ARBUpdate/1.0)",
                "Accept": "text/tab-separated-values,application/json,text/plain,*/*",
            },
        )
        with urllib.request.urlopen(req, timeout=10) as resp:
            text = resp.read().decode("utf-8", "ignore").strip()

        data = None
        try:
            data = json.loads(text)
        except Exception:
            pass

        if isinstance(data, dict):
            for key in ("versi", "version", "v", "kode", "arb"):
                if key in data and data[key] not in (None, ""):
                    return clean_versi(str(data[key]))

        if data is not None and not isinstance(data, dict):
            return clean_versi(str(data))

        rows = []
        for line in text.splitlines():
            if line.strip():
                rows.append([c.strip() for c in re.split(r"\t|,|;", line)])

        keys = {"versi", "version", "v", "arb", "kode"}
        header_idx = None
        col = None
        for i, row in enumerate(rows):
            for j, cell in enumerate(row):
                if cell.lower() in keys:
                    header_idx, col = i, j
                    break
            if col is not None:
                break

        if header_idx is not None and len(rows) > header_idx + 1:
            data_row = rows[header_idx + 1]
            if col < len(data_row) and data_row[col]:
                return clean_versi(data_row[col])

        for row in rows:
            for cell in row:
                if re.fullmatch(r"\d{4}(?:[.\-]\d+)*", cell):
                    return clean_versi(cell)

        if text:
            m = re.search(r"\d{4}(?:[.\-]\d+)*", text)
            return clean_versi(m.group(0) if m else text[:40])

    except Exception as exc:
        log("Versi gagal")

    return str(YEAR)


def ensure_source(log):
    """Unduh source ARB dari GitHub, kembalikan (source_dir, cleanup_dir)."""
    tmp_zip = Path(tempfile.gettempdir()) / "updateARB.zip"
    tmp_extract = Path(tempfile.gettempdir()) / "updateARB_extract"

    downloaded = False
    for branch in GITHUB_BRANCHES:
        url = f"https://github.com/{GITHUB_REPO}/archive/refs/heads/{branch}.zip"
        try:
            log("Download source")
            urllib.request.urlretrieve(url, tmp_zip)
            downloaded = True
            break
        except Exception as exc:
            log("Retry...")

    if not downloaded:
        raise RuntimeError("Gagal mengunduh source dari GitHub.")

    if tmp_extract.exists():
        shutil.rmtree(tmp_extract)
    with zipfile.ZipFile(tmp_zip) as zf:
        zf.extractall(tmp_extract)

    roots = [p for p in tmp_extract.iterdir() if p.is_dir()]
    if not roots:
        raise RuntimeError("Arsip GitHub tidak berisi folder.")

    patch_dir = roots[0] / ARB_FOLDER
    if not patch_dir.exists():
        raise RuntimeError(f"Folder '{ARB_FOLDER}' tidak ditemukan dalam arsip.")

    log("Source siap")
    return patch_dir, tmp_extract


def backup(target: Path, log) -> None:
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    dest = BACKUP_DIR / target.name
    shutil.copy2(target, dest)
    log("Backup")


def is_locked(path: Path) -> bool:
    """True jika file sedang dibuka aplikasi lain (mis. Excel)."""
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


def inject(target: Path, source: Path, log) -> None:
    source_files = {}
    for p in source.rglob("*"):
        if p.is_file():
            source_files[p.relative_to(source).as_posix()] = p
    if not source_files:
        raise RuntimeError("Source kosong.")

    tmp_target = target.with_name(target.stem + ".tmp" + target.suffix)
    try:
        with zipfile.ZipFile(target, "r") as zin, zipfile.ZipFile(
            tmp_target, "w", zipfile.ZIP_DEFLATED
        ) as zout:
            for info in zin.infolist():
                if info.filename in source_files:
                    continue
                zout.writestr(info, zin.read(info))

            for arc, path in source_files.items():
                with path.open("rb") as f:
                    zout.writestr(
                        zipfile.ZipInfo(arc),
                        f.read(),
                        compress_type=zipfile.ZIP_DEFLATED,
                    )

        os.replace(tmp_target, target)
    except Exception:
        if tmp_target.exists():
            try:
                tmp_target.unlink()
            except OSError:
                pass
        raise
    log("Suntik")


def rename_hasil(target: Path, versi: str, log) -> Path:
    """Ganti prefix versi di nama file; tambahkan kalau belum ada."""
    versi = clean_versi(versi)
    base = strip_versi_prefix(target.stem)
    new_path = target.with_name(f"{versi} - {base}{target.suffix}")

    if new_path != target:
        os.replace(target, new_path)  # timpa jika nama tujuan sudah ada
    log("Rename")
    return new_path


class App:
    def __init__(self):
        self.root = TkinterDnD.Tk()
        self.root.title(f"UPDATE ARB {YEAR} - v1.0.0")
        self.root.resizable(False, False)
        self.root.configure(bg="#0F172A")

        self.events: queue.Queue[tuple[str | None, float | None]] = queue.Queue()
        self.errors: queue.Queue[str] = queue.Queue()
        self.notices: queue.Queue[str] = queue.Queue()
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
            main, text=f"UPDATE ARB {YEAR}\nv1.0.0", style="Title.TLabel",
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
            btn_frame, text="Update", style="Accent.TButton", command=self._start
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
        self.file_var.set(short_name(self.file_path.name))
        self._fit_height()
        self._log("Siap")
        self._progress(0)

    def _fit_height(self) -> None:
        """Sesuaikan tinggi jendela agar tombol Update tidak tertutup."""
        self.root.update_idletasks()
        width = max(440, self.root.winfo_width())
        self.root.geometry(f"{width}x{self.root.winfo_reqheight()}")

    def _log(self, msg: str) -> None:
        self.events.put((msg, None))

    def _progress(self, value: float) -> None:
        self.events.put((None, value))

    def _error(self, msg: str) -> None:
        self.errors.put(msg)

    def _notify(self, msg: str) -> None:
        self.notices.put(msg)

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

        while True:
            try:
                msg = self.errors.get_nowait()
            except queue.Empty:
                break
            messagebox.showerror("Gagal Update", msg)

        while True:
            try:
                msg = self.notices.get_nowait()
            except queue.Empty:
                break
            messagebox.showinfo("Update Selesai", msg, parent=self.root)

        self.root.after(100, self._poll)

    def _start(self) -> None:
        if self.running:
            return
        if self.file_path is None:
            messagebox.showwarning("Perhatian", "Pilih file dulu")
            return
        if is_locked(self.file_path):
            messagebox.showwarning("File Terbuka", LOCK_MSG)
            return
        self.running = True
        self.btn_update.config(state="disabled")
        threading.Thread(
            target=self._worker, args=(self.file_path,), daemon=True
        ).start()

    def _apply_renamed(self, path: Path) -> None:
        self.file_path = path
        self.file_var.set(short_name(path.name))
        self._fit_height()

    def _worker(self, target: Path) -> None:
        cleanup_dir = None
        try:
            self._log("Mulai")
            self._progress(5)

            if is_locked(target):
                raise FileLockedError()

            if not check_internet(self._log):
                raise RuntimeError("Tidak ada koneksi internet. Periksa jaringan dan coba lagi.")

            self._progress(10)

            versi = fetch_versi(self._log)
            self._progress(20)

            backup(target, self._log)
            self._progress(30)

            source, cleanup_dir = ensure_source(self._log)
            self._progress(55)

            inject(target, source, self._log)
            self._progress(80)

            new_path = rename_hasil(target, versi, self._log)
            self.root.after(0, lambda: self._apply_renamed(new_path))
            self._progress(95)

            self._log("Selesai")
            self._notify(
                "File berhasil di-update!\n\n"
                f"Nama file:\n{new_path.name}\n\n"
                f"Versi: {versi}\n"
                f"Backup: {BACKUP_DIR}"
            )
        except FileLockedError:
            self._log("File terbuka")
            self._error(LOCK_MSG)
        except PermissionError:
            self._log("Gagal")
            self._error(f"File tidak bisa ditulis.\n\n{LOCK_MSG}")
        except Exception as exc:
            self._log("Gagal")
            self._error(f"Update gagal:\n{exc}")
        finally:
            if cleanup_dir is not None and cleanup_dir.exists():
                shutil.rmtree(cleanup_dir)
            self._progress(100)
            self.running = False
            self.root.after(0, lambda: self.btn_update.config(state="normal"))

    def run(self) -> None:
        self.root.mainloop()


if __name__ == "__main__":
    App().run()
