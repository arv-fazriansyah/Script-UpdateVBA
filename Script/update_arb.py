#!/usr/bin/env python3
"""Patch update RBK VBA (ARB 2027) ke file .xlsb.

Mengambil source ARB 2027 dari GitHub (jika belum ada), lalu menyuntikkan
file-file tersebut ke dalam .xlsb (yang merupakan arsip ZIP).
"""

from __future__ import annotations

import os
import shutil
import tempfile
import urllib.request
import zipfile
from pathlib import Path

# ============================================================
# KONFIGURASI (ubah sesuai kebutuhan)
# ============================================================
BASE_DIR = Path(__file__).resolve().parent

# Tahun (ubah ini saja untuk ganti tahun)
YEAR = 2027

# Target Excel
TARGET_PATTERN = "*.xlsb"          # pola file yang dicari
TARGET_FILE = f"ARB - BOS {YEAR}.xlsb"   # None = pakai pola di atas
OUTPUT_PREFIX = "update_"          # prefix nama file hasil

# Source (VBA + ribbon)
SOURCE_DIR = BASE_DIR / "arb" / "home"
ARB_FOLDER = f"ARB {YEAR}"

# GitHub
GITHUB_REPO = "arv-fazriansyah/updateARB"
GITHUB_BRANCHES = ["main", "master"]
DOWNLOAD_SOURCE = True             # False = pakai source lokal (tidak download)

# Backup & cleanup
BACKUP_DIR = BASE_DIR / f"BACKUP ARB {YEAR}"
BACKUP_ENABLED = True
DELETE_TEMP_AFTER = True
# ============================================================


def log(msg: str) -> None:
    print(msg)


_CLEANUP_DIR: Path | None = None


def ensure_source() -> None:
    """Pastikan SOURCE_DIR berisi ARB 2027; unduh dari GitHub jika diaktifkan."""
    global SOURCE_DIR, _CLEANUP_DIR
    marker = SOURCE_DIR / "xl" / "vbaProject.bin"

    if not DOWNLOAD_SOURCE:
        if not marker.exists():
            raise RuntimeError("DOWNLOAD_SOURCE=False tetapi source lokal tidak ditemukan.")
        log("Menggunakan source lokal (tanpa download).")
        return

    log("Mengunduh/refresh source ARB 2027 dari GitHub...")
    tmp_zip = Path(tempfile.gettempdir()) / "updateARB.zip"
    tmp_extract = Path(tempfile.gettempdir()) / "updateARB_extract"

    downloaded = False
    for branch in GITHUB_BRANCHES:
        url = f"https://github.com/{GITHUB_REPO}/archive/refs/heads/{branch}.zip"
        try:
            log(f"  Mencoba: {url}")
            urllib.request.urlretrieve(url, tmp_zip)
            downloaded = True
            break
        except Exception as exc:  # noqa: BLE001
            log(f"  Gagal ({exc}), coba branch lain...")

    if not downloaded:
        raise RuntimeError("Gagal mengunduh source dari GitHub.")

    if tmp_extract.exists():
        shutil.rmtree(tmp_extract)
    with zipfile.ZipFile(tmp_zip) as zf:
        zf.extractall(tmp_extract)

    # folder hasil extract: <repo>-<branch>
    roots = [p for p in tmp_extract.iterdir() if p.is_dir()]
    if not roots:
        raise RuntimeError("Arsip GitHub tidak berisi folder.")
    patch_dir = roots[0] / ARB_FOLDER
    if not patch_dir.exists():
        raise RuntimeError(f"Folder '{ARB_FOLDER}' tidak ditemukan dalam arsip.")

    # Gunakan folder hasil ekstrak langsung (tanpa menyalin ke arb/home)
    SOURCE_DIR = patch_dir
    _CLEANUP_DIR = tmp_extract
    log("Source ARB siap (menggunakan folder hasil ekstrak).")


def find_target() -> Path:
    if TARGET_FILE:
        path = BASE_DIR / TARGET_FILE
        if not path.exists():
            raise FileNotFoundError(f"File target tidak ditemukan: {path}")
        return path

    files = sorted(BASE_DIR.glob(TARGET_PATTERN))
    if not files:
        raise FileNotFoundError(f"Tidak ada file {TARGET_PATTERN} di {BASE_DIR}")
    if len(files) > 1:
        log(f"Peringatan: ditemukan {len(files)} file .xlsb; menggunakan yang pertama.")
    return files[0]


def backup(target: Path) -> None:
    if not BACKUP_ENABLED:
        log("Backup dinonaktifkan.")
        return
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    dest = BACKUP_DIR / target.name
    shutil.copy2(target, dest)
    log(f"Backup: {dest}")


def collect_source_files(source: Path) -> dict[str, Path]:
    result = {}
    for p in source.rglob("*"):
        if p.is_file():
            result[p.relative_to(source).as_posix()] = p
    return result


def inject(target: Path, source: Path) -> None:
    source_files = collect_source_files(source)
    if not source_files:
        raise RuntimeError("Source kosong, tidak ada file untuk diinjeksi.")

    tmp_target = target.with_name(target.stem + ".tmp" + target.suffix)

    with zipfile.ZipFile(target, "r") as zin, zipfile.ZipFile(
        tmp_target, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        # Salin entri lama, kecuali yang akan ditimpa
        for info in zin.infolist():
            if info.filename in source_files:
                continue
            zout.writestr(info, zin.read(info))

        # Tulis file source (timpa / tambah)
        for arc, path in source_files.items():
            with path.open("rb") as f:
                data = f.read()
            zi = zipfile.ZipInfo(arc)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zout.writestr(zi, data)

    # Ganti file asli dengan hasil
    os.replace(tmp_target, target)
    log(f"Inject selesai: {len(source_files)} file.")


def main() -> None:
    ensure_source()
    target = find_target()
    log(f"Target: {target.name}")

    backup(target)

    inject(target, SOURCE_DIR)

    new_name = f"{OUTPUT_PREFIX}{target.name}"
    new_path = target.with_name(new_name)
    target.rename(new_path)
    log(f"File diubah namanya menjadi: {new_name}")

    # Bersihkan folder hasil ekstrak setelah selesai
    if DELETE_TEMP_AFTER and _CLEANUP_DIR is not None and _CLEANUP_DIR.exists():
        shutil.rmtree(_CLEANUP_DIR)
        log("Folder hasil ekstrak dihapus.")

    log("Proses selesai!")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:  # noqa: BLE001
        print(f"ERROR: {exc}")
        raise SystemExit(1)