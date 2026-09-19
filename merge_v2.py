import csv
import os
import re
import sys
import time
import shutil
import zipfile
import subprocess
from pathlib import Path

CSV_NAME_COLUMN = "Nama Lengkap (untuk e-certificate)"
CSV_OUTPUT_NAME = "name.csv"

print("=" * 50)
print("Python :", sys.executable)
print("Version:", sys.version)
print("=" * 50)

try:
    import pypdf
    print("pypdf version:", pypdf.__version__)
    from pypdf import PdfWriter
except Exception as e:
    print("\nIMPORT ERROR")
    print(type(e).__name__)
    print(e)
    raise

# Batch sizes
KEYNOTE_BATCH_SIZE = 10
LIBREOFFICE_BATCH_SIZE = 25


# =====================================================
# LIBREOFFICE (headless — macOS / Linux / Windows)
# =====================================================

def _find_soffice() -> str | None:
    """Locate LibreOffice soffice binary."""
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found

    candidates = [
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
    ]
    for path in candidates:
        if path.is_file():
            return str(path)
    return None


def convert_all_pptx_to_pdf_libreoffice(pptx_list, soffice: str):
    """Convert PPTX/PPT to PDF via LibreOffice headless."""
    converted_pdfs = []
    failed_files = []
    total = len(pptx_list)

    # Isolated profile avoids lock conflicts if GUI LibreOffice is open
    profile_dir = Path("_lo_profile").resolve()
    if profile_dir.exists():
        shutil.rmtree(profile_dir)
    profile_dir.mkdir()
    profile_uri = profile_dir.as_uri()

    print(f"📊 Konversi LibreOffice: {total} file (batch {LIBREOFFICE_BATCH_SIZE})")
    print(f"   🔧 soffice: {soffice}")

    try:
        for start in range(0, total, LIBREOFFICE_BATCH_SIZE):
            batch = pptx_list[start : start + LIBREOFFICE_BATCH_SIZE]
            batch_no = start // LIBREOFFICE_BATCH_SIZE + 1
            batch_total = (total + LIBREOFFICE_BATCH_SIZE - 1) // LIBREOFFICE_BATCH_SIZE
            print(f"   ⏳ Batch {batch_no}/{batch_total} ({len(batch)} file)...")

            # Group by output directory (LibreOffice --outdir is per-call)
            by_outdir: dict[Path, list[Path]] = {}
            for pptx_path in batch:
                pdf_path = pptx_path.with_suffix(".pdf")
                if pdf_path.exists():
                    pdf_path.unlink()
                by_outdir.setdefault(pptx_path.parent.resolve(), []).append(pptx_path)

            for outdir, files in by_outdir.items():
                cmd = [
                    soffice,
                    "--headless",
                    "--nologo",
                    "--nofirststartwizard",
                    f"-env:UserInstallation={profile_uri}",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(outdir),
                    *[str(p.resolve()) for p in files],
                ]
                try:
                    result = subprocess.run(
                        cmd,
                        capture_output=True,
                        text=True,
                        timeout=max(300, 30 * len(files)),
                    )
                    if result.returncode != 0:
                        err = (result.stderr or result.stdout or "").strip()
                        if err:
                            print(f"   ⚠️ LibreOffice: {err[:300]}")
                except subprocess.TimeoutExpired:
                    print(f"   ⚠️ Timeout batch {batch_no} di {outdir}")
                except Exception as e:
                    print(f"   ❌ Batch gagal: {e}")

            ok = 0
            for pptx_path in batch:
                pdf_path = pptx_path.with_suffix(".pdf")
                if pdf_path.exists() and pdf_path.stat().st_size > 0:
                    converted_pdfs.append(pdf_path)
                    ok += 1
                else:
                    failed_files.append(pptx_path.name)

            print(f"   ✅ Batch {batch_no}: {ok}/{len(batch)} berhasil")
    finally:
        try:
            shutil.rmtree(profile_dir, ignore_errors=True)
        except Exception:
            pass

    return converted_pdfs, failed_files


# =====================================================
# POWERPOINT (Windows)
# =====================================================

def start_powerpoint():
    import pythoncom
    import comtypes.client

    pythoncom.CoInitialize()

    app = comtypes.client.CreateObject("Powerpoint.Application")
    app.Visible = 0
    app.DisplayAlerts = 0

    return app


def stop_powerpoint(app):
    import pythoncom

    try:
        app.Quit()
    except Exception:
        pass

    try:
        pythoncom.CoUninitialize()
    except Exception:
        pass


def convert_all_pptx_to_pdf_windows(pptx_list):
    powerpoint = start_powerpoint()
    converted_pdfs = []
    failed_files = []
    total = len(pptx_list)

    for i, pptx_path in enumerate(pptx_list, 1):
        pdf_path = pptx_path.with_suffix(".pdf")
        abs_ppt = str(pptx_path.resolve())
        abs_pdf = str(pdf_path.resolve())
        success = False

        for attempt in range(2):
            try:
                presentation = powerpoint.Presentations.Open(
                    abs_ppt,
                    WithWindow=False,
                )
                presentation.SaveAs(abs_pdf, 32)
                presentation.Close()
                converted_pdfs.append(pdf_path)
                success = True
                break
            except Exception as e:
                print(f"   ⚠️ [{i}/{total}] Attempt {attempt + 1} gagal: {pptx_path.name}")
                print(f"      {e}")
                stop_powerpoint(powerpoint)
                time.sleep(1)
                try:
                    powerpoint = start_powerpoint()
                except Exception as e2:
                    print("   ❌ Tidak bisa restart PowerPoint")
                    print(e2)

        if success:
            if i % 10 == 0 or i == total:
                print(f"   ✅ Convert {i}/{total}")
        else:
            failed_files.append(pptx_path.name)

    stop_powerpoint(powerpoint)
    return converted_pdfs, failed_files


# =====================================================
# KEYNOTE (macOS)
# =====================================================

def _applescript_escape(path: str) -> str:
    return path.replace("\\", "\\\\").replace('"', '\\"')


def _ensure_keynote_running(timeout_sec: float = 30) -> bool:
    """Launch Keynote and wait until AppleScript can talk to it."""
    subprocess.run(["open", "-a", "Keynote"], check=False)
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        probe = subprocess.run(
            [
                "osascript",
                "-e",
                'tell application "Keynote" to get name',
            ],
            capture_output=True,
            text=True,
        )
        if probe.returncode == 0:
            return True
        time.sleep(0.5)
    return False


def _convert_keynote_batch(batch):
    """Convert a list of (pptx_path, pdf_path) via one AppleScript file."""
    lines = [
        'tell application "Keynote"',
        "  activate",
    ]

    for pptx_path, pdf_path in batch:
        ppt = _applescript_escape(str(pptx_path.resolve()))
        pdf = _applescript_escape(str(pdf_path.resolve()))
        # Hapus PDF lama agar status sukses/gagal jelas
        if pdf_path.exists():
            pdf_path.unlink()
        lines.extend(
            [
                "  try",
                f'    set pptxPath to POSIX file "{ppt}"',
                f'    set pdfPath to "{pdf}"',
                "    set theDoc to open pptxPath",
                "    delay 0.4",
                "    export theDoc to POSIX file pdfPath as PDF",
                "    close theDoc saving no",
                "  on error errMsg",
                f'    log "FAIL:{_applescript_escape(pptx_path.name)}:" & errMsg',
                "  end try",
            ]
        )

    lines.append("end tell")
    script = "\n".join(lines)

    script_path = Path("_keynote_batch.applescript")
    script_path.write_text(script, encoding="utf-8")
    try:
        return subprocess.run(
            ["osascript", str(script_path)],
            capture_output=True,
            text=True,
            timeout=max(300, 45 * len(batch)),
        )
    finally:
        try:
            script_path.unlink(missing_ok=True)
        except Exception:
            pass


def _convert_keynote_one(pptx_path: Path, pdf_path: Path) -> bool:
    """Fallback: convert a single PPTX with clearer error output."""
    if pdf_path.exists():
        pdf_path.unlink()

    ppt = _applescript_escape(str(pptx_path.resolve()))
    pdf = _applescript_escape(str(pdf_path.resolve()))
    script = f'''
tell application "Keynote"
  activate
  set pptxPath to POSIX file "{ppt}"
  set pdfPath to "{pdf}"
  set theDoc to open pptxPath
  delay 0.5
  export theDoc to POSIX file pdfPath as PDF
  close theDoc saving no
end tell
'''
    result = subprocess.run(
        ["osascript", "-e", script],
        capture_output=True,
        text=True,
        timeout=120,
    )
    if result.returncode != 0:
        err = (result.stderr or result.stdout or "").strip()
        print(f"      ⚠️ {pptx_path.name}: {err}")
        return False
    return pdf_path.exists() and pdf_path.stat().st_size > 0


def convert_all_pptx_to_pdf_macos(pptx_list):
    """Convert PPTX/PPT to PDF via Keynote — batched, with per-file retry."""
    converted_pdfs = []
    failed_files = []
    total = len(pptx_list)

    print(f"📊 Konversi Keynote: {total} file (batch {KEYNOTE_BATCH_SIZE})")
    print("   🚀 Menyalakan Keynote...")
    if not _ensure_keynote_running():
        print("   ❌ Keynote tidak bisa dijalankan. Pastikan Keynote terpasang.")
        return [], [p.name for p in pptx_list]

    pairs = [(p, p.with_suffix(".pdf")) for p in pptx_list]
    pending_retry = []

    for start in range(0, total, KEYNOTE_BATCH_SIZE):
        batch = pairs[start : start + KEYNOTE_BATCH_SIZE]
        batch_no = start // KEYNOTE_BATCH_SIZE + 1
        batch_total = (total + KEYNOTE_BATCH_SIZE - 1) // KEYNOTE_BATCH_SIZE
        print(f"   ⏳ Batch {batch_no}/{batch_total} ({len(batch)} file)...")

        try:
            result = _convert_keynote_batch(batch)
        except Exception as e:
            print(f"   ❌ Batch gagal: {e}")
            pending_retry.extend(batch)
            continue

        if result.returncode != 0:
            err = (result.stderr or result.stdout or "unknown error").strip()
            print(f"   ⚠️ AppleScript: {err[:300]}")

        ok = 0
        for pptx_path, pdf_path in batch:
            if pdf_path.exists() and pdf_path.stat().st_size > 0:
                converted_pdfs.append(pdf_path)
                ok += 1
            else:
                pending_retry.append((pptx_path, pdf_path))

        print(f"   ✅ Batch {batch_no}: {ok}/{len(batch)} berhasil")

        # Jika batch kosong total, pastikan Keynote masih hidup lalu lanjut retry
        if ok == 0:
            _ensure_keynote_running(timeout_sec=15)

    if pending_retry:
        print(f"\n   🔁 Retry satu-per-satu: {len(pending_retry)} file...")
        still_failed = []
        for i, (pptx_path, pdf_path) in enumerate(pending_retry, 1):
            if _convert_keynote_one(pptx_path, pdf_path):
                converted_pdfs.append(pdf_path)
                if i % 5 == 0 or i == len(pending_retry):
                    print(f"   ✅ Retry {i}/{len(pending_retry)}")
            else:
                still_failed.append(pptx_path.name)
        failed_files = still_failed

    return converted_pdfs, failed_files


# =====================================================
# MAIN PROCESS
# =====================================================

def _collect_files(extract_folder: Path):
    pdf_files = []
    ppt_files = []
    for file in extract_folder.rglob("*"):
        if not file.is_file():
            continue
        ext = file.suffix.lower()
        if ext == ".pdf":
            pdf_files.append(file)
        elif ext in (".pptx", ".ppt"):
            ppt_files.append(file)
    pdf_files.sort()
    ppt_files.sort()
    return pdf_files, ppt_files


def _name_from_filename(path: Path) -> str:
    """Ambil nama penerima dari nama file, mis. 'Sertifikat - Nama_.pdf'."""
    stem = path.stem.strip()
    stem = re.sub(r"^Sertifikat\s*[-–—]\s*", "", stem, flags=re.IGNORECASE)
    stem = stem.rstrip("_").strip()
    return stem or path.stem


def _write_name_csv(pdf_files, csv_path: Path):
    """Tulis name.csv sesuai urutan halaman PDF gabungan (untuk split_pdf.py)."""
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=[CSV_NAME_COLUMN])
        writer.writeheader()
        for pdf in pdf_files:
            writer.writerow({CSV_NAME_COLUMN: _name_from_filename(pdf)})


def process_zip_to_merged_pdf(
    zip_file_path,
    output_pdf_name="Sertifikat_Gabungan_Merged.pdf",
    csv_output_name=CSV_OUTPUT_NAME,
):
    extract_folder = Path("extracted_files")

    if extract_folder.exists():
        shutil.rmtree(extract_folder)
    extract_folder.mkdir()

    print(f"📦 Mengekstrak\n{zip_file_path}\n")

    with zipfile.ZipFile(zip_file_path, "r") as zip_ref:
        zip_ref.extractall(extract_folder)

    pdf_files, ppt_files = _collect_files(extract_folder)

    if ppt_files:
        soffice = _find_soffice()
        if soffice:
            converted, failed = convert_all_pptx_to_pdf_libreoffice(ppt_files, soffice)
            pdf_files.extend(converted)
        elif sys.platform == "win32":
            converted, failed = convert_all_pptx_to_pdf_windows(ppt_files)
            pdf_files.extend(converted)
        elif sys.platform == "darwin":
            print("LibreOffice tidak ditemukan — fallback ke Keynote.")
            converted, failed = convert_all_pptx_to_pdf_macos(ppt_files)
            pdf_files.extend(converted)
        else:
            print(
                "Konversi PPTX membutuhkan LibreOffice (disarankan), "
                "Windows PowerPoint, atau macOS Keynote."
            )
            return
    else:
        failed = []

    # Unique + sorted without rebuilding via set of Path (keeps order by name)
    pdf_files = sorted({p.resolve(): p for p in pdf_files}.values(), key=lambda p: p.name)

    if not pdf_files:
        print("Tidak ada PDF.")
        return

    print("\n==============================")
    print(f"Menggabungkan {len(pdf_files)} PDF")
    print("==============================")

    merger = PdfWriter()
    merged_pdfs = []
    for i, pdf in enumerate(pdf_files, 1):
        try:
            merger.append(str(pdf))
            merged_pdfs.append(pdf)
            if i % 20 == 0 or i == len(pdf_files):
                print(f"✅ Merge {i}/{len(pdf_files)}")
        except Exception as e:
            print(f"❌ Gagal merge {pdf.name}: {e}")

    merger.write(output_pdf_name)
    merger.close()

    csv_path = Path(csv_output_name)
    _write_name_csv(merged_pdfs, csv_path)

    print("\n====================================")
    print("SELESAI")
    print("====================================")
    print(f"\nOutput PDF : {Path(output_pdf_name).resolve()}")
    print(f"Output CSV : {csv_path.resolve()}")
    print(f"\nBerhasil merge : {len(merged_pdfs)}/{len(pdf_files)}")

    if failed:
        print(f"\nFile gagal ({len(failed)}):")
        for f in failed:
            print(" -", f)
    else:
        print("\nSemua PPT berhasil dikonversi.")


# =====================================================
# RUN
# =====================================================

if __name__ == "__main__":
    script_dir = Path(__file__).resolve().parent
    candidates = [
        script_dir / "sertifikat.zip",
        Path(r"C:\Users\acerp\OneDrive\Documents\code\sertif\sertifikat.zip"),
    ]

    zip_file = next((p for p in candidates if p.exists()), None)

    if zip_file:
        process_zip_to_merged_pdf(zip_file, "Sertifikat_Gabungan_Merged.pdf")
    else:
        print("ZIP tidak ditemukan. Letakkan sertifikat.zip di folder script.")
