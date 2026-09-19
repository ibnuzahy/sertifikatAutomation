import csv
import re
import os
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

from pypdf import PdfReader, PdfWriter

# ==========================================
# PENGATURAN FILE
# ==========================================
_SCRIPT_DIR = Path(__file__).resolve().parent

PDF_INPUT = _SCRIPT_DIR / "Sertifikat_Gabungan_Merged.pdf"
CSV_INPUT = _SCRIPT_DIR / "name.csv"
FOLDER_OUTPUT = _SCRIPT_DIR / "hasil_split_pdf"

KOLOM_NAMA = "Nama Lengkap (untuk e-certificate)"

# Parallel workers for writing individual PDFs
MAX_WORKERS = min(8, (os.cpu_count() or 4))

_INVALID_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def _sanitize_name(nama: str) -> str:
    nama = nama.strip()
    nama = _INVALID_CHARS.sub("_", nama)
    return "".join(
        c if c.isalnum() or c in (" ", "_", "-", ".") else "_" for c in nama
    )


def _write_page_chunk(pdf_path: str, jobs: list) -> tuple:
    """
    Worker: open PDF once, write many pages.
    jobs = [(page_index, output_path_str), ...]
    Returns (ok_count, errors)
    """
    reader = PdfReader(pdf_path)
    ok = 0
    errors = []

    for page_index, out_path in jobs:
        try:
            writer = PdfWriter()
            writer.add_page(reader.pages[page_index])
            writer.write(out_path)
            ok += 1
        except Exception as e:
            errors.append(f"{out_path}: {e}")

    return ok, errors


def _chunked(items, n_chunks):
    """Split list into n roughly equal chunks (non-empty)."""
    if not items:
        return []
    n_chunks = max(1, min(n_chunks, len(items)))
    size = (len(items) + n_chunks - 1) // n_chunks
    return [items[i : i + size] for i in range(0, len(items), size)]


def split_pdf_by_csv():
    FOLDER_OUTPUT.mkdir(exist_ok=True)

    if not PDF_INPUT.exists():
        print(f"❌ File PDF '{PDF_INPUT}' tidak ditemukan!")
        return
    if not CSV_INPUT.exists():
        print(f"❌ File CSV '{CSV_INPUT}' tidak ditemukan!")
        return

    # Baca nama dari CSV (tanpa pandas — lebih cepat & ringan)
    names = []
    with open(CSV_INPUT, newline="", encoding="utf-8-sig") as f:
        reader_csv = csv.DictReader(f)
        if KOLOM_NAMA not in (reader_csv.fieldnames or []):
            print(f"❌ Kolom '{KOLOM_NAMA}' tidak ada di CSV.")
            print(f"   Kolom tersedia: {reader_csv.fieldnames}")
            return
        for row in reader_csv:
            names.append(str(row[KOLOM_NAMA]))

    total_halaman = len(PdfReader(str(PDF_INPUT)).pages)
    total_penerima = len(names)
    count = min(total_halaman, total_penerima)

    print(f"📄 Total Halaman PDF : {total_halaman}")
    print(f"👥 Total Nama Penerima: {total_penerima}")
    print(f"⚡ Workers            : {MAX_WORKERS}")
    print(f"✂️  Akan di-split     : {count}\n")

    if total_penerima > total_halaman:
        print(
            f"⚠️ Nama di CSV lebih banyak dari halaman PDF "
            f"(sisa {total_penerima - total_halaman} dilewati).\n"
        )

    jobs = []
    for idx in range(count):
        nama_bersih = _sanitize_name(names[idx])
        out_path = FOLDER_OUTPUT / f"Sertifikat - {nama_bersih}.pdf"
        jobs.append((idx, str(out_path)))

    pdf_path_str = str(PDF_INPUT)
    done = 0
    all_errors = []

    # Sequential for small jobs (hindari overhead thread); parallel untuk batch besar
    if count <= 16:
        ok, errors = _write_page_chunk(pdf_path_str, jobs)
        done, all_errors = ok, errors
        print(f"✅ Progress: {done}/{count}")
    else:
        chunks = _chunked(jobs, MAX_WORKERS)
        with ThreadPoolExecutor(max_workers=len(chunks)) as pool:
            futures = [
                pool.submit(_write_page_chunk, pdf_path_str, chunk)
                for chunk in chunks
            ]
            for fut in as_completed(futures):
                ok, errors = fut.result()
                done += ok
                all_errors.extend(errors)
                print(f"✅ Progress: {done}/{count}")

    if all_errors:
        print(f"\n⚠️ Gagal ({len(all_errors)}):")
        for err in all_errors[:20]:
            print(" -", err)
        if len(all_errors) > 20:
            print(f" - ... dan {len(all_errors) - 20} lainnya")

    print(f"\n🎉 SELESAI! {done} file tersimpan di: {FOLDER_OUTPUT.resolve()}")


if __name__ == "__main__":
    split_pdf_by_csv()
