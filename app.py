# -*- coding: utf-8 -*-
"""
Website Penelitian (lokal)
- Upload PDF penelitian terdahulu (disimpan di folder "papers")
- Daftar penelitian (judul, penulis, tahun) + edit data
- Daftar pustaka APA 7 otomatis dan matriks literatur (Excel)
- Tombol "Ringkas" per penelitian dan "Buat Kesimpulan Keseluruhan"
Ringkas = abstrak asli dari PDF + data pustaka dari Crossref (DOI): tanpa AI, 0 token.
Hanya "Buat Kesimpulan Keseluruhan" yang memakai Claude Code (perintah "claude -p").
Jalankan: python app.py, lalu buka http://127.0.0.1:5000
"""
import html as html_lib
import json
import os
import re
import shutil
import subprocess
import threading
import time
import unicodedata
import uuid
from datetime import datetime
from io import BytesIO
from pathlib import Path

import markdown
from flask import (Flask, jsonify, redirect, render_template_string, request, send_file,
                   send_from_directory, url_for)
from markupsafe import Markup, escape
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pypdf import PdfReader
from werkzeug.utils import secure_filename

BASE = Path(__file__).resolve().parent
PAPERS = BASE / "papers"            # PDF asli
DATA = BASE / "data"                # data website
RINGKASAN = DATA / "ringkasan"      # hasil ringkasan per penelitian
TEKS = DATA / "teks"                # teks hasil ekstrak PDF
DB_FILE = DATA / "penelitian.json"
KESIMPULAN_FILE = DATA / "kesimpulan.md"
FOLDER_RAPI = BASE / "PDF Rapi"     # salinan PDF dengan nama: Penulis (Tahun) - Judul - Jurnal.pdf
FOLDER_LOLOS = BASE / "PDF Lolos Skrining"        # salinan PDF berstatus Disertakan
FOLDER_TIDAK = BASE / "PDF Tidak Lolos Skrining"  # salinan PDF berstatus Dikecualikan
ARSIP = BASE / "Arsip Topik"      # data topik lama (tombol "Hapus semua") disimpan di sini
EXCEL_DAFTAR = FOLDER_RAPI / "Daftar Penelitian.xlsx"   # diperbarui otomatis setiap data berubah
status_excel = {"galat": ""}
for d in (PAPERS, DATA, RINGKASAN, TEKS):
    d.mkdir(parents=True, exist_ok=True)

MAKS_KARAKTER = 180_000             # batas teks yang dikirim ke Claude
BATAS_WAKTU = 15 * 60               # detik
lock = threading.Lock()

# Claude hanya boleh membaca. Semua alat lain dimatikan.
ALAT_DILARANG = ["Bash", "PowerShell", "Edit", "Write", "NotebookEdit",
                 "WebFetch", "WebSearch", "Task", "Agent"]

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # maks 100 MB per upload


# ---------------- data ----------------
def muat_db():
    if not DB_FILE.exists():
        return []
    db = json.loads(DB_FILE.read_text(encoding="utf-8"))
    for p in db:
        # Data versi lama menyimpan JUMLAH halaman PDF (angka) di kolom "halaman".
        # Di versi ini "halaman" = rentang halaman artikel (mis. 45-60), jadi dipindahkan.
        if isinstance(p.get("halaman"), int):
            p.setdefault("jumlah_hal", p["halaman"])
            p["halaman"] = ""
    return db


def rapikan_data_lama():
    if DB_FILE.exists():
        with lock:
            simpan_db(muat_db())


def simpan_db(db):
    tmp = DB_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(db, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(DB_FILE)
    perbarui_excel(db)


def cari(db, pid):
    return next((p for p in db if p["id"] == pid), None)


def ekstrak_teks(pdf_path):
    try:
        reader = PdfReader(str(pdf_path))
        meta = reader.metadata or {}
        teks = "\n".join((hal.extract_text() or "") for hal in reader.pages)
        return teks, len(reader.pages), (meta.get("/Title") or ""), (meta.get("/Author") or "")
    except Exception:
        return "", 0, "", ""


# ---------------- claude ----------------
def cari_claude():
    path = shutil.which("claude")
    if path:
        return path
    for kandidat in (Path.home() / ".local" / "bin" / "claude.exe",
                     Path.home() / ".local" / "bin" / "claude"):
        if kandidat.exists():
            return str(kandidat)
    return None


def jalankan_claude(prompt, boleh_baca_pdf=False):
    """Menjalankan 'claude -p'. Prompt dikirim lewat stdin (aman untuk spasi & teks panjang)."""
    exe = cari_claude()
    if not exe:
        raise RuntimeError("Claude Code tidak ditemukan. Pastikan 'claude --version' bisa "
                           "dijalankan di PowerShell, lalu jalankan ulang website ini.")
    perintah = [exe, "-p", "--output-format", "text"]
    if boleh_baca_pdf:
        perintah += ["--allowedTools", "Read"]
    perintah += ["--disallowedTools", *ALAT_DILARANG]
    try:
        hasil = subprocess.run(
            perintah, input=prompt, cwd=str(PAPERS),  # Claude bekerja di folder "papers"
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=BATAS_WAKTU,
        )
    except subprocess.TimeoutExpired:
        raise RuntimeError("Claude terlalu lama merespons (lebih dari 15 menit). Coba lagi.")
    keluaran = (hasil.stdout or "").strip()
    if hasil.returncode != 0 or not keluaran:
        pesan = (hasil.stderr or hasil.stdout or "").strip()[-800:]
        petunjuk = ""
        low = pesan.lower()
        if "login" in low or "auth" in low or "api key" in low:
            petunjuk = " Sepertinya kamu belum login. Buka PowerShell, ketik 'claude', lalu login."
        elif "limit" in low or "usage" in low:
            petunjuk = " Sepertinya kuota langganan Claude sedang habis. Coba lagi nanti."
        raise RuntimeError(f"Claude gagal (kode {hasil.returncode}).{petunjuk} Detail: {pesan or 'tidak ada pesan'}")
    return keluaran


# Data bibliografi tiap penelitian: (kunci, KUNCI_META, label di form)
KOLOM = [
    ("judul", "JUDUL", "Judul"),
    ("penulis", "PENULIS", "Penulis (format APA: Sari, D. P., & Putra, A.)"),
    ("tahun", "TAHUN", "Tahun"),
    ("jenis", "JENIS", "Jenis (jurnal/skripsi/tesis/disertasi/prosiding/buku)"),
    ("jurnal", "JURNAL", "Nama jurnal / prosiding"),
    ("volume", "VOLUME", "Volume"),
    ("nomor", "NOMOR", "Nomor (issue)"),
    ("halaman", "HALAMAN", "Halaman (mis. 45-60)"),
    ("doi", "DOI", "DOI (mis. 10.1234/abcd)"),
    ("institusi", "INSTITUSI", "Institusi (untuk skripsi/tesis)"),
]
KOSONG = {"", "-", "--", "tidak disebutkan", "tidak ada", "kosong", "n/a", "na", "none", "null", "tidak diketahui"}


def bersihkan_teks(teks):
    """Decode entitas HTML (juga yang ter-escape ganda), buang tag inline, normalisasi ligatur (\ufb01 -> fi)."""
    teks = "" if teks is None else str(teks)
    for _ in range(3):
        baru = html_lib.unescape(teks)
        if baru == teks:
            break
        teks = baru
    teks = re.sub(r"<sup>\s*[\d*\u2020\u2021,\s]+\s*</sup>", "", teks, flags=re.I)   # penanda catatan kaki
    teks = re.sub(r"</?[a-zA-Z][^>]*>", "", teks)
    teks = unicodedata.normalize("NFKC", teks)
    return re.sub(r"\s+", " ", teks).strip()


def rapikan_halaman(h):
    """'483\u2013499-0' -> '483-499'; buang bagian kosong/0 di ujung."""
    h = bersihkan_teks(h).replace("\u2013", "-").replace("\u2014", "-")
    bagian = [b.strip() for b in h.split("-") if b.strip() and b.strip() != "0"]
    return "-".join(bagian[:2])


def potong(teks, n):
    """Memotong di batas kata tanpa meninggalkan tanda kurung terbuka, lalu menambah '...'."""
    teks = teks or ""
    if len(teks) <= n:
        return teks
    t = teks[:n].rsplit(" ", 1)[0].rstrip(" ,;:-.")
    if t.count("(") > t.count(")"):
        t = t[:t.rfind("(")].rstrip(" ,;:-.")
    return t + "..."


def bersih(nilai):
    nilai = bersihkan_teks(nilai)
    if nilai.startswith("(") and nilai.endswith(")") and nilai.count("(") == 1:   # "(tidak disebutkan)" -> isi placeholder
        nilai = nilai[1:-1].strip()
    return "" if nilai.lower().rstrip(".") in KOSONG else nilai


FORMAT_RINGKASAN = """Tulis ringkasan dalam BAHASA INDONESIA dengan format Markdown PERSIS seperti ini:

<<<META
JUDUL: (judul lengkap persis seperti di dokumen)
PENULIS: (format APA 7: Nama Belakang, Inisial. Pisahkan dengan koma, pakai & sebelum penulis terakhir. Contoh: Sari, D. P., Putra, A., & Wijaya, R.)
TAHUN: (tahun terbit, 4 digit)
JENIS: (salah satu: jurnal / skripsi / tesis / disertasi / prosiding / buku)
JURNAL: (nama jurnal atau prosiding, tanpa singkatan; tulis - jika bukan jurnal)
VOLUME: (angka volume; tulis - jika tidak ada)
NOMOR: (nomor/issue; tulis - jika tidak ada)
HALAMAN: (rentang halaman artikel, mis. 45-60; tulis - jika tidak ada)
DOI: (mis. 10.1234/abcd.2023.01; tulis - jika tidak ada)
INSTITUSI: (nama universitas untuk skripsi/tesis/disertasi; tulis - jika bukan)
META>>>

## Tujuan Penelitian
...

## Metode
- **Desain:** ...
- **Variabel:** (variabel bebas, terikat, dan mediator/moderator jika ada)
- **Sampel:** (jumlah, karakteristik, teknik sampling)
- **Alat ukur / ukuran:** (instrumen, skala, atau ukuran yang dipakai)
- **Analisis data:** ...

## Hasil Utama
- ... (sertakan angka statistik penting jika ada)

## Keterbatasan
- ...

Aturan: gunakan HANYA informasi dari dokumen. Jika suatu hal tidak disebutkan,
tulis "Tidak disebutkan". Jangan mengarang angka, nama alat ukur, atau hasil.
Langsung tulis ringkasannya tanpa kalimat pembuka."""


def buat_ringkasan(p):
    teks_file = TEKS / f"{p['id']}.txt"
    teks = teks_file.read_text(encoding="utf-8") if teks_file.exists() else ""
    if len(teks.strip()) >= 1500:
        prompt = ("Kamu adalah asisten penelitian akademik. Berikut teks lengkap sebuah "
                  "artikel penelitian (hasil ekstrak dari PDF).\n\n" + FORMAT_RINGKASAN +
                  "\n\n===== TEKS PENELITIAN =====\n" + teks[:MAKS_KARAKTER])
        return jalankan_claude(prompt)
    # PDF hasil scan / teks tidak terbaca: biarkan Claude membaca PDF-nya langsung (hanya baca)
    prompt = (f"Kamu adalah asisten penelitian akademik. Baca file PDF \"{p['file']}\" "
              "di folder ini (gunakan alat Read saja), lalu buat ringkasannya.\n\n" + FORMAT_RINGKASAN)
    return jalankan_claude(prompt, boleh_baca_pdf=True)


def pisah_meta(hasil):
    meta = {}
    m = re.search(r"<<<META(.*?)META>>>", hasil, re.S)
    if m:
        for baris in m.group(1).splitlines():
            if ":" in baris:
                k, v = baris.split(":", 1)
                v = v.strip()
                if v.startswith("(") and v.endswith(")") and v.count("(") == 1:   # contoh placeholder "(...)"
                    v = v[1:-1].strip()
                meta[k.strip().upper()] = v
        hasil = (hasil[:m.start()] + hasil[m.end():]).strip()
    return hasil, meta


POLA_BUTIR = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+")


def rapikan_md(md):
    """Memperbaiki Markdown buatan AI agar list terbaca Python-Markdown:
    - baris list yang langsung menempel pada paragraf diberi baris kosong di atasnya;
    - list bersarang / paragraf lanjutan yang menjorok 1-3 spasi dijadikan 4 spasi
      (jika tidak, <ol> terputus dan nomor berikutnya mulai dari list baru)."""
    hasil, dalam_list = [], False
    for b in (md or "").replace("\r\n", "\n").split("\n"):
        if not b.strip():
            hasil.append(b)
            continue
        m = POLA_BUTIR.match(b)
        menjorok = len(b) - len(b.lstrip(" "))
        if b.lstrip().startswith(("#", "|", ">")) or (menjorok == 0 and not m):
            if menjorok == 0:
                dalam_list = False
            hasil.append(b)
            continue
        if dalam_list and 0 < menjorok < 4:
            b = "    " + b.lstrip(" ")
        if m and menjorok == 0:
            sebelum = next((x for x in reversed(hasil) if x.strip()), "")
            if hasil and hasil[-1].strip() and not POLA_BUTIR.match(sebelum):
                hasil.append("")
            dalam_list = True
        hasil.append(b)
    return "\n".join(hasil)


def html(md_teks):
    return markdown.markdown(rapikan_md(md_teks), extensions=["extra", "sane_lists"])


# ---------------- daftar pustaka APA 7 ----------------
def titik(teks):
    teks = teks.strip()
    return teks if teks[-1:] in ".?!" else teks + "."


def url_doi(doi):
    doi = doi.strip()
    if not doi:
        return ""
    if doi.lower().startswith("http"):
        return doi
    doi = re.sub(r"^(doi:\s*)", "", doi, flags=re.I)
    return "https://doi.org/" + doi


NAMA_DIRI = {"islamic", "sharia", "shariah", "shari'ah", "malaysia", "malaysian", "malaysia's", "malaysia’s",
             "indonesia", "indonesian", "pakistan", "pakistani", "saudi", "arabia", "gcc", "asia", "asian", "ghana",
             "china", "china's", "chinese", "japan", "japanese", "europe", "european", "america", "american", "u.s.",
             "gulf", "muslim", "bangladesh", "qatar", "kuwait", "uae", "emirates", "jakarta", "kuala", "lumpur",
             "bursa", "morningstar", "bibit", "ipot", "fama", "french", "carhart", "sharpe", "treynor", "jensen",
             "jensen's", "dow", "jones", "oic", "ojk", "covid-19", "covid", "sukuk", "takaful",
             "january", "february", "march", "april", "june", "july", "august", "september",
             "october", "november", "december"}


KATA_KHUSUS = {"chatgpt": "ChatGPT", "ai": "AI", "gpt": "GPT", "genai": "GenAI", "efl": "EFL", "esl": "ESL",
               "stem": "STEM", "llm": "LLM", "llms": "LLMs", "iot": "IoT", "ict": "ICT"}


def judul_apa(judul):
    """Judul artikel dalam sentence case APA 7; nama diri dan akronim tetap kapital, 'covid-19' -> 'COVID-19'."""
    kata = judul.split(" ")
    panjang = [k for k in kata if len(re.sub(r"\W", "", k)) > 3]
    title_case = panjang and sum(1 for k in panjang if k[:1].isupper()) / len(panjang) >= 0.6

    def satu(k, awal):
        inti = re.sub(r"^[^\w]+|[^\w'’.-]+$", "", k).lower()
        if inti in KATA_KHUSUS:
            return re.sub(re.escape(inti), KATA_KHUSUS[inti], k, flags=re.I)
        if inti in ("covid-19", "covid"):
            return re.sub(r"(?i)covid", "COVID", k)
        if inti in NAMA_DIRI or inti.split("-")[0] in NAMA_DIRI:
            return "-".join(b[:1].upper() + b[1:] if b.lower() in NAMA_DIRI else b for b in k.split("-"))
        huruf = re.sub(r"[^A-Za-z]", "", k)
        if len(huruf) >= 2 and huruf.isupper():          # akronim: DEA, NAB, ISSI
            return k
        if not title_case:
            return k
        k2 = k.lower()
        if awal:
            m = re.search(r"[a-z]", k2)
            k2 = k2[:m.start()] + k2[m.start()].upper() + k2[m.start() + 1:] if m else k2
        return k2

    hasil, awal = [], True
    for k in kata:
        hasil.append(satu(k, awal))
        awal = k.endswith((":", "?", "!")) or k == "-"
    return " ".join(hasil)


def apa(p, format_html=True):
    """Membuat satu entri daftar pustaka APA edisi 7."""
    def miring(t):
        return f"<i>{escape(t)}</i>" if format_html else t

    def biasa(t):
        return str(escape(t)) if format_html else t

    penulis = bersih(p.get("penulis")) or "Anonim"
    tahun = bersih(p.get("tahun")) or "t.t."
    judul = judul_apa(bersih(p.get("judul"))) or p["file"]
    jenis = bersih(p.get("jenis")).lower()
    jurnal = bersih(p.get("jurnal"))
    volume, nomor = bersih(p.get("volume")), bersih(p.get("nomor"))
    halaman = rapikan_halaman(bersih(p.get("halaman"))).replace("-", "\u2013")
    institusi = bersih(p.get("institusi"))
    doi = url_doi(bersih(p.get("doi")))

    penulis = penulis if penulis.endswith(".") or penulis == "Anonim" else penulis + "."
    awal = f"{biasa(penulis)} ({biasa(tahun)}). "
    karya_akhir = {"skripsi": "Skripsi", "tesis": "Tesis", "disertasi": "Disertasi"}
    jenis_akhir = next((v for k, v in karya_akhir.items() if k in jenis), "")
    if jenis_akhir:
        ket = f"{jenis_akhir}, {institusi}" if institusi else jenis_akhir
        isi = f"{miring(judul.rstrip('.'))} [{biasa(ket)}]."
    elif jurnal:
        sumber = miring(jurnal)
        if volume:
            sumber += ", " + miring(volume)
            if nomor:
                sumber += f"({biasa(nomor)})"
        if halaman:
            sumber += ", " + biasa(halaman)
        isi = f"{biasa(titik(judul))} {sumber}."
    else:
        isi = miring(titik(judul))
    hasil = awal + isi + (f" {biasa(doi)}" if doi else "")
    return Markup(hasil) if format_html else hasil


def data_kurang(p):
    kurang = [label for kunci, label in (("penulis", "penulis"), ("tahun", "tahun"), ("judul", "judul"))
              if not bersih(p.get(kunci))]
    jenis = bersih(p.get("jenis")).lower()
    if not any(k in jenis for k in ("skripsi", "tesis", "disertasi", "buku")) and not bersih(p.get("jurnal")):
        kurang.append("nama jurnal")
    return kurang


def pustaka_layak(p):
    """False untuk entri yang tidak layak masuk daftar pustaka bersih: tanpa penulis (Anonim), tanpa judul, atau duplikat."""
    return bool(bersih(p.get("penulis")) and bersih(p.get("judul"))) and not (
        p.get("slr") == "keluar" and (p.get("alasan") or "").startswith("Duplikat"))


def pilih_pustaka(db, cakupan="slr", hanya_layak=True):
    if cakupan == "slr":
        db = [p for p in db if p.get("slr") == "masuk"]
    if hanya_layak:
        db = [p for p in db if pustaka_layak(p)]
    return urut_pustaka(db)


def urut_pustaka(db):
    return sorted(db, key=lambda p: ((bersih(p.get("penulis")) or "anonim").lower(), bersih(p.get("tahun"))))


# ---------------- matriks literatur (Excel) ----------------
def bagian_md(md):
    hasil, kini = {}, None
    for baris in (md or "").splitlines():
        m = re.match(r"^#{1,4}\s+(.*)", baris)
        if m:
            kini = m.group(1).strip().lower()
            hasil[kini] = []
        elif kini is not None:
            hasil[kini].append(baris)
    return {k: "\n".join(v).strip() for k, v in hasil.items()}


def polos(teks):
    teks = re.sub(r"\*\*(.*?)\*\*", r"\1", teks or "")
    teks = re.sub(r"^\s*[-*]\s+", "\u2022 ", teks, flags=re.M)
    return teks.strip()


def ambil(bagian, *kata):
    for judul, isi in bagian.items():
        if any(k in judul for k in kata):
            return isi
    return ""


def butir_metode(metode, nama):
    m = re.search(r"\*\*\s*" + nama + r"[^*:]*:?\s*\*\*\s*:?\s*(.+)", metode, re.I)
    return m.group(1).strip() if m else ""


KOLOM_MATRIKS = [("No", 5), ("Penulis", 24), ("Tahun", 8), ("Judul", 40), ("Jurnal / Sumber", 24),
                 ("Abstrak", 70), ("Tujuan", 40), ("Variabel", 30), ("Desain", 24), ("Sampel", 30), ("Alat Ukur", 30),
                 ("Analisis Data", 24), ("Hasil Utama", 50), ("Keterbatasan", 40),
                 ("Referensi APA 7", 50), ("File PDF", 24)]


KOLOM_DAFTAR = [("No", 5), ("Penulis", 30), ("Tahun", 8), ("Judul", 50), ("Jurnal / Sumber", 30),
                ("Volume", 8), ("Nomor", 8), ("Halaman", 11), ("DOI", 28), ("Referensi APA 7", 60),
                ("Abstrak", 80), ("File PDF (klik untuk membuka)", 45), ("Diupload", 17),
                ("Status skrining SLR", 16), ("Tahap", 20), ("Alasan dikecualikan", 30), ("Duplikat dari No.", 10),
                ("Tema", 22), ("Skor kualitas (0-10)", 11), ("Kategori kualitas", 11)]


def buat_daftar_excel(db):
    """Excel berisi satu baris per PDF yang diupload, urut sesuai waktu upload."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Daftar Penelitian"
    garis = Side(style="thin", color="C8CED8")
    kotak = Border(left=garis, right=garis, top=garis, bottom=garis)
    ws.append([k for k, _ in KOLOM_DAFTAR])
    for i, (_, lebar) in enumerate(KOLOM_DAFTAR, 1):
        sel = ws.cell(row=1, column=i)
        sel.font = Font(bold=True, color="FFFFFF")
        sel.fill = PatternFill("solid", fgColor="2557A7")
        sel.alignment = Alignment(wrap_text=True, vertical="center")
        sel.border = kotak
        ws.column_dimensions[sel.column_letter].width = lebar
    urut = sorted(db, key=lambda x: x.get("diupload", ""))
    dup = cari_duplikat(urut)
    for no, p in enumerate(urut, 1):
        f = RINGKASAN / f"{p['id']}.md"
        bag = bagian_md(f.read_text(encoding="utf-8")) if f.exists() else {}
        rapi = p.get("file_rapi") if p.get("file_rapi") and (FOLDER_RAPI / p["file_rapi"]).exists() else ""
        doi = bersih(p.get("doi"))
        baris = [no, bersih(p.get("penulis")) or "(belum ada)", bersih(p.get("tahun")),
                 bersih(p.get("judul")) or "(belum ada)", bersih(p.get("jurnal")) or bersih(p.get("institusi")),
                 bersih(p.get("volume")), bersih(p.get("nomor")), bersih(p.get("halaman")), doi,
                 apa(p, format_html=False), polos(ambil(bag, "abstrak")),
                 rapi or p["file"], (p.get("diupload") or "").replace("T", " "),
                 STATUS_SLR.get(p.get("slr", ""), "Belum disaring"),
                 TAHAP.get(p.get("tahap"), "") if p.get("slr") == "keluar" else "",
                 p.get("alasan", "") if p.get("slr") == "keluar" else "", dup.get(p["id"], ""),
                 p.get("tema", ""),
                 nilai_kualitas(p)[0] if nilai_kualitas(p)[0] is not None else "", nilai_kualitas(p)[1]]
        ws.append(baris)
        r = no + 1
        for i in range(1, len(baris) + 1):
            sel = ws.cell(row=r, column=i)
            sel.alignment = Alignment(wrap_text=True, vertical="top")
            sel.border = kotak
        link = ws.cell(row=r, column=12)
        link.hyperlink = rapi if rapi else "../papers/" + p["file"]   # alamat relatif terhadap folder Excel
        link.font = Font(color="2557A7", underline="single")
        if doi:
            sel = ws.cell(row=r, column=9)
            sel.hyperlink = url_doi(doi)
            sel.font = Font(color="2557A7", underline="single")
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    tambah_lembar_slr(wb, db)
    return wb


def perbarui_excel(db):
    """Menulis ulang 'Daftar Penelitian.xlsx'. Gagal jika file sedang dibuka di Excel."""
    try:
        FOLDER_RAPI.mkdir(exist_ok=True)
        tmp = EXCEL_DAFTAR.with_name("~simpan-daftar.xlsx")
        buat_daftar_excel(db).save(tmp)
        tmp.replace(EXCEL_DAFTAR)
        status_excel["galat"] = ""
    except PermissionError:
        status_excel["galat"] = ("Excel \"Daftar Penelitian.xlsx\" sedang dibuka, jadi belum bisa diperbarui. "
                                 "Tutup file Excel-nya, lalu klik \"Perbarui Excel\".")
    except Exception as e:
        status_excel["galat"] = f"Excel gagal diperbarui: {e}"


def buat_matriks(db):
    wb = Workbook()
    ws = wb.active
    ws.title = "Matriks Literatur"
    garis = Side(style="thin", color="C8CED8")
    kotak = Border(left=garis, right=garis, top=garis, bottom=garis)
    ws.append([k for k, _ in KOLOM_MATRIKS])
    for i, (_, lebar) in enumerate(KOLOM_MATRIKS, 1):
        sel = ws.cell(row=1, column=i)
        sel.font = Font(bold=True, color="FFFFFF")
        sel.fill = PatternFill("solid", fgColor="2557A7")
        sel.alignment = Alignment(wrap_text=True, vertical="center")
        sel.border = kotak
        ws.column_dimensions[sel.column_letter].width = lebar
    for no, p in enumerate(urut_pustaka(db), 1):
        f = RINGKASAN / f"{p['id']}.md"
        bag = bagian_md(f.read_text(encoding="utf-8")) if f.exists() else {}
        metode = ambil(bag, "metode")
        jurnal = bersih(p.get("jurnal")) or bersih(p.get("institusi"))
        baris = [
            no, bersih(p.get("penulis")), bersih(p.get("tahun")), bersih(p.get("judul")) or p["file"], jurnal,
            polos(ambil(bag, "abstrak")), polos(ambil(bag, "tujuan")), polos(butir_metode(metode, "Variabel")),
            polos(butir_metode(metode, "Desain")), polos(butir_metode(metode, "Sampel")),
            polos(butir_metode(metode, "Alat ukur")), polos(butir_metode(metode, "Analisis")),
            polos(ambil(bag, "hasil")), polos(ambil(bag, "keterbatasan")),
            apa(p, format_html=False), p["file"],
        ]
        ws.append(baris)
        for i in range(1, len(baris) + 1):
            sel = ws.cell(row=no + 1, column=i)
            sel.alignment = Alignment(wrap_text=True, vertical="top")
            sel.border = kotak
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    wb.properties.title = "Matriks Literatur"
    return wb


# ---------------- SLR: protokol, skrining, ekstraksi, PRISMA 2020 ----------------
PROTOKOL_FILE = DATA / "protokol_slr.json"
PROTOKOL_TEKS = [
    ("judul_slr", "Judul SLR"),
    ("pertanyaan", "Pertanyaan penelitian (RQ)"),
    ("database", "Database yang dicari (mis. Scopus: 120; ScienceDirect: 64; Google Scholar: 85)"),
    ("string", "String / kata kunci pencarian"),
    ("rentang", "Rentang tahun publikasi"),
    ("tanggal", "Tanggal pencarian"),
    ("inklusi", "Kriteria inklusi"),
    ("eksklusi", "Kriteria eksklusi"),
]
PROTOKOL_ANGKA = [
    ("n_identifikasi", "Rekaman dari database yang TIDAK diimpor ke bagian 7 (hasil impor dihitung otomatis)"),
    ("n_duplikat", "Duplikat dihapus di luar website (yang diimpor dideteksi otomatis)"),
    ("n_keluar_ja", "Dikecualikan dari judul/abstrak di luar website (yang diimpor dihitung otomatis)"),
]
EKSTRAKSI = [
    ("negara", "Negara / konteks"),
    ("desain", "Desain / metode"),
    ("sampel", "Sampel & periode data"),
    ("variabel", "Variabel"),
    ("analisis", "Teknik analisis"),
    ("temuan", "Temuan utama"),
    ("catatan_slr", "Catatan / relevansi dengan RQ"),
]
ALASAN = ["Duplikat", "Topik tidak relevan dengan RQ", "Bukan artikel penelitian (review/editorial/buku)",
          "Bukan jurnal peer-reviewed", "Di luar rentang tahun", "Bahasa di luar kriteria",
          "Teks lengkap tidak tersedia", "Metode/data tidak sesuai kriteria"]
KUALITAS = [
    ("q1", "Tujuan / pertanyaan penelitian dirumuskan dengan jelas"),
    ("q2", "Sampel dan periode data memadai serta dijelaskan"),
    ("q3", "Variabel, ukuran, atau instrumen tepat dan didefinisikan"),
    ("q4", "Metode analisis sesuai dan hasilnya dilaporkan lengkap"),
    ("q5", "Temuan menjawab tujuan dan keterbatasan dibahas"),
]
SKOR_KUALITAS = {"": "-", "2": "Ya (2)", "1": "Sebagian (1)", "0": "Tidak (0)"}


def nilai_kualitas(p):
    """(total, kategori) atau (None, '') jika belum dinilai semua."""
    skor = [p.get(k, "") for k, _ in KUALITAS]
    if any(s not in ("0", "1", "2") for s in skor):
        return None, ""
    total = sum(int(s) for s in skor)
    return total, ("Tinggi" if total >= 8 else "Sedang" if total >= 5 else "Rendah")


def daftar_tema(p):
    return [t.strip() for t in (p.get("tema") or "").split(",") if t.strip()]


ARAH = {"": "-", "syariah": "Syariah lebih baik", "sama": "Tidak berbeda signifikan",
        "konvensional": "Konvensional lebih baik", "campuran": "Campuran (tergantung ukuran/periode)",
        "tidak": "Tidak membandingkan langsung"}
KRISIS = {"": "-", "gfc": "Krisis keuangan global 2008", "covid": "Pandemi COVID-19",
          "keduanya": "Krisis 2008 dan COVID-19", "lain": "Krisis/pasar bearish lain", "tidak": "Tidak membahas krisis"}
SINTESIS = [("arah", "Arah temuan (syariah vs konvensional)", ARAH), ("krisis", "Konteks krisis yang diteliti", KRISIS),
            ("arah_krisis", "Arah temuan saat krisis", ARAH)]

# ---- pengaturan topik (diisi di Protokol SLR); label di atas diperbarui setiap request oleh terapkan_topik()
PROTOKOL_TOPIK = [
    ("jenis_sintesis", "Jenis sintesis arah temuan"),
    ("kelompok_a", "Kelompok A / variabel bebas (mis. Reksa dana syariah, atau Penggunaan ChatGPT)"),
    ("kelompok_b", "Kelompok B / variabel terikat (mis. Reksa dana konvensional, atau Kemampuan berpikir kritis)"),
    ("konteks_nama", "Konteks khusus yang dianalisis terpisah (opsional, mis. masa krisis, jenjang pendidikan)"),
    ("konteks_kategori", "Kategori konteks khusus (satu per baris)"),
    ("rq_utama", "RQ yang dijawab vote counting (mis. RQ1)"),
    ("rq_faktor", "RQ untuk studi pendukung / faktor terkait (mis. RQ2)"),
    ("rq_konteks", "RQ untuk konteks khusus (mis. RQ3)"),
    ("judul_faktor", "Judul subbab studi pendukung (mis. Faktor yang memengaruhi kinerja)"),
    ("pico", "Kerangka PICo/PICO untuk BAB III (opsional)"),
    ("latar_belakang", "BAB I: paragraf pembuka latar belakang (Markdown, opsional)"),
    ("manfaat", "BAB I: manfaat praktis (satu per baris, opsional)"),
    ("tinjauan_pustaka", "BAB II: landasan teori (Markdown; pakai ### untuk subjudul, opsional)"),
    ("implikasi", "BAB V: implikasi (satu per baris, opsional)"),
    ("rujukan_tambahan", "Rujukan tambahan untuk Daftar Pustaka (APA, satu per baris; *teks* = miring)"),
]
PROTOKOL_TOPIK_PANJANG = {"konteks_kategori", "pico", "latar_belakang", "manfaat", "tinjauan_pustaka", "implikasi",
                          "rujukan_tambahan"}
JENIS_SINTESIS = {"pengaruh": "Pengaruh / hubungan (positif, negatif, tidak signifikan)",
                  "perbandingan": "Perbandingan dua kelompok (A lebih baik, B lebih baik, tidak berbeda)"}
KONTEKS_LAMA = {"Krisis keuangan global 2008": "gfc", "Pandemi COVID-19": "covid",
                "Krisis 2008 dan COVID-19": "keduanya", "Krisis/pasar bearish lain": "lain"}
TOPIK = {}


def kapital(t):
    return t[:1].upper() + t[1:] if t else t


def kecil(t):
    """Huruf pertama dikecilkan, kecuali kata pertamanya nama diri/akronim (ChatGPT, COVID-19, Malaysia)."""
    if not t:
        return t
    w = t.split()[0]
    if w[1:] and not w[1:].islower() or w.lower().strip(".,:;") in NAMA_DIRI:
        return t
    return t[:1].lower() + t[1:]


def kunci_konteks(label):
    return KONTEKS_LAMA.get(label) or (re.sub(r"[^a-z0-9]+", "-", label.lower()).strip("-")[:30] or "lain")


def pendekkan(a, b):
    """('Reksa dana syariah', 'Reksa dana konvensional') -> ('syariah', 'konvensional')."""
    wa, wb = a.split(), b.split()
    i = 0
    while i < min(len(wa), len(wb)) - 1 and wa[i].lower() == wb[i].lower():
        i += 1
    return " ".join(wa[i:]), " ".join(wb[i:])


def singkat(t):
    t = kapital(t)
    return t if len(t) <= 9 else t[:7].rstrip() + "."


def terapkan_topik(prot):
    """Menyesuaikan label arah temuan, konteks khusus, dan frasa draf dengan Protokol SLR."""
    jenis = prot.get("jenis_sintesis") if prot.get("jenis_sintesis") in JENIS_SINTESIS else "pengaruh"
    a, b = (prot.get("kelompok_a") or "").strip(), (prot.get("kelompok_b") or "").strip()
    if jenis == "perbandingan":
        a, b = a or "Kelompok A", b or "Kelompok B"
        pa, pb = pendekkan(a, b)
        label = {"syariah": f"{kapital(pa)} lebih baik", "sama": "Tidak berbeda signifikan",
                 "konvensional": f"{kapital(pb)} lebih baik", "campuran": "Campuran (tergantung ukuran/periode)",
                 "tidak": "Tidak membandingkan langsung"}
        pendek = {"syariah": singkat(pa), "sama": "Sama", "konvensional": singkat(pb), "campuran": "Camp.",
                  "tidak": "Tdk band."}
        topik = {"judul_arah": f"{kecil(pa)} vs {kecil(pb)}", "frasa": f"{kecil(a)} dibandingkan {kecil(b)}",
                 "kerja": f"membandingkan {kecil(a)} dan {kecil(b)}",
                 "judul_utama": f"Perbandingan {kecil(a)} dan {kecil(b)}"}
    else:
        a, b = a or "variabel bebas", b or "variabel terikat"
        label = {"syariah": "Berpengaruh positif", "sama": "Tidak berpengaruh signifikan",
                 "konvensional": "Berpengaruh negatif", "campuran": "Campuran (tergantung ukuran/konteks)",
                 "tidak": "Tidak menguji pengaruh langsung"}
        pendek = {"syariah": "Positif", "sama": "Tdk sig.", "konvensional": "Negatif", "campuran": "Camp.",
                  "tidak": "Tdk uji"}
        topik = {"judul_arah": f"pengaruh {kecil(a)} terhadap {kecil(b)}",
                 "frasa": f"pengaruh {kecil(a)} terhadap {kecil(b)}",
                 "kerja": f"menguji pengaruh {kecil(a)} terhadap {kecil(b)}",
                 "judul_utama": f"Pengaruh {kecil(a)} terhadap {kecil(b)}"}
    ARAH.clear()
    ARAH.update({"": "-", **label})
    ARAH_SINGKAT.clear()
    ARAH_SINGKAT.update({**pendek, "belum": "Belum"})
    konteks = (prot.get("konteks_nama") or "").strip()
    kat = [x.strip() for x in (prot.get("konteks_kategori") or "").splitlines() if x.strip()]
    if konteks and not kat:
        kat = [kapital(konteks)]
    kat = [(kunci_konteks(x), x) for x in kat]
    KRISIS.clear()
    KRISIS.update({"": "-", **dict(kat), "tidak": f"Tidak membahas {kecil(konteks)}" if konteks else "Tidak relevan"})
    SINTESIS[:] = [("arah", f"Arah temuan ({topik['judul_arah']})", ARAH)] + (
        [("krisis", f"Konteks {kecil(konteks)} yang diteliti", KRISIS),
         ("arah_krisis", f"Arah temuan pada konteks {kecil(konteks)}", ARAH)] if konteks else [])
    TOPIK.clear()
    TOPIK.update(topik, jenis=jenis, a=a, b=b, konteks=konteks, kat=kat,
                 rq_utama=(prot.get("rq_utama") or "").strip(), rq_faktor=(prot.get("rq_faktor") or "").strip(),
                 rq_konteks=(prot.get("rq_konteks") or "").strip(),
                 judul_faktor=(prot.get("judul_faktor") or "").strip() or "Studi pendukung dan faktor terkait")
    return TOPIK


STATUS_SLR = {"": "Belum disaring", "ragu": "Perlu dicek", "masuk": "Disertakan", "keluar": "Dikecualikan"}
TAHAP = {"judul-abstrak": "Skrining judul/abstrak", "teks lengkap": "Penilaian teks lengkap"}


# ---------- rekaman hasil pencarian database (impor CSV/RIS) untuk skrining judul/abstrak ----------
REKAMAN_FILE = DATA / "rekaman.json"
KEPUTUSAN_JA = {"": "Belum disaring", "lolos": "Lolos (ambil teks lengkap)", "keluar": "Dikecualikan",
                "duplikat": "Duplikat"}


def muat_rekaman():
    if REKAMAN_FILE.exists():
        return json.loads(REKAMAN_FILE.read_text(encoding="utf-8"))
    return []


def simpan_rekaman(rek):
    tmp = REKAMAN_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(rek, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(REKAMAN_FILE)


def penulis_dari_daftar(nama_nama):
    """['Hasnie S.S.A.', 'Collazzo, Pablo'] -> 'Hasnie, S. S. A., & Collazzo, P.'"""
    hasil = []
    for nama in nama_nama:
        nama = " ".join(nama.split()).strip(" ;")
        if not nama:
            continue
        if "," in nama:
            belakang, depan = [x.strip() for x in nama.split(",", 1)]
        else:                                   # format Scopus lama: "Hasnie S.S.A."
            bagian = nama.split(" ")
            idx = next((i for i, b in enumerate(bagian) if i and re.fullmatch(r"(?:[A-Z]\.?-?)+", b)), None)
            if idx is None:                     # format "Nama Depan Nama Belakang" (Lens, OpenAlex)
                belakang, depan = bagian[-1], " ".join(bagian[:-1])
            else:
                belakang, depan = " ".join(bagian[:idx]), " ".join(bagian[idx:])
        hasil.append(nama_apa({"family": belakang, "given": depan}))
    return gabung_penulis(hasil)


def baca_csv(teks):
    import csv
    baris_awal = teks.split("\n", 1)[0]
    pemisah = "\t" if baris_awal.count("\t") > baris_awal.count(",") else ","
    pembaca = csv.DictReader(io_teks(teks), delimiter=pemisah)
    hasil = []
    for r in pembaca:
        r = {(k or "").strip().lower(): (v or "").strip() for k, v in r.items()}

        def kolom(*nama):
            return next((r[n] for n in nama if r.get(n)), "")
        penulis_mentah = kolom("authors", "author/s", "author full names", "author", "au", "af")
        hasil.append({
            "judul": kolom("title", "article title", "document title", "ti"),
            "penulis": penulis_dari_daftar(re.split(r";", penulis_mentah)) if penulis_mentah else "",
            "tahun": kolom("year", "publication year", "py")[:4],
            "jurnal": kolom("source title", "source", "journal", "publication title", "so"),
            "doi": kolom("doi", "di"),
            "abstrak": kolom("abstract", "ab"),
        })
    return hasil


def io_teks(teks):
    from io import StringIO
    return StringIO(teks)


def baca_ris(teks):
    hasil, kini, penulis = [], None, []
    for baris in teks.splitlines():
        m = re.match(r"^([A-Z][A-Z0-9])\s{1,2}-\s?(.*)$", baris)
        if not m:
            continue
        tag, nilai = m.group(1), m.group(2).strip()
        if tag == "TY":
            kini, penulis = {"judul": "", "penulis": "", "tahun": "", "jurnal": "", "doi": "", "abstrak": ""}, []
        elif kini is None:
            continue
        elif tag in ("AU", "A1"):
            penulis.append(nilai)
        elif tag in ("TI", "T1") and not kini["judul"]:
            kini["judul"] = nilai
        elif tag in ("PY", "Y1", "DA") and not kini["tahun"]:
            th = re.search(r"\d{4}", nilai)
            kini["tahun"] = th.group(0) if th else ""
        elif tag in ("JO", "JF", "T2", "SO", "JA") and not kini["jurnal"]:
            kini["jurnal"] = nilai
        elif tag == "DO":
            kini["doi"] = nilai
        elif tag in ("AB", "N2") and not kini["abstrak"]:
            kini["abstrak"] = nilai
        elif tag == "ER":
            kini["penulis"] = penulis_dari_daftar(penulis)
            hasil.append(kini)
            kini = None
    return hasil


def bersihkan_doi(doi):
    doi = bersihkan_teks(doi)
    doi = re.sub(r"^(https?://(dx\.)?doi\.org/|doi:\s*)", "", doi, flags=re.I)
    return doi.lower()


def kunci_artikel(p):
    kunci = []
    if bersihkan_doi(p.get("doi")):
        kunci.append("doi:" + bersihkan_doi(p.get("doi")))
    if len(kunci_judul(p.get("judul"))) > 8:
        kunci.append("judul:" + kunci_judul(p.get("judul")))
    return kunci


def impor_rekaman(daftar_baru, sumber):
    """Menambah rekaman dan menandai duplikat otomatis. Mengembalikan (jumlah, jumlah duplikat)."""
    rek = muat_rekaman()
    sudah = {}
    for r in rek:
        if r.get("keputusan") != "duplikat":
            for k in kunci_artikel(r):
                sudah.setdefault(k, r["id"])
    dup = baru = 0
    for b in daftar_baru:
        if not (b.get("judul") or b.get("doi")):
            continue
        baru += 1
        r = {"id": uuid.uuid4().hex[:10], "sumber": sumber, "keputusan": "", "alasan": "",
             "diimpor": datetime.now().isoformat(timespec="seconds"),
             **{k: bersihkan_teks(b.get(k)) for k in ("judul", "penulis", "tahun", "jurnal", "doi", "abstrak")}}
        r["judul"] = rapikan_kapital(r["judul"])
        asal = next((sudah[k] for k in kunci_artikel(r) if k in sudah), None)
        if asal:
            r["keputusan"], r["alasan"], r["duplikat_dari"] = "duplikat", "Duplikat", asal
            dup += 1
        else:
            for k in kunci_artikel(r):
                sudah.setdefault(k, r["id"])
        rek.append(r)
    simpan_rekaman(rek)
    return baru, dup


# ---------- pencarian langsung di OpenAlex (gratis, tanpa akun, 0 token) ----------
RIWAYAT_FILE = DATA / "riwayat_pencarian.json"
OPENALEX_MAKS = 2000
JENIS_OPENALEX = {"article": "Artikel jurnal", "": "Semua jenis dokumen"}


def muat_riwayat():
    if RIWAYAT_FILE.exists():
        return json.loads(RIWAYAT_FILE.read_text(encoding="utf-8"))
    return []


def catat_riwayat(database, kueri, hasil_db, diimpor, duplikat, catatan=""):
    riwayat = muat_riwayat()
    riwayat.append({"tanggal": datetime.now().strftime("%Y-%m-%d %H:%M"), "database": database, "kueri": kueri,
                    "hasil": hasil_db, "diimpor": diimpor, "duplikat": duplikat, "catatan": catatan})
    RIWAYAT_FILE.write_text(json.dumps(riwayat, ensure_ascii=False, indent=1), encoding="utf-8")


def url_openalex(kueri, cakupan, th_awal, th_akhir, jenis, halaman=1, per_halaman=200):
    import urllib.parse
    kueri = " ".join(kueri.replace("*", "").split())          # OpenAlex tidak memakai *, kata sudah di-stem
    saring = []
    if cakupan == "judul-abstrak":
        saring.append("title_and_abstract.search:" + kueri.replace(",", " "))
    if th_awal or th_akhir:
        saring.append(f"publication_year:{th_awal or 1900}-{th_akhir or datetime.now().year}")
    if jenis:
        saring.append(f"type:{jenis}")
    param = {"per-page": str(per_halaman), "page": str(halaman),   # cursor= kini butuh API key, page= tidak
             "select": "id,doi,display_name,publication_year,authorships,primary_location,abstract_inverted_index,type"}
    if cakupan != "judul-abstrak":
        param["search"] = kueri
    if saring:
        param["filter"] = ",".join(saring)
    return "https://api.openalex.org/works?" + urllib.parse.urlencode(param)


def ambil_openalex(url, coba=5):
    """OpenAlex membatasi string boolean yang rumit ke 1 permintaan/detik: tunggu lalu ulangi bila kena batas."""
    import time
    import urllib.error
    import urllib.request
    req = urllib.request.Request(url, headers={"User-Agent": "WebsitePenelitian/1.0 (lokal)"})
    for i in range(coba):
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                return json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            if e.code != 429 or i == coba - 1:
                raise
            time.sleep(1.5 * (i + 1))


def abstrak_openalex(indeks):
    if not indeks:
        return ""
    posisi = sorted((i, kata) for kata, daftar in indeks.items() for i in daftar)
    return " ".join(kata for _, kata in posisi)


def karya_ke_rekaman(w):
    sumber = ((w.get("primary_location") or {}).get("source") or {})
    return {
        "judul": bersihkan_teks(w.get("display_name")),
        "penulis": penulis_dari_daftar([(a.get("author") or {}).get("display_name", "")
                                        for a in (w.get("authorships") or [])]),
        "tahun": str(w.get("publication_year") or ""),
        "jurnal": bersihkan_teks(sumber.get("display_name")),
        "doi": bersihkan_doi(w.get("doi")),
        "abstrak": abstrak_openalex(w.get("abstract_inverted_index")),
    }


def muat_protokol():
    if PROTOKOL_FILE.exists():
        return json.loads(PROTOKOL_FILE.read_text(encoding="utf-8"))
    return {}


def angka(nilai):
    try:
        return max(int(str(nilai).strip() or 0), 0)
    except ValueError:
        return 0


def kunci_judul(judul):
    return re.sub(r"[^a-z0-9]", "", (judul or "").lower())


def cari_duplikat(db):
    """{pid: nomor urut artikel yang lebih dulu ada} untuk artikel dengan DOI atau judul yang sama."""
    pertama, hasil = {}, {}
    for no, p in enumerate(db, 1):
        kunci = [k for k in (("doi", bersih(p.get("doi")).lower()), ("judul", kunci_judul(bersih(p.get("judul")))))
                 if len(k[1]) > 8]
        asal = next((pertama[k] for k in kunci if k in pertama), None)
        if asal:
            hasil[p["id"]] = asal
        for k in kunci:
            pertama.setdefault(k, no)
    return hasil


def sumber_database(prot):
    """(sumber yang benar-benar diimpor, rencana di Protokol). Label PRISMA memakai yang diimpor."""
    impor = sorted({r.get("database", "") for r in muat_riwayat() if r.get("database")})
    return ", ".join(impor), (prot.get("database") or "").strip()


def duplikat_pdf(p):
    return p.get("slr") == "keluar" and (p.get("alasan") or "").startswith("Duplikat")


def hitung_prisma(db, prot):
    """PRISMA 2020 dua jalur:
    A = database/register: rekaman hasil impor (bagian 7) + angka manual di Protokol;
    B = metode lain: PDF yang diunggah langsung dan TIDAK cocok dengan rekaman yang lolos skrining.
    Jika angka manual di Protokol diisi, PDF yang tidak cocok dianggap berasal dari database itu (jalur A)."""
    rek = muat_rekaman()
    manual = angka(prot.get("n_identifikasi")) > 0
    kunci_lolos = {k for r in rek if r.get("keputusan") == "lolos" for k in kunci_artikel(r)}
    jalur_a, jalur_b = [], []
    for p in db:
        cocok = any(k in kunci_lolos for k in kunci_artikel(p))
        (jalur_a if cocok or manual else jalur_b).append(p)

    def ringkas_jalur(daftar):
        dup = [p for p in daftar if duplikat_pdf(p)]
        sisa = [p for p in daftar if not duplikat_pdf(p)]
        ja = [p for p in sisa if p.get("slr") == "keluar" and p.get("tahap") == "judul-abstrak"]
        dinilai = [p for p in sisa if p not in ja]
        ft = [p for p in dinilai if p.get("slr") == "keluar"]
        alasan = {}
        for p in ft:
            a = (p.get("alasan") or "Tanpa alasan").strip()
            alasan[a] = alasan.get(a, 0) + 1
        return {"semua": len(daftar), "duplikat": len(dup), "keluar_ja": len(ja), "dinilai": len(dinilai),
                "keluar_ft": len(ft), "alasan": sorted(alasan.items(), key=lambda x: -x[1]),
                "masuk": sum(1 for p in dinilai if p.get("slr") == "masuk"),
                "belum": sum(1 for p in dinilai if p.get("slr") not in ("masuk", "keluar"))}

    a, b = ringkas_jalur(jalur_a), ringkas_jalur(jalur_b)
    r_dup = sum(1 for r in rek if r.get("keputusan") == "duplikat")
    r_keluar = sum(1 for r in rek if r.get("keputusan") == "keluar")
    r_belum = sum(1 for r in rek if not r.get("keputusan"))
    n_id = angka(prot.get("n_identifikasi")) + len(rek)
    n_dup = angka(prot.get("n_duplikat")) + r_dup + (a["duplikat"] if manual else 0)
    disaring = n_id - n_dup
    keluar_ja = angka(prot.get("n_keluar_ja")) + r_keluar + (a["keluar_ja"] if manual else 0)
    dicari = disaring - keluar_ja
    lain_dicari = b["semua"] - b["duplikat"] - b["keluar_ja"]
    gabung = {}
    for x, n in a["alasan"] + b["alasan"]:
        gabung[x] = gabung.get(x, 0) + n
    peringatan = []
    belum = a["belum"] + b["belum"]
    if belum:
        peringatan.append(f"{belum} artikel belum selesai disaring (belum disertakan/dikecualikan).")
    if r_belum:
        peringatan.append(f"{r_belum} rekaman hasil impor belum disaring judul/abstraknya (bagian 7).")
    if dicari > a["dinilai"] and rek:
        peringatan.append(f"{dicari - a['dinilai']} rekaman database yang lolos skrining judul/abstrak belum ada PDF-nya, "
                          "sehingga dihitung \"tidak berhasil diperoleh\". Upload PDF-nya bila tersedia.")
    if manual and dicari < a["dinilai"]:
        peringatan.append("Angka tidak cocok: jumlah rekaman manual di Protokol SLR terlalu kecil dibanding PDF yang "
                          "diupload. Periksa isian angka di Protokol SLR.")
    if not n_id and not db:
        peringatan.append("Belum ada rekaman database maupun PDF.")
    impor, rencana = sumber_database(prot)
    if impor and rencana and not manual and any(x.strip().lower() not in impor.lower()
                                               for x in re.split(r"[;,]", rencana) if x.strip()):
        peringatan.append(f"Rekaman database berasal dari {impor}, sedangkan Protokol SLR mencantumkan {rencana}. "
                          "Impor hasil database lain di bagian 7, isi angkanya di Protokol, atau perbarui daftar database di Protokol.")
    return {"identifikasi": n_id, "duplikat": n_dup, "disaring": disaring, "keluar_ja": keluar_ja,
            "dicari": dicari, "tidak_diperoleh": max(dicari - a["dinilai"], 0), "dinilai_a": a["dinilai"],
            "keluar_ft_a": a["keluar_ft"], "alasan_a": a["alasan"], "masuk_a": a["masuk"],
            "lain_identifikasi": b["semua"], "lain_duplikat": b["duplikat"], "lain_keluar_ja": b["keluar_ja"],
            "lain_dicari": lain_dicari, "lain_dinilai": b["dinilai"], "lain_keluar_ft": b["keluar_ft"],
            "lain_alasan": b["alasan"], "masuk_b": b["masuk"], "manual": manual,
            "dinilai": a["dinilai"] + b["dinilai"], "keluar_ft": a["keluar_ft"] + b["keluar_ft"],
            "alasan": sorted(gabung.items(), key=lambda x: -x[1]),
            "masuk": a["masuk"] + b["masuk"], "belum": belum, "peringatan": peringatan,
            "sumber": (impor + (f"; {rencana} (angka manual)" if manual and rencana else "")) if impor
            else rencana}


def bungkus(teks, lebar):
    """Memecah teks jadi baris-baris dengan maksimal `lebar` karakter."""
    baris, kini = [], ""
    for kata in str(teks).split():
        if kini and len(kini) + 1 + len(kata) > lebar:
            baris.append(kini)
            kini = kata
        else:
            kini = (kini + " " + kata).strip()
    if kini:
        baris.append(kini)
    return baris or [""]


def prisma_svg(pr, prot):
    """Diagram alur PRISMA 2020 (dua jalur: database & metode lain) sebagai SVG."""
    from xml.sax.saxutils import escape as esc
    TB, PAD, JARAK = 18, 12, 40
    X_T, W_T = 20, 100
    kol = {"a": (140, 300), "as": (470, 270), "b": (780, 300), "bs": (1110, 270)}
    W = 1400
    db = pr.get("sumber") or ""
    lain = pr["lain_identifikasi"] > 0

    def alasan(daftar, total):
        return [t for x, n in daftar for t in bungkus(f"{x} (n = {n})", 44)] or [f"(n = {total})"]

    baris = [
        ("Identifikasi",
         {"a": ["Rekaman dari database/register", f"(n = {pr['identifikasi']})"] + (bungkus(db, 44) if db else []),
          "as": ["Dihapus sebelum skrining:", f"Duplikat (n = {pr['duplikat']})"],
          "b": ["Rekaman dari metode lain", "(PDF diunggah langsung)", f"(n = {pr['lain_identifikasi']})"] if lain else None,
          "bs": ["Duplikat PDF dihapus", f"(n = {pr['lain_duplikat']})"] if lain else None}),
        ("Skrining",
         {"a": ["Rekaman disaring (judul/abstrak)", f"(n = {pr['disaring']})"],
          "as": ["Rekaman dikecualikan", f"(n = {pr['keluar_ja']})"],
          "b": None, "bs": ["Dikecualikan dari judul/abstrak", f"(n = {pr['lain_keluar_ja']})"]
          if lain and pr["lain_keluar_ja"] else None}),
        ("",
         {"a": ["Laporan dicari untuk diambil", f"(n = {pr['dicari']})"],
          "as": ["Laporan tidak berhasil diperoleh", f"(n = {pr['tidak_diperoleh']})"],
          "b": ["Laporan dicari untuk diambil", f"(n = {pr['lain_dicari']})"] if lain else None,
          "bs": ["Laporan tidak berhasil diperoleh", "(n = 0)"] if lain else None}),
        ("",
         {"a": ["Laporan dinilai kelayakannya", f"(n = {pr['dinilai_a']})"],
          "as": ["Laporan dikecualikan:"] + alasan(pr["alasan_a"], pr["keluar_ft_a"]),
          "b": ["Laporan dinilai kelayakannya", f"(n = {pr['lain_dinilai']})"] if lain else None,
          "bs": (["Laporan dikecualikan:"] + alasan(pr["lain_alasan"], pr["lain_keluar_ft"])) if lain else None}),
    ]
    isi, y, posisi = [], 110, []
    for tahap, sel in baris:
        h = max(len(v) for v in sel.values() if v) * TB + 2 * PAD
        posisi.append((tahap, y, h, sel))
        y += h + JARAK
    akhir = ["Studi yang disertakan dalam tinjauan", f"(n = {pr['masuk']})"]
    if lain:
        akhir.append(f"dari database n = {pr['masuk_a']}; dari metode lain n = {pr['masuk_b']}")
    h_akhir = len(akhir) * TB + 2 * PAD
    y_akhir = y
    H = y_akhir + h_akhir + 30
    isi.append(f'<rect width="{W}" height="{H}" fill="#ffffff"/>')
    judul = prot.get("judul_slr") or "Diagram alur PRISMA 2020"
    isi.append(f'<text x="{W/2}" y="34" text-anchor="middle" font-size="16" font-weight="bold">{esc(potong(judul, 140))}</text>')

    def kotak(x, yy, w, h, teks, tebal=False, isi_warna="#ffffff"):
        isi.append(f'<rect x="{x}" y="{yy}" width="{w}" height="{h}" rx="6" fill="{isi_warna}" stroke="#1f2933" '
                   f'stroke-width="{2.2 if tebal else 1.3}"/>')
        ty = yy + PAD + 13
        for i, t in enumerate(teks):
            tb = ' font-weight="bold"' if t.startswith("(n =") else ""
            isi.append(f'<text x="{x + w/2}" y="{ty + i*TB}" text-anchor="middle" font-size="13"{tb}>{esc(t)}</text>')

    def panah(x1, y1, x2, y2):
        isi.append(f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="#1f2933" stroke-width="1.3" marker-end="url(#panah)"/>')

    # judul jalur
    kotak(kol["a"][0], 56, kol["as"][0] + kol["as"][1] - kol["a"][0], 36,
          ["Identifikasi studi melalui database dan register"], isi_warna="#e8eef9")
    if lain:
        kotak(kol["b"][0], 56, kol["bs"][0] + kol["bs"][1] - kol["b"][0], 36,
              ["Identifikasi studi melalui metode lain"], isi_warna="#f2f3f5")
    # pita tahap
    grup, i = [], 0
    while i < len(posisi):
        j = i + 1
        while j < len(posisi) and posisi[j][0] == "":
            j += 1
        grup.append((posisi[i][0], posisi[i][1], posisi[j - 1][1] + posisi[j - 1][2]))
        i = j
    grup.append(("Disertakan", y_akhir, y_akhir + h_akhir))
    for nama, y0, y1 in grup:
        isi.append(f'<rect x="{X_T}" y="{y0}" width="{W_T}" height="{y1 - y0}" rx="6" fill="#2557a7"/>')
        isi.append(f'<text x="{X_T + W_T/2}" y="{(y0 + y1)/2 + 5}" text-anchor="middle" font-size="14" '
                   f'font-weight="bold" fill="#ffffff">{esc(nama)}</text>')
    for jalur, samping in (("a", "as"), ("b", "bs")):
        utama = [(yy, h, sel) for _, yy, h, sel in posisi if sel.get(jalur)]
        for k, (yy, h, sel) in enumerate(utama):
            x, w = kol[jalur]
            kotak(x, yy, w, h, sel[jalur])
            if k + 1 < len(utama):
                panah(x + w/2, yy + h, x + w/2, utama[k + 1][0] - 4)
        for _, yy, h, sel in posisi:
            if sel.get(samping):
                xs, ws = kol[samping]
                kotak(xs, yy, ws, h, sel[samping])
                asal = sel.get(jalur)
                if asal:
                    panah(kol[jalur][0] + kol[jalur][1], yy + h/2, xs - 4, yy + h/2)
                else:   # mis. eksklusi judul/abstrak jalur B: panah dari garis vertikal jalur B
                    panah(kol[jalur][0] + kol[jalur][1]/2, yy + h/2, xs - 4, yy + h/2)
        if utama:
            x, w = kol[jalur]
            yy, h, _ = utama[-1]
            panah(x + w/2, yy + h, x + w/2, y_akhir - 4)
    x_akhir = kol["a"][0]
    w_akhir = (kol["b"][0] + kol["b"][1] - x_akhir) if lain else kol["a"][1]
    kotak(x_akhir, y_akhir, w_akhir, h_akhir, akhir, tebal=True)
    return (f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}" '
            f'font-family="Arial, Helvetica, sans-serif" fill="#1f2933">'
            '<defs><marker id="panah" markerWidth="10" markerHeight="8" refX="9" refY="4" orient="auto">'
            '<path d="M0,0 L10,4 L0,8 z" fill="#1f2933"/></marker></defs>' + "".join(isi) + "</svg>")


def statistik(db):
    pakai = [p for p in db if p.get("slr") == "masuk"] or db

    def hitung(judul, ambil_nilai, urut_kunci=False, batas=15):
        n = {}
        for p in pakai:
            for v in ambil_nilai(p):
                n[v] = n.get(v, 0) + 1
        item = sorted(n.items()) if urut_kunci else sorted(n.items(), key=lambda x: (-x[1], x[0].lower()))[:batas]
        return {"judul": judul, "item": item, "maks": max(n.values(), default=1)}

    grup = [
        hitung("Publikasi per tahun", lambda p: [bersih(p.get("tahun")) or "t.t."], urut_kunci=True),
        hitung("Jurnal / sumber terbanyak",
               lambda p: [bersih(p.get("jurnal")) or bersih(p.get("institusi")) or "(tidak diketahui)"]),
        hitung("Negara / konteks", lambda p: pecah_negara(p.get("negara"))),
        hitung("Desain / metode", lambda p: [p.get("desain").strip()] if (p.get("desain") or "").strip() else ["(belum diisi)"]),
        hitung("Tema", lambda p: daftar_tema(p) or ["(belum diberi tema)"]),
        hitung("Kualitas artikel", lambda p: [nilai_kualitas(p)[1] or "(belum dinilai)"]),
    ]
    if any(p.get("arah") for p in pakai):
        grup = [
            hitung(f"Arah temuan: {TOPIK.get('judul_arah', '')}", lambda p: [ARAH[p["arah"]] if p.get("arah") in WARNA_ARAH else "(belum diisi)"]),
            hitung(f"Arah temuan pada konteks {kecil(TOPIK.get('konteks') or '')} (hanya artikel yang membahasnya)",
                   lambda p: ([ARAH[p["arah_krisis"]] if p.get("arah_krisis") in WARNA_ARAH else BELUM_KRISIS]
                              if bahas_krisis(p) else []),
                   batas=10),
            hitung(f"Konteks {kecil(TOPIK.get('konteks') or '')} yang diteliti",
                   lambda p: [KRISIS.get(p["krisis"], p["krisis"]) if p.get("krisis") else "(belum diisi)"]),
        ] + grup
        if not TOPIK.get("konteks"):
            grup = [grup[0]] + grup[3:]
    return {"dasar": "artikel yang disertakan" if pakai is not db else "semua artikel (belum ada yang disertakan)",
            "jumlah": len(pakai), "grup": grup}


def tambah_lembar_slr(wb, db):
    """Lembar tambahan di Excel: Matriks SLR, PRISMA, Protokol, Statistik."""
    garis = Side(style="thin", color="C8CED8")
    kotak = Border(left=garis, right=garis, top=garis, bottom=garis)

    def lembar(judul, kolom, baris_baris):
        ws = wb.create_sheet(judul)
        ws.append([k for k, _ in kolom])
        for i, (_, lebar) in enumerate(kolom, 1):
            sel = ws.cell(row=1, column=i)
            sel.font = Font(bold=True, color="FFFFFF")
            sel.fill = PatternFill("solid", fgColor="2557A7")
            sel.alignment = Alignment(wrap_text=True, vertical="center")
            sel.border = kotak
            ws.column_dimensions[sel.column_letter].width = lebar
        for baris in baris_baris:
            ws.append(baris)
            for i in range(1, len(baris) + 1):
                sel = ws.cell(row=ws.max_row, column=i)
                sel.alignment = Alignment(wrap_text=True, vertical="top")
                sel.border = kotak
        ws.freeze_panes = "A2"
        return ws

    masuk = [p for p in urut_pustaka(db) if p.get("slr") == "masuk"]
    ws = lembar("Matriks SLR (disertakan)",
                [("No", 5), ("Penulis (Tahun)", 28), ("Judul", 45), ("Jurnal", 28)] +
                [(label, 32) for _, label in EKSTRAKSI] + [(label, 22) for _, label, _ in SINTESIS] + [("Tema", 22)] +
                [(f"Q{i}. {label}", 14) for i, (_, label) in enumerate(KUALITAS, 1)] +
                [("Skor kualitas (0-10)", 11), ("Kategori kualitas", 11), ("Referensi APA 7", 55)],
                [[no, f"{label_penulis(bersih(p.get('penulis'))) or 'Anonim'} ({bersih(p.get('tahun')) or 't.t.'})",
                  bersih(p.get("judul")), bersih(p.get("jurnal"))] +
                 [p.get(k, "") for k, _ in EKSTRAKSI] + [pil.get(p.get(k) or "", "") if p.get(k) else "" for k, _, pil in SINTESIS]
                 + [p.get("tema", "")] +
                 [int(p[k]) if p.get(k) in ("0", "1", "2") else "" for k, _ in KUALITAS] +
                 [nilai_kualitas(p)[0] if nilai_kualitas(p)[0] is not None else "", nilai_kualitas(p)[1],
                  apa(p, format_html=False)]
                 for no, p in enumerate(masuk, 1)])
    if not masuk:
        ws.append(["", "Belum ada artikel yang ditandai \"Disertakan\" di website."])

    pr = hitung_prisma(db, muat_protokol())
    lembar("PRISMA 2020", [("Tahap", 22), ("Keterangan", 60), ("Jumlah (n)", 12)], [
        ["Database: Identifikasi", "Rekaman dari database/register", pr["identifikasi"]],
        ["Database: Identifikasi", "Dihapus sebelum skrining (duplikat)", pr["duplikat"]],
        ["Database: Skrining", "Rekaman disaring (judul/abstrak)", pr["disaring"]],
        ["Database: Skrining", "Rekaman dikecualikan", pr["keluar_ja"]],
        ["Database: Skrining", "Laporan dicari untuk diambil (teks lengkap)", pr["dicari"]],
        ["Database: Skrining", "Laporan tidak berhasil diperoleh", pr["tidak_diperoleh"]],
        ["Database: Kelayakan", "Laporan dinilai kelayakannya", pr["dinilai_a"]],
        ["Database: Kelayakan", "Laporan dikecualikan", pr["keluar_ft_a"]],
        *[["Database: Kelayakan", f"   - {a}", n] for a, n in pr["alasan_a"]],
        ["Metode lain: Identifikasi", "PDF diunggah langsung", pr["lain_identifikasi"]],
        ["Metode lain: Identifikasi", "Duplikat PDF dihapus", pr["lain_duplikat"]],
        ["Metode lain: Skrining", "Dikecualikan dari judul/abstrak", pr["lain_keluar_ja"]],
        ["Metode lain: Kelayakan", "Laporan dinilai kelayakannya", pr["lain_dinilai"]],
        ["Metode lain: Kelayakan", "Laporan dikecualikan", pr["lain_keluar_ft"]],
        *[["Metode lain: Kelayakan", f"   - {a}", n] for a, n in pr["lain_alasan"]],
        ["Disertakan", "Studi yang disertakan dalam tinjauan", pr["masuk"]],
        ["Disertakan", "   - dari database", pr["masuk_a"]],
        ["Disertakan", "   - dari metode lain", pr["masuk_b"]],
        ["Catatan", "Belum disaring", pr["belum"]],
    ])
    prot = muat_protokol()
    lembar("Protokol SLR", [("Bagian", 40), ("Isi", 90)],
           [[label, prot.get(k, "")] for k, label in PROTOKOL_TEKS + PROTOKOL_TOPIK + PROTOKOL_ANGKA])
    st = statistik(db)
    baris_stat = [[f"Dasar perhitungan: {st['dasar']} (n = {st['jumlah']})", ""]]
    for g in st["grup"]:
        baris_stat += [["", ""], [g["judul"].upper(), "Jumlah"]] + [[k, n] for k, n in g["item"]]
    lembar("Statistik", [("Kategori", 55), ("Jumlah artikel", 16)], baris_stat)

    riwayat = muat_riwayat()
    if riwayat:
        lembar("Riwayat Pencarian",
               [("Tanggal", 17), ("Database", 18), ("String / kueri pencarian", 70), ("Hasil ditemukan", 12),
                ("Diimpor", 10), ("Duplikat otomatis", 11), ("Catatan", 40)],
               [[r["tanggal"], r["database"], r["kueri"], r["hasil"], r["diimpor"], r["duplikat"], r.get("catatan", "")]
                for r in riwayat])
    rek = muat_rekaman()
    if rek:
        lembar("Skrining Judul-Abstrak",
               [("No", 5), ("Keputusan", 16), ("Alasan", 28), ("Penulis", 30), ("Tahun", 8), ("Judul", 55),
                ("Jurnal", 30), ("DOI", 26), ("Database", 16), ("Abstrak", 80)],
               [[no, KEPUTUSAN_JA.get(r.get("keputusan", ""), ""), r.get("alasan", ""), r.get("penulis", ""),
                 r.get("tahun", ""), r.get("judul", ""), r.get("jurnal", ""), r.get("doi", ""),
                 r.get("sumber", ""), r.get("abstrak", "")] for no, r in enumerate(rek, 1)])


# ---------------- halaman ----------------
TEMPLATE = r"""
<!doctype html>
<html lang="id">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Website Penelitian</title>
<style>
  :root { --biru:#2557a7; --abu:#f4f6f9; --garis:#dde2ea; --teks:#1f2933; }
  * { box-sizing:border-box; }
  body { font-family: "Segoe UI", system-ui, sans-serif; margin:0; background:var(--abu); color:var(--teks); line-height:1.55; }
  header { background:var(--biru); color:#fff; padding:18px 28px; }
  header h1 { margin:0; font-size:22px; }
  header p { margin:4px 0 0; opacity:.85; font-size:14px; }
  main { max-width:1050px; margin:24px auto; padding:0 18px; }
  .kartu { background:#fff; border:1px solid var(--garis); border-radius:10px; padding:20px 22px; margin-bottom:20px; }
  h2 { margin-top:0; font-size:18px; }
  label { display:block; font-size:13px; font-weight:600; margin:10px 0 4px; }
  input[type=text], input[type=file] { width:100%; padding:8px 10px; border:1px solid var(--garis); border-radius:6px; font-size:14px; }
  .baris { display:grid; grid-template-columns: 2fr 2fr 1fr; gap:12px; }
  button, .tombol { background:var(--biru); color:#fff; border:0; border-radius:6px; padding:8px 14px; font-size:14px; cursor:pointer; text-decoration:none; display:inline-block; }
  button.sekunder { background:#fff; color:var(--biru); border:1px solid var(--biru); }
  button.bahaya { background:#fff; color:#b42318; border:1px solid #e4b4ae; }
  button:disabled { opacity:.55; cursor:wait; }
  table { width:100%; border-collapse:collapse; font-size:14px; }
  th, td { text-align:left; padding:10px 8px; border-bottom:1px solid var(--garis); vertical-align:top; }
  th { font-size:12px; text-transform:uppercase; color:#5b6573; letter-spacing:.03em; }
  .tabel-daftar { table-layout:fixed; }
  .tabel-daftar td { overflow-wrap:anywhere; }
  .nama-file { word-break:break-all; }
  .aksi { display:flex; flex-direction:column; gap:6px; align-items:stretch; }
  .aksi form { display:block; }
  .aksi button { width:100%; }
  .ringkasan { background:#fafbfd; border:1px solid var(--garis); border-radius:8px; padding:4px 16px; margin-top:10px; }
  .ringkasan h2 { font-size:16px; margin-top:14px; }
  .status { font-size:13px; margin-top:8px; }
  .proses { color:#9a6700; }
  .galat { color:#b42318; background:#fdecea; border:1px solid #f5c2bc; padding:10px 12px; border-radius:6px; white-space:pre-wrap; }
  .catatan { font-size:13px; color:#5b6573; }
  .kosong { color:#5b6573; font-style:italic; }
  .lencana { font-size:12px; padding:2px 8px; border-radius:20px; background:#e6f4ea; color:#1e6b34; }
  .lencana.belum { background:#eef0f3; color:#5b6573; }
  .putar { display:inline-block; width:14px; height:14px; border:2px solid #d9a400; border-top-color:transparent; border-radius:50%; animation:putar 1s linear infinite; vertical-align:-2px; margin-right:6px; }
  @keyframes putar { to { transform:rotate(360deg); } }
  .grid-edit { display:grid; grid-template-columns: 1fr 1fr; gap:0 14px; }
  .grid-edit .penuh { grid-column: 1 / -1; }
  .pustaka { background:#fafbfd; border:1px solid var(--garis); border-radius:8px; padding:10px 18px; }
  .pustaka p { padding-left:2.2em; text-indent:-2.2em; margin:10px 0; font-family: "Times New Roman", serif; font-size:15px; }
  .peringatan { font-size:12px; color:#9a6700; font-family:"Segoe UI", sans-serif; }
  .deret { display:flex; gap:8px; flex-wrap:wrap; align-items:center; margin:10px 0; }
  details summary { cursor:pointer; color:var(--biru); font-size:13px; margin-top:6px; }
  select, textarea { width:100%; padding:8px 10px; border:1px solid var(--garis); border-radius:6px; font-size:14px; font-family:inherit; background:#fff; }
  textarea { min-height:60px; resize:vertical; }
  .slr { font-size:12px; padding:2px 8px; border-radius:20px; display:inline-block; margin-top:4px; }
  .slr-masuk { background:#e6f4ea; color:#1e6b34; }
  .slr-keluar { background:#fdecea; color:#b42318; }
  .slr-ragu { background:#fff4d6; color:#9a6700; }
  .slr-belum { background:#eef0f3; color:#5b6573; }
  .saring button { background:#fff; color:var(--biru); border:1px solid var(--garis); padding:5px 12px; font-size:13px; }
  .saring button.aktif { background:var(--biru); color:#fff; border-color:var(--biru); }
  .prisma { display:grid; grid-template-columns: 110px 1fr 1fr; gap:10px 16px; align-items:stretch; margin-top:10px; }
  .prisma .tahap { background:#2557a7; color:#fff; border-radius:8px; font-size:12px; font-weight:600; display:flex; align-items:center; justify-content:center; text-align:center; padding:8px; }
  .prisma .kotak { border:1.5px solid #2557a7; border-radius:8px; padding:10px 12px; font-size:13px; background:#fff; }
  .prisma .kotak.keluar { border-color:#c9cfd8; background:#fafbfd; }
  .prisma .kotak b { font-size:15px; }
  .prisma .panah { grid-column:2; text-align:center; color:#2557a7; font-size:18px; line-height:1; margin:-6px 0; }
  .prisma .kosong-sel { grid-column:3; }
  .prisma-2 { grid-template-columns: 100px repeat(4, minmax(150px, 1fr)); min-width:820px; }
  .prisma-2.satu-jalur { grid-template-columns: 100px repeat(2, minmax(150px, 1fr)); min-width:0; }
  .prisma-2 .kepala-jalur { grid-column: span 2; background:#e8eef9; color:#2557a7; font-weight:700; font-size:12.5px; border-radius:8px; padding:8px 10px; text-align:center; }
  .prisma-2 .kepala-jalur.lain { background:#f2f3f5; color:#4a5363; }
  .prisma-2 .kotak.disertakan { grid-column: 2 / -1; border-width:2.5px; text-align:center; }
  .batang { display:grid; grid-template-columns: minmax(80px, 42%) 1fr 32px; gap:6px 10px; align-items:center; font-size:13px; }
  .batang .isi { background:linear-gradient(90deg,#4f6ef7,#7b93ff); height:14px; border-radius:7px; min-width:4px; }
  .dua-kolom { display:grid; grid-template-columns: 1fr 1fr; gap:24px; }
  @media (max-width: 760px) { .dua-kolom, .grid-edit, .baris { grid-template-columns: 1fr; } .prisma { grid-template-columns: 1fr; } .prisma .panah, .prisma .kosong-sel { grid-column:auto; } .batang { grid-template-columns: 120px 1fr 30px; } }
  /* ===== Tata letak dashboard ===== */
  :root { --biru:#4f6ef7; --abu:#f2f4f8; --garis:#e3e7ef; --teks:#263040; --samping:#1f2a44; --lebar-samping:250px; }
  body { background:var(--abu); }
  .samping { position:fixed; inset:0 auto 0 0; width:var(--lebar-samping); background:var(--samping); color:#c9d1e3; overflow-y:auto; z-index:30; transition:transform .2s; }
  .merek { display:flex; align-items:center; gap:10px; padding:18px 20px; background:#18213a; color:#fff; font-weight:700; font-size:17px; letter-spacing:.01em; }
  .merek .logo { width:34px; height:34px; border-radius:10px; background:linear-gradient(135deg,#4f6ef7,#22c1a6); display:grid; place-items:center; font-size:18px; }
  .merek small { display:block; font-weight:400; font-size:11px; color:#8f9bb8; }
  .menu-grup { font-size:11px; text-transform:uppercase; letter-spacing:.08em; color:#7d89a6; padding:18px 22px 6px; }
  .samping a { display:flex; align-items:center; gap:12px; padding:9px 22px; color:#c9d1e3; text-decoration:none; font-size:14px; border-left:3px solid transparent; }
  .samping a:hover { background:rgba(255,255,255,.05); color:#fff; }
  .samping a.aktif { background:rgba(79,110,247,.16); color:#fff; border-left-color:#4f6ef7; }
  .samping a .ik { width:20px; text-align:center; }
  .samping a .lencana-menu { margin-left:auto; font-size:11px; padding:1px 8px; border-radius:10px; background:#ff7a59; color:#fff; }
  .samping a .lencana-menu.hijau { background:#22c1a6; }
  .samping a .lencana-menu.abu { background:#3a4766; }
  .isi-utama { margin-left:var(--lebar-samping); min-height:100vh; }
  .atas { position:sticky; top:0; z-index:20; display:flex; align-items:center; gap:14px; background:#fff; color:var(--teks); border-bottom:1px solid var(--garis); padding:10px 26px; }
  .atas h1 { font-size:17px; margin:0; white-space:nowrap; }
  .atas .cari { flex:1; max-width:420px; margin-left:auto; position:relative; }
  .atas .cari input { padding-left:34px; border-radius:20px; background:var(--abu); border-color:transparent; }
  .atas .cari span { position:absolute; left:12px; top:7px; opacity:.55; }
  .atas .profil { display:flex; align-items:center; gap:8px; font-size:13px; color:#5b6573; white-space:nowrap; }
  .atas .profil b { width:32px; height:32px; border-radius:50%; background:linear-gradient(135deg,#ff7a59,#ffb36b); color:#fff; display:grid; place-items:center; }
  .tombol-menu { display:none; background:none; color:var(--teks); font-size:22px; padding:2px 6px; }
  main { max-width:1280px; margin:0 auto; padding:24px 26px; }
  .kartu { border:0; border-radius:12px; box-shadow:0 1px 3px rgba(20,30,60,.06), 0 6px 18px rgba(20,30,60,.04); scroll-margin-top:70px; }
  .kartu > h2 { font-size:17px; padding-bottom:12px; margin-bottom:14px; border-bottom:1px solid var(--garis); }
  button, .tombol { border-radius:8px; }
  .kpi { display:grid; grid-template-columns:repeat(4, 1fr); gap:20px; margin-bottom:20px; }
  .kpi a { color:#fff; text-decoration:none; border-radius:12px; overflow:hidden; box-shadow:0 6px 18px rgba(20,30,60,.10); transition:transform .15s; }
  .kpi a:hover { transform:translateY(-3px); }
  .kpi .atas-kpi { display:flex; justify-content:space-between; align-items:flex-start; padding:18px 20px 14px; }
  .kpi .angka { font-size:30px; font-weight:700; line-height:1.1; }
  .kpi .label { font-size:14px; opacity:.95; }
  .kpi .ikon { font-size:30px; opacity:.85; }
  .kpi .kaki { font-size:12px; padding:9px 20px; border-top:1px solid rgba(255,255,255,.25); background:rgba(0,0,0,.05); }
  .kpi .biru { background:linear-gradient(135deg,#4f6ef7,#7b93ff); }
  .kpi .hijau { background:linear-gradient(135deg,#17b978,#4cd99b); }
  .kpi .merah { background:linear-gradient(135deg,#ff5f6d,#ff8a80); }
  .kpi .tosca { background:linear-gradient(135deg,#0fb5c4,#3dd5d2); }
  .baris-dasbor { display:grid; grid-template-columns:2fr 1fr; gap:20px; }
  .bar-unduh { display:flex; flex-wrap:wrap; align-items:center; gap:8px; background:#fff; border:1px solid var(--garis); border-radius:12px; padding:10px 14px; margin-bottom:18px; box-shadow:0 1px 3px rgba(20,30,60,.05); }
  .bar-unduh .judul-bar { font-weight:700; font-size:13.5px; margin-right:6px; color:var(--teks); }
  .bar-unduh a { font-size:12.5px; padding:6px 11px; border-radius:8px; border:1px solid #d5dcf0; color:#2557a7; text-decoration:none; background:#f6f8fe; white-space:nowrap; }
  .bar-unduh a:hover { background:#e8eef9; }
  .bar-unduh a.utama { background:linear-gradient(90deg,#ff7a59,#ffa15c); color:#fff; border-color:transparent; font-weight:700; }
  .tumpuk { display:flex; height:26px; border-radius:8px; overflow:hidden; margin:6px 0 14px; background:#edf0f5; }
  .tumpuk div { color:#fff; font-size:12px; font-weight:700; display:flex; align-items:center; justify-content:center; }
  ul.vote { list-style:none; padding:0; margin:0; display:grid; grid-template-columns:1fr 1fr; gap:8px 18px; font-size:13px; }
  ul.vote li { display:flex; align-items:center; gap:8px; }
  ul.vote li span { margin-left:auto; color:#7b8597; white-space:nowrap; }
  ul.vote i, i.titik { display:inline-block; width:11px; height:11px; border-radius:3px; flex:none; }
  .tabel-negara { table-layout:auto !important; }
  .tabel-negara td:not(:first-child), .tabel-negara th:not(:first-child) { text-align:center; width:58px; }
  .tabel-negara th .sgk { display:block; font-size:10.5px; font-weight:600; color:#5b6474; margin-top:3px; text-transform:none; letter-spacing:0; white-space:nowrap; }
  .pilih-inline { display:flex; flex-wrap:wrap; gap:6px 20px; margin:8px 0 12px; }
  .pilih-inline label { display:flex; align-items:center; gap:6px; font-weight:400; margin:0; cursor:pointer; }
  .pilih-inline input { width:auto; margin:0; }
  @media (max-width: 700px) { ul.vote { grid-template-columns:1fr; } }
  .baris-dasbor .kartu { margin-bottom:20px; }
  .grafik { width:100%; height:auto; font-size:11px; fill:#7b8597; }
  .grafik .grid { stroke:#edf0f5; }
  .legenda { display:flex; gap:16px; font-size:12px; color:#5b6573; }
  .legenda i { display:inline-block; width:10px; height:10px; border-radius:3px; margin-right:6px; }
  .cincin { display:grid; place-items:center; margin:6px 0 4px; }
  .cincin svg { width:150px; height:150px; }
  .cincin-teks { text-align:center; font-size:13px; color:#5b6573; }
  .bilah { height:8px; background:#edf0f5; border-radius:6px; overflow:hidden; margin:6px 0 12px; }
  .bilah > div { height:100%; background:linear-gradient(90deg,#17b978,#4cd99b); }
  .tombol-oranye { display:block; text-align:center; background:linear-gradient(135deg,#ff7a59,#ffa26b); color:#fff; padding:11px; border-radius:8px; text-decoration:none; font-size:14px; margin-top:12px; }
  .tabel-kecil td, .tabel-kecil th { padding:9px 6px; font-size:13px; }
  .tabel-kecil { table-layout:fixed; } .tabel-kecil td { overflow-wrap:anywhere; }
  .tabel-kecil th:nth-child(2) { width:70px; } .tabel-kecil th:nth-child(3) { width:130px; }
  .aktivitas { list-style:none; margin:0; padding:0; }
  .aktivitas li { display:flex; gap:12px; padding:9px 0; border-bottom:1px dashed var(--garis); font-size:13px; }
  .aktivitas li:last-child { border-bottom:0; }
  .aktivitas .bulat { flex:none; width:34px; height:34px; border-radius:50%; background:#eef1fe; display:grid; place-items:center; }
  .aktivitas .judul-akt { font-weight:600; }
  .aktivitas .isi-akt { overflow-wrap:anywhere; color:#5b6573; overflow:hidden; text-overflow:ellipsis; display:-webkit-box; -webkit-line-clamp:1; -webkit-box-orient:vertical; }
  .aktivitas .waktu { color:#98a1b2; font-size:11px; }
  tr.tak-cocok { display:none !important; }
  .gulir-x { overflow-x:auto; } .tabel-daftar { min-width:720px; }
  .atas .cari input { padding:8px 14px 8px 38px !important; }
  .atas .cari span { pointer-events:none; }
  .pustaka p, .ref { overflow-wrap:anywhere; }
  .isi-utama { min-width:0; overflow-x:clip; }
  .atas .cari { min-width:200px; }
  .atas .profil span { max-width:260px; overflow:hidden; text-overflow:ellipsis; }
  .tirai { display:none; }
  @media (max-width: 1100px) { .kpi { grid-template-columns:repeat(2, 1fr); } .baris-dasbor { grid-template-columns:1fr; } .atas .profil span { display:none; } }
  @media (max-width: 860px) {
    .samping { transform:translateX(-100%); } body.menu-buka .samping { transform:none; }
    body.menu-buka .tirai { display:block; position:fixed; inset:0; background:rgba(0,0,0,.35); z-index:25; }
    .isi-utama { margin-left:0; } .tombol-menu { display:inline-block; } .atas .profil span { display:none; }
    main { padding:16px; } .kpi { grid-template-columns:1fr; }
  }
</style>
</head>
<body>
<nav class="samping" id="samping">
  <div class="merek"><div class="logo">&#128218;</div><div>Website Penelitian<small>Alat bantu SLR</small></div></div>
  <div class="menu-grup">Ringkasan</div>
  <a href="#dasbor" class="aktif"><span class="ik">&#127968;</span>Dashboard</a>
  <div class="menu-grup">Koleksi artikel</div>
  <a href="#upload"><span class="ik">&#11014;&#65039;</span>Upload PDF</a>
  <a href="#daftar"><span class="ik">&#128196;</span>Daftar Penelitian<span class="lencana-menu abu">{{ daftar|length }}</span></a>
  <a href="#kesimpulan"><span class="ik">&#128221;</span>Kesimpulan</a>
  <a href="#pustaka"><span class="ik">&#128214;</span>Daftar Pustaka</a>
  <a href="#matriks"><span class="ik">&#128202;</span>Matriks Literatur</a>
  <div class="menu-grup">Systematic Review</div>
  <a href="#protokol"><span class="ik">&#128203;</span>Protokol SLR</a>
  <a href="#skrining"><span class="ik">&#128269;</span>Pencarian &amp; Skrining{% if jumlah_ja[''] %}<span class="lencana-menu">{{ jumlah_ja[''] }}</span>{% endif %}</a>
  <a href="#prisma"><span class="ik">&#128200;</span>Diagram PRISMA<span class="lencana-menu hijau">{{ prisma.masuk }}</span></a>
  <a href="#statistik"><span class="ik">&#128209;</span>Statistik Publikasi</a>
  <div class="menu-grup">Pintasan</div>
  <a href="#" onclick="return kirimPintas('{{ url_for('buka_excel') }}')"><span class="ik">&#128215;</span>Buka Excel</a>
  <a href="#" onclick="return kirimPintas('{{ url_for('buka_folder') }}')"><span class="ik">&#128193;</span>Buka folder PDF Rapi</a>
  <a href="#" onclick="return kirimPintas('{{ url_for('buka_folder', f='lolos') }}')"><span class="ik">&#9989;</span>Folder PDF Lolos<span class="lencana-menu hijau">{{ jumlah_slr['masuk'] }}</span></a>
  <a href="#" onclick="return kirimPintas('{{ url_for('buka_folder', f='tidak') }}')"><span class="ik">&#10060;</span>Folder PDF Tidak Lolos<span class="lencana-menu">{{ jumlah_slr['keluar'] }}</span></a>
  <a href="#topik-baru"><span class="ik">&#128465;&#65039;</span>Hapus semua / topik baru</a>
</nav>
<div class="tirai" onclick="document.body.classList.remove('menu-buka')"></div>
<div class="isi-utama">
<header class="atas">
  <button class="tombol-menu" type="button" onclick="document.body.classList.toggle('menu-buka')" aria-label="Menu">&#9776;</button>
  <h1 id="judul-halaman">Dashboard</h1>
  <div class="cari"><span>&#128269;</span><input type="text" id="cari-artikel" placeholder="Cari judul, penulis, jurnal, atau tahun..." oninput="cariArtikel(this.value)"></div>
  <div class="profil"><span>{{ protokol.judul_slr[:48] if protokol.judul_slr else 'Proyek SLR' }}{% if protokol.judul_slr and protokol.judul_slr|length > 48 %}&hellip;{% endif %}</span><b>&#127891;</b></div>
</header>
<main>

{% if pesan %}<div class="kartu galat">{{ pesan }}</div>{% endif %}
{% if info %}<div class="kartu" style="background:#e6f4ea;color:#1e6b34">&#10004;&#65039; {{ info }}</div>{% endif %}

<section id="dasbor" class="kartu-bagian" style="scroll-margin-top:70px">
  <div class="bar-unduh">
    <span class="judul-bar">&#11015;&#65039; Unduh hasil penelitian</span>
    <a href="{{ url_for('unduh_paket') }}" class="utama" download>&#128230; Paket lengkap (.zip)</a>
    <a href="{{ url_for('unduh_kesimpulan_doc') }}" download title="{% if not kesimpulan_html %}Belum dibuat; file berisi petunjuk{% endif %}">Kesimpulan (.doc)</a>
    <a href="{{ url_for('unduh_kesimpulan_md') }}" download>Kesimpulan (.md)</a>
    <a href="{{ url_for('unduh_matriks') }}" download>Matriks literatur (.xlsx)</a>
    <a href="{{ url_for('unduh_pustaka', cakupan='slr', bersih=1) }}" download>Daftar pustaka SLR (.txt)</a>
    <a href="{{ url_for('unduh_draf') }}" download>Draf BAB I&ndash;V (.doc)</a>
    <a href="{{ url_for('unduh_prisma_svg', unduh=1) }}" download="Diagram-PRISMA-2020.svg">PRISMA (.svg)</a>
  </div>
  <div class="kpi">
    {% for k in dasbor.kpi %}
    <a href="{{ k.ke }}" class="{{ k.warna }}">
      <div class="atas-kpi"><div><div class="angka">{{ k.angka }}</div><div class="label">{{ k.label }}</div></div><div class="ikon">{{ k.ikon|safe }}</div></div>
      <div class="kaki">&#128339; {{ k.kaki }} &middot; {{ dasbor.jam }}</div>
    </a>
    {% endfor %}
  </div>
  <div class="baris-dasbor">
    <div class="kartu">
      <h2>Tren publikasi per tahun</h2>
      {% if dasbor.grafik %}
      <div class="legenda"><span><i style="background:#4f6ef7"></i>PDF diupload</span><span><i style="background:#ff7a59"></i>Hasil pencarian database</span></div>
      {{ dasbor.grafik }}
      {% else %}<p class="kosong">Belum ada data tahun. Upload PDF atau cari di OpenAlex dulu.</p>{% endif %}
    </div>
    <div class="kartu">
      <h2>Progres SLR</h2>
      <div class="cincin">
        <svg viewBox="0 0 120 120"><circle cx="60" cy="60" r="50" fill="none" stroke="#edf0f5" stroke-width="12"/>
          <circle cx="60" cy="60" r="50" fill="none" stroke="url(#gradasi-cincin)" stroke-width="12" stroke-linecap="round"
                  stroke-dasharray="{{ (dasbor.persen * 3.1416)|round(1) }} 314.16" transform="rotate(-90 60 60)"/>
          <defs><linearGradient id="gradasi-cincin"><stop offset="0" stop-color="#ff7a59"/><stop offset="1" stop-color="#ffb36b"/></linearGradient></defs>
          <text x="60" y="58" text-anchor="middle" font-size="24" font-weight="700" fill="#263040">{{ dasbor.persen }}%</text>
          <text x="60" y="76" text-anchor="middle" font-size="9" fill="#7b8597">teks lengkap</text></svg>
      </div>
      <div class="cincin-teks">{{ dasbor.diputuskan }} dari {{ daftar|length }} PDF sudah diputuskan</div>
      <div style="margin-top:14px;font-size:13px">Skrining judul/abstrak <span style="float:right">{{ dasbor.ja_selesai }}/{{ dasbor.ja_total }}</span></div>
      <div class="bilah"><div style="width:{{ dasbor.persen_ja }}%"></div></div>
      <a class="tombol-oranye" href="#prisma">&#128200; Lihat diagram PRISMA</a>
    </div>
  </div>
  <div class="baris-dasbor">
    <div class="kartu">
      <h2>Artikel terbaru</h2>
      {% if dasbor.terbaru %}
      <table class="tabel-kecil"><thead><tr><th>Judul</th><th>Tahun</th><th>Status SLR</th></tr></thead><tbody>
      {% for p in dasbor.terbaru %}{% set s = p.slr or '' %}
        <tr><td><b>{{ (p.judul or p.file) }}</b><br><span class="catatan">{{ (p.jurnal or '') }}</span></td><td>{{ p.tahun or 't.t.' }}</td>
            <td><span class="slr slr-{{ s or 'belum' }}">{{ status_slr[s] }}</span></td></tr>
      {% endfor %}</tbody></table>
      {% else %}<p class="kosong">Belum ada artikel.</p>{% endif %}
    </div>
    <div class="kartu">
      <h2>Aktivitas terakhir</h2>
      {% if dasbor.aktivitas %}
      <ul class="aktivitas">{% for e in dasbor.aktivitas %}
        <li><div class="bulat">{{ e.ikon|safe }}</div><div style="min-width:0"><div class="judul-akt">{{ e.judul }}</div><div class="isi-akt">{{ e.isi }}</div><div class="waktu">&#128339; {{ e.waktu }}</div></div></li>
      {% endfor %}</ul>
      {% else %}<p class="kosong">Belum ada aktivitas.</p>{% endif %}
    </div>
  </div>
  {% set v = dasbor.vote %}
  {% if v.terisi %}
  <div class="baris-dasbor">
    <div class="kartu">
      <h2>Sintesis temuan: {{ topik.judul_arah }} (vote counting)</h2>
      <p class="catatan" style="margin-top:-6px">{{ v.terisi }} dari {{ v.masuk|length }} artikel yang disertakan sudah diberi arah temuan.</p>
      <div class="tumpuk">{% for b in v.arah %}<div style="width:{{ b.persen }}%;background:{{ b.warna }}" title="{{ b.label }}: {{ b.n }}">{% if b.persen >= 8 %}{{ b.n }}{% endif %}</div>{% endfor %}</div>
      <ul class="vote">{% for b in v.arah %}
        <li><i style="background:{{ b.warna }}"></i><b>{{ b.label }}</b> <span>{{ b.n }} artikel ({{ b.persen }}%)</span></li>
      {% endfor %}</ul>
      {% if v.krisis %}
      <h3 style="margin:18px 0 8px;font-size:14px">Konteks {{ topik.konteks|lower }} ({{ v.n_krisis }} artikel membahasnya)</h3>
      <ul class="vote">{% for b in v.krisis %}
        <li><i style="background:{{ b.warna }}"></i><b>{{ b.label }}</b> <span>{{ b.n }} artikel</span></li>
      {% endfor %}</ul>
      {% endif %}
      <a class="tombol-oranye" href="{{ url_for('unduh_draf') }}">&#128221; Unduh draf BAB I&ndash;V (Word)</a>
    </div>
    <div class="kartu">
      <h2>Arah temuan per negara</h2>
      <div class="gulir-x"><table class="tabel-kecil tabel-negara"><thead><tr><th>Negara</th>
        {% for k, w in warna_arah.items() %}<th scope="col" title="{{ arah[k] }}" aria-label="{{ arah[k] }}"><i class="titik" style="background:{{ w }}" aria-hidden="true"></i><span class="sgk">{{ arah_singkat[k] }}</span></th>{% endfor %}</tr></thead><tbody>
      {% for n, baris in v.negara %}<tr><td>{{ n }}</td>{% for k in warna_arah %}<td>{{ baris[k] or '' }}</td>{% endfor %}</tr>{% endfor %}
      </tbody></table></div>
      <p class="catatan">Satu artikel multi-negara dihitung di setiap negaranya. Kolom: {% for k in warna_arah %}{{ arah_singkat[k] }} = {{ arah[k]|lower }}{{ '; ' if not loop.last else '.' }}{% endfor %}</p>
    </div>
  </div>
  {% endif %}
</section>
{% if not claude_ada %}
<div class="kartu galat">Claude Code tidak ditemukan di komputer ini. Upload dan Ringkas tetap bisa, hanya tombol "Buat Kesimpulan Keseluruhan" yang belum bisa dipakai. Pastikan perintah <b>claude --version</b> berjalan di PowerShell, lalu jalankan ulang website.</div>
{% endif %}

<div class="kartu" id="upload">
  <h2>1. Upload Penelitian (PDF)</h2>
  <form method="post" action="{{ url_for('upload') }}" enctype="multipart/form-data">
    <label>File PDF (boleh pilih beberapa sekaligus)</label>
    <input type="file" name="pdf" accept="application/pdf,.pdf" multiple required>
    <div class="baris">
      <div><label>Judul (opsional)</label><input type="text" name="judul" placeholder="Kosongkan: diisi otomatis saat diringkas"></div>
      <div><label>Penulis (opsional)</label><input type="text" name="penulis" placeholder="mis. Sari, D., & Putra, A."></div>
      <div><label>Tahun (opsional)</label><input type="text" name="tahun" placeholder="2023"></div>
    </div>
    <p class="catatan">Setelah upload, file langsung diringkas otomatis tanpa AI (beberapa detik per file, 0 token): abstrak diambil dari PDF, dan judul/penulis/tahun/jurnal diambil dari DOI lewat Crossref (perlu internet). PDF tanpa DOI: isi lewat "Edit data". Progresnya terlihat di bagian 2.</p>
    <button type="submit">Upload</button>
  </form>
</div>

<div class="kartu" id="daftar">
  <h2>2. Daftar Penelitian ({{ daftar|length }})</h2>
  {% if daftar %}
  <div class="ringkasan" style="padding:12px 16px;margin:0 0 14px">
    <div class="deret" style="margin:0">
      <button type="button" onclick="kirim('/lengkapi-pustaka', this, 'status-semua')" title="Isi judul, penulis, tahun, dan jurnal yang masih kosong: Crossref lewat DOI, lalu pencarian judul di Crossref, lalu dibaca AI dari halaman pertama PDF">&#128218; Lengkapi data pustaka otomatis{% set kurang = daftar|selectattr('perlu_pustaka')|list|length %}{% if kurang %} ({{ kurang }}){% endif %}</button>
      <button id="tombol-semua" onclick="mulaiSemua()" {% if jumlah_ringkas >= daftar|length %}disabled{% endif %}>Ringkas Semua ({{ daftar|length - jumlah_ringkas }} belum)</button>
      <button id="tombol-stop" class="bahaya" onclick="stopSemua()" style="display:none">Hentikan</button>
      <span class="catatan">Tanpa AI, 0 token, beberapa detik per penelitian. Halaman ini boleh ditutup; jendela hitam "Website Penelitian" jangan ditutup.</span>
    </div>
    <div class="status" id="status-semua"></div>
  </div>
  <div class="ringkasan" id="folder-rapi" style="padding:12px 16px;margin:0 0 14px">
    <b>&#128193; Folder PDF Rapi</b> &mdash; <span class="catatan">{{ jumlah_rapi }} dari {{ daftar|length }} PDF sudah disalin dengan nama <i>Penulis (Tahun) - Judul - Jurnal.pdf</i></span><br>
    <code class="catatan" style="word-break:break-all">{{ folder_rapi }}</code><br>
    <span class="catatan">&#128202; <b>Daftar Penelitian.xlsx</b> di folder ini otomatis bertambah satu baris setiap kali kamu upload PDF, dan ikut diperbarui saat data diringkas, diedit, atau dihapus.</span>
    {% if galat_excel %}<div class="galat" style="margin-top:8px">{{ galat_excel }}</div>{% endif %}
    <div class="deret" style="margin:8px 0 0">
      <form method="post" action="{{ url_for('buka_excel') }}"><button type="submit">&#128202; Buka Excel Daftar Penelitian</button></form>
      <form method="post" action="{{ url_for('perbarui_excel_route') }}"><button type="submit" class="sekunder">Perbarui Excel</button></form>
      <form method="post" action="{{ url_for('buka_folder') }}"><button type="submit" class="sekunder">Buka folder</button></form>
      <form method="post" action="{{ url_for('rapikan_semua') }}"><button type="submit" class="sekunder">Rapikan ulang semua</button></form>
      <span class="catatan">Otomatis setelah diringkas atau setelah "Edit data" disimpan. File asli tetap ada di website.</span>
    </div>
  </div>
  {% endif %}
  {% if not daftar %}
    <p class="kosong">Belum ada penelitian. Upload PDF di atas.</p>
  {% else %}
  <form id="form-hapus-banyak" method="post" action="{{ url_for('hapus_banyak') }}"
        onsubmit="const n = document.querySelectorAll('.pilih:checked').length; if (!n) { alert('Centang dulu file yang mau dihapus.'); return false; } return confirm('Hapus ' + n + ' penelitian yang dicentang beserta PDF dan ringkasannya? Tidak bisa dibatalkan.')"></form>
  <div class="deret">
    <label style="margin:0;font-weight:400"><input type="checkbox" onclick="document.querySelectorAll('.pilih').forEach(c => c.checked = this.checked); hitungPilih()"> Centang semua</label>
    <button class="bahaya" type="submit" form="form-hapus-banyak" id="tombol-hapus-banyak">Hapus yang dicentang (0)</button>
  </div>
  <div class="deret saring">
    <span class="catatan">Tampilkan:</span>
    <button type="button" class="aktif" data-saring="semua" onclick="saring(this)">Semua ({{ daftar|length }})</button>
    <button type="button" data-saring="" onclick="saring(this)">Belum disaring ({{ jumlah_slr[''] }})</button>
    <button type="button" data-saring="ragu" onclick="saring(this)">Perlu dicek ({{ jumlah_slr['ragu'] }})</button>
    <button type="button" data-saring="masuk" onclick="saring(this)">Disertakan ({{ jumlah_slr['masuk'] }})</button>
    <button type="button" data-saring="keluar" onclick="saring(this)">Dikecualikan ({{ jumlah_slr['keluar'] }})</button>
    {% if semua_tema %}<select id="saring-tema" onchange="terapkanSaring()" style="width:auto"><option value="">Semua tema</option>{% for t in semua_tema %}<option value="{{ t }}">Tema: {{ t }}</option>{% endfor %}</select>{% endif %}
  </div>
  <div class="gulir-x"><table class="tabel-daftar">
    <colgroup><col style="width:62px"><col><col style="width:170px"><col style="width:62px"><col style="width:112px"><col style="width:128px"></colgroup>
    <thead><tr><th>#</th><th>Judul</th><th>Penulis</th><th>Tahun</th><th>Status</th><th>Aksi</th></tr></thead>
    <tbody>
    {% for p in daftar %}
      <tr id="baris-{{ p.id }}" class="baris-p" data-slr="{{ p.slr or '' }}" data-tema="|{{ p.tema_list|join('|') }}|">
        <td><label style="margin:0;font-weight:400"><input type="checkbox" class="pilih" name="pid" value="{{ p.id }}" form="form-hapus-banyak" onchange="hitungPilih()"> {{ loop.index }}</label></td>
        <td><b>{{ p.judul or p.file }}</b><br><a class="catatan nama-file" href="{{ url_for('lihat_pdf', nama=p.file) }}" target="_blank">&#128196; {{ p.file }}</a> <span class="catatan">&middot; {{ p.jumlah_hal or "?" }} hlm</span>{% if p.file_rapi %}<br><span class="catatan nama-file">&#128193; {{ p.file_rapi }}</span>{% endif %}</td>
        <td>{{ p.penulis or '-' }}</td>
        <td>{{ p.tahun or '-' }}</td>
        <td>{% if p.ringkasan_html %}<span class="lencana">Sudah diringkas</span>{% else %}<span class="lencana belum">Belum</span>{% endif %}<br>
          <span class="slr slr-{{ p.slr or 'belum' }}" title="Status skrining SLR">{{ status_slr[p.slr or ''] }}</span>
          {% if p.id in duplikat %}<br><span class="slr slr-ragu" title="DOI atau judul sama dengan artikel lain">&#9888;&#65039; Duplikat #{{ duplikat[p.id] }}</span>{% endif %}
          {% if p.kualitas_total is not none %}<br><span class="slr slr-{{ {'Tinggi': 'masuk', 'Sedang': 'ragu', 'Rendah': 'keluar'}[p.kualitas_kat] }}" title="Skor kualitas">Q {{ p.kualitas_total }}/10</span>{% endif %}
          {% for t in p.tema_list %}<br><span class="slr slr-belum" title="Tema">#{{ t }}</span>{% endfor %}</td>
        <td class="aksi">
          <button onclick="ringkas('{{ p.id }}', this)">{{ 'Ringkas ulang' if p.ringkasan_html else 'Ringkas' }}</button>
          <form method="post" action="{{ url_for('hapus', pid=p.id) }}" onsubmit="return confirm('Hapus penelitian ini beserta PDF dan ringkasannya? Tidak bisa dibatalkan.')">
            <button class="bahaya" type="submit">&#128465; Hapus</button>
          </form>
        </td>
      </tr>
      <tr class="baris-p detail-p" data-induk="{{ p.id }}" data-slr="{{ p.slr or '' }}" data-tema="|{{ p.tema_list|join('|') }}|"><td></td><td colspan="5" style="border-bottom:2px solid var(--garis)">
        <div class="status" id="status-{{ p.id }}"></div>
        <details {% if buka == p.id %}open{% endif %}><summary><b>SLR: skrining &amp; ekstraksi data</b> &mdash; <span class="slr slr-{{ p.slr or 'belum' }}">{{ status_slr[p.slr or ''] }}</span>{% if p.slr == 'keluar' and p.alasan %} <span class="catatan">({{ p.alasan }})</span>{% endif %}</summary>
          <form method="post" action="{{ url_for('simpan_slr', pid=p.id) }}" class="ringkasan" style="padding:10px 16px 16px">
            {% if p.id in duplikat %}<p class="peringatan">&#9888;&#65039; DOI/judul sama dengan artikel #{{ duplikat[p.id] }}. Jika benar duplikat: pilih "Dikecualikan" dengan alasan "Duplikat".</p>{% endif %}
            <div class="grid-edit">
              <div><label>Keputusan skrining</label>
                <select name="slr">{% for k, v in status_slr.items() %}<option value="{{ k }}" {% if (p.slr or '') == k %}selected{% endif %}>{{ v }}</option>{% endfor %}</select></div>
              <div><label>Tahap (jika dikecualikan)</label>
                <select name="tahap">{% for k, v in tahap.items() %}<option value="{{ k }}" {% if (p.tahap or 'teks lengkap') == k %}selected{% endif %}>{{ v }}</option>{% endfor %}</select></div>
              <div class="penuh"><label>Alasan dikecualikan (pilih atau ketik sendiri)</label>
                <input type="text" name="alasan" list="daftar-alasan" value="{{ p.alasan or '' }}" placeholder="mis. Topik tidak relevan dengan RQ"></div>
              {% for k, label in ekstraksi %}
              <div class="{{ 'penuh' if k in ('temuan', 'catatan_slr') else '' }}"><label>{{ label }}</label>
                {% if k in ('temuan', 'catatan_slr') %}<textarea name="{{ k }}">{{ p[k] or '' }}</textarea>{% else %}<input type="text" name="{{ k }}" value="{{ p[k] or '' }}">{% endif %}</div>
              {% endfor %}
              {% for k, label, pilihan in sintesis %}
              <div><label>{{ label }}</label>
                <select name="{{ k }}">{% for v, t in pilihan.items() %}<option value="{{ v }}" {% if (p[k] or '') == v %}selected{% endif %}>{{ t }}</option>{% endfor %}</select></div>
              {% endfor %}
              <div class="penuh"><label>Label tema (pisahkan dengan koma)</label>
                <input type="text" name="tema" list="daftar-tema" value="{{ p.tema or '' }}" placeholder="mis. tema 1, tema 2"></div>
            </div>
            <label style="margin-top:14px">Penilaian kualitas artikel{% if p.kualitas_total is not none %} &mdash; <span class="slr slr-{{ {'Tinggi': 'masuk', 'Sedang': 'ragu', 'Rendah': 'keluar'}[p.kualitas_kat] }}">skor {{ p.kualitas_total }}/10 &middot; {{ p.kualitas_kat }}</span>{% endif %}</label>
            <div class="grid-edit">
              {% for k, label in kualitas %}
              <div><span class="catatan">{{ loop.index }}. {{ label }}</span>
                <select name="{{ k }}">{% for v, t in skor_kualitas.items() %}<option value="{{ v }}" {% if (p[k] or '') == v %}selected{% endif %}>{{ t }}</option>{% endfor %}</select></div>
              {% endfor %}
            </div>
            <p class="catatan">Skor 8&ndash;10 = Tinggi, 5&ndash;7 = Sedang, 0&ndash;4 = Rendah. Isi ekstraksi data dari PDF aslinya (abstrak saja biasanya tidak cukup). Semua masuk ke Excel lembar "Matriks SLR".</p>
            <button type="submit">Simpan SLR</button>
          </form>
        </details>
        {% if p.ringkasan_html %}
          <details><summary>Lihat ringkasan</summary><div class="ringkasan">{{ p.ringkasan_html|safe }}</div></details>
        {% endif %}
        <details><summary>Edit data (untuk daftar pustaka){% if p.kurang %} &mdash; <span class="peringatan">belum ada: {{ p.kurang|join(', ') }}</span>{% endif %}</summary>
          <form method="post" action="{{ url_for('edit', pid=p.id) }}" class="ringkasan" style="padding:10px 16px 16px">
            <div class="grid-edit">
            {% for kunci, _, label in kolom %}
              <div class="{{ 'penuh' if kunci in ('judul', 'penulis') else '' }}"><label>{{ label }}</label>
              <input type="text" name="{{ kunci }}" value="{{ p[kunci] or '' }}"></div>
            {% endfor %}
            </div>
            <p class="catatan">Data yang kamu ubah sendiri tidak akan ditimpa saat "Ringkas ulang".</p>
            <button type="submit">Simpan</button>
          </form>
        </details>
      </td></tr>
    {% endfor %}
    </tbody>
  </table></div>
  <datalist id="daftar-alasan">{% for a in alasan_umum %}<option value="{{ a }}">{% endfor %}</datalist>
  <datalist id="daftar-tema">{% for t in semua_tema %}<option value="{{ t }}">{% endfor %}</datalist>
  {% endif %}
</div>

<div class="kartu" id="kesimpulan">
  <h2>3. Kesimpulan Keseluruhan</h2>
  <p class="catatan">Menyintesis penelitian menjadi gambaran umum, tabel perbandingan, jawaban pertanyaan penelitian, persamaan, perbedaan, research gap, dan saran. Topik dan pertanyaan penelitian diambil dari <a href="#protokol">Protokol SLR</a>. <b>&#9888;&#65039; Tombol ini memakai Claude (kuota/token langganan).</b></p>
  <div class="pilih-inline">
    <label><input type="radio" name="cakupan-kesimpulan" value="disertakan" {% if jumlah_slr['masuk'] %}checked{% else %}disabled{% endif %}> Hanya yang <b>Disertakan dalam SLR</b> ({{ jumlah_slr['masuk'] }})</label>
    <label><input type="radio" name="cakupan-kesimpulan" value="semua" {% if not jumlah_slr['masuk'] %}checked{% endif %}> Semua yang sudah diringkas ({{ jumlah_ringkas }} dari {{ daftar|length }})</label>
  </div>
  <button onclick="kesimpulan(this)" {% if jumlah_ringkas < 1 or not claude_ada %}disabled{% endif %}>Buat Kesimpulan Keseluruhan</button>
  <div class="status" id="status-kesimpulan"></div>
  {% if kesimpulan_html %}
    <p class="catatan">Terakhir dibuat: {{ kesimpulan_waktu }}{% if kesimpulan_info %} &middot; dasar: {{ 'artikel Disertakan' if kesimpulan_info.cakupan == 'disertakan' else 'semua yang diringkas' }} ({{ kesimpulan_info.jumlah }} artikel){% endif %}</p>
    <div class="ringkasan">{{ kesimpulan_html|safe }}</div>
  {% endif %}
</div>

<div class="kartu" id="pustaka">
  <h2>4. Daftar Pustaka (APA 7)</h2>
  {% if not pustaka %}
    <p class="kosong">Belum ada penelitian.</p>
  {% else %}
  <p class="catatan">Diurutkan menurut abjad nama penulis. Data diambil otomatis saat "Ringkas"; perbaiki lewat "Edit data" di daftar penelitian.</p>
  <div class="pilih-inline">
    <label><input type="radio" name="cakupan-pustaka" value="slr" onchange="saringPustaka()" {% if jumlah_slr['masuk'] %}checked{% else %}disabled{% endif %}> Hanya yang lolos SLR ({{ jumlah_slr['masuk'] }})</label>
    <label><input type="radio" name="cakupan-pustaka" value="semua" onchange="saringPustaka()" {% if not jumlah_slr['masuk'] %}checked{% endif %}> Semua PDF ({{ pustaka|length }})</label>
    <label><input type="checkbox" id="pustaka-bersih" onchange="saringPustaka()" checked> Sembunyikan entri bermasalah (Anonim / tanpa judul / duplikat)</label>
  </div>
  <div class="deret">
    <button onclick="salinPustaka(this)">Salin <span id="jumlah-pustaka"></span> entri (siap tempel ke Word)</button>
    <a class="tombol" id="unduh-pustaka" style="background:#fff;color:var(--biru);border:1px solid var(--biru)" href="{{ url_for('unduh_pustaka') }}">Unduh .txt</a>
    <span class="catatan" id="status-salin"></span>
  </div>
  <div class="pustaka" id="daftar-pustaka">
    {% for p in pustaka %}
      <p data-slr="{{ p.slr or '' }}" data-layak="{{ 1 if p.layak else 0 }}"><span class="ref">{{ p.apa }}</span>{% if not p.layak %} <span class="peringatan">({% if p.slr == 'keluar' and (p.alasan or '').startswith('Duplikat') %}duplikat{% else %}entri bermasalah{% endif %})</span>{% endif %}{% if p.kurang %} <span class="peringatan">(belum ada: {{ p.kurang|join(', ') }})</span>{% endif %}</p>
    {% endfor %}
  </div>
  {% endif %}
</div>

<div class="kartu" id="matriks">
  <h2>5. Matriks Literatur (Excel)</h2>
  <p class="catatan">Tabel perbandingan semua penelitian: penulis, tahun, judul, jurnal, tujuan, variabel, desain, sampel, alat ukur, analisis, hasil, keterbatasan, dan referensi APA. Penelitian yang belum diringkas hanya berisi data judul/penulis.</p>
  {% if daftar %}
    <a class="tombol" href="{{ url_for('unduh_matriks') }}">&#11015;&#65039; Unduh Matriks Literatur (.xlsx)</a>
    <a class="tombol" style="background:#fff;color:var(--biru);border:1px solid var(--biru)" href="{{ url_for('unduh_draf') }}">&#128221; Unduh draf BAB I&ndash;V (Word)</a>
  {% else %}
    <p class="kosong">Belum ada penelitian.</p>
  {% endif %}
</div>

<div class="kartu" id="protokol">
  <h2>6. Protokol SLR</h2>
  <p class="catatan">Isi sebelum mulai menyaring. Angka di bawah dipakai untuk menghitung diagram PRISMA. Semua isian masuk ke Excel lembar "Protokol SLR".</p>
  <form method="post" action="{{ url_for('simpan_protokol') }}">
    <div class="grid-edit">
    {% for k, label in protokol_teks %}
      <div class="{{ 'penuh' if k in ('judul_slr', 'pertanyaan', 'string', 'inklusi', 'eksklusi') else '' }}"><label>{{ label }}</label>
      {% if k in ('pertanyaan', 'inklusi', 'eksklusi', 'string') %}<textarea name="{{ k }}">{{ protokol[k] or '' }}</textarea>{% else %}<input type="text" name="{{ k }}" value="{{ protokol[k] or '' }}">{% endif %}</div>
    {% endfor %}
    {% for k, label in protokol_angka %}
      <div class="penuh"><label>{{ label }}</label><input type="text" inputmode="numeric" name="{{ k }}" value="{{ protokol[k] or '' }}" placeholder="0"></div>
    {% endfor %}
    </div>
    <details style="margin:14px 0" {% if not protokol.kelompok_a %}open{% endif %}>
      <summary><b>Pengaturan topik untuk sintesis dan draf BAB I&ndash;V</b> <span class="catatan">&mdash; label arah temuan, konteks khusus, dan teks draf mengikuti isian ini</span></summary>
      <div class="grid-edit" style="margin-top:10px">
      {% for k, label in protokol_topik %}
        <div class="{{ 'penuh' if k in protokol_topik_panjang else '' }}"><label>{{ label }}</label>
        {% if k == 'jenis_sintesis' %}<select name="{{ k }}">{% for v, t in jenis_sintesis.items() %}<option value="{{ v }}" {% if (protokol[k] or 'pengaruh') == v %}selected{% endif %}>{{ t }}</option>{% endfor %}</select>
        {% elif k in protokol_topik_panjang %}<textarea name="{{ k }}" {% if k in ('latar_belakang', 'tinjauan_pustaka') %}style="min-height:140px"{% endif %}>{{ protokol[k] or '' }}</textarea>
        {% else %}<input type="text" name="{{ k }}" value="{{ protokol[k] or '' }}">{% endif %}</div>
      {% endfor %}
      </div>
      <p class="catatan">Pilihan arah temuan saat ini: {% for k in warna_arah %}<b>{{ arah[k] }}</b>{{ ', ' if not loop.last else '.' }}{% endfor %}
        Data yang sudah diisi tidak hilang bila pengaturan ini diubah; hanya labelnya yang ikut berubah.</p>
    </details>
    <p class="catatan">Paling mudah: impor hasil pencarian di bagian 7, maka ketiga angka di atas boleh dikosongkan (semua terhitung otomatis). Isi angka di atas hanya untuk database yang hasilnya tidak bisa diekspor, mis. Google Scholar biasa: ditemukan 85 &rarr; 5 duplikat &rarr; 70 dikecualikan dari judul/abstrak.</p>
    <button type="submit">Simpan Protokol</button>
  </form>
</div>

<div class="kartu" id="skrining">
  <h2>7. Impor Hasil Pencarian &amp; Skrining Judul/Abstrak</h2>
  <p class="catatan">Ekspor hasil pencarian dari database lalu impor di sini, supaya skrining judul/abstrak dilakukan di website dan angka PRISMA tahap awal terhitung otomatis.
    <b>Scopus:</b> Export &rarr; CSV (centang Citation information + Abstract). <b>ScienceDirect / Emerald / Google Scholar (lewat Publish or Perish) / Zotero / Mendeley:</b> Export &rarr; RIS. <b>Web of Science:</b> Export &rarr; Tab delimited file atau RIS.</p>
  <div class="ringkasan" style="padding:12px 16px;margin:12px 0">
    <b>&#128269; A. Cari langsung di OpenAlex</b> <span class="catatan">&mdash; database ilmiah terbuka (250+ juta karya), gratis, tanpa akun, 0 token. Hasil langsung masuk ke daftar skrining di bawah.</span>
    <form method="post" action="{{ url_for('openalex_impor') }}" id="form-openalex" onsubmit="return konfirmasiOpenalex(this)">
      <label>String pencarian (boleh pakai AND, OR, NOT, tanda kutip "...", dan kurung)</label>
      <textarea name="kueri" required>{{ protokol.string or '' }}</textarea>
      <div class="baris" style="grid-template-columns: 2fr 1fr 1fr 1.4fr">
        <div><label>Cari di</label><select name="cakupan"><option value="judul-abstrak">Judul + abstrak (disarankan, setara TITLE-ABS-KEY)</option><option value="semua">Judul + abstrak + teks lengkap (hasil jauh lebih banyak)</option></select></div>
        <div><label>Tahun dari</label><input type="text" name="th_awal" value="{{ th_awal }}" placeholder="2000"></div>
        <div><label>sampai</label><input type="text" name="th_akhir" value="{{ th_akhir }}" placeholder="2026"></div>
        <div><label>Jenis</label><select name="jenis">{% for k, v in jenis_openalex.items() %}<option value="{{ k }}">{{ v }}</option>{% endfor %}</select></div>
      </div>
      <div class="deret">
        <button type="button" class="sekunder" onclick="cekOpenalex(this)">Cek jumlah hasil</button>
        <button type="submit">Cari &amp; impor ke daftar skrining</button>
        <span class="catatan">Tanda * dibuang otomatis (OpenAlex sudah mencocokkan bentuk kata). Maksimal {{ openalex_maks }} hasil per pencarian.</span>
      </div>
      <div id="hasil-cek-openalex" class="catatan"></div>
    </form>
  </div>
  <b>&#128193; B. Impor file dari database lain</b>
  <form method="post" action="{{ url_for('impor') }}" enctype="multipart/form-data">
    <div class="baris" style="grid-template-columns: 2fr 1fr auto; align-items:end">
      <div><label>File CSV / RIS / TXT (boleh beberapa)</label><input type="file" name="berkas" accept=".csv,.ris,.txt,.nbib" multiple required></div>
      <div><label>Dari database</label><input type="text" name="sumber" list="daftar-db" placeholder="mis. Lens.org" required></div>
      <div><button type="submit">Impor</button></div>
    </div>
    <label>String pencarian yang dipakai di database itu (untuk dicatat di riwayat)</label>
    <input type="text" name="kueri" placeholder="tempel string pencarian yang kamu pakai">
    <datalist id="daftar-db"><option value="Lens.org"><option value="Google Scholar (Publish or Perish)"><option value="DOAJ"><option value="Scopus"><option value="ScienceDirect"><option value="Emerald Insight"><option value="Web of Science"><option value="Google Scholar"><option value="Garuda"><option value="SINTA"></datalist>
  </form>
  {% if riwayat %}
  <details style="margin-top:14px" open><summary><b>Riwayat pencarian ({{ riwayat|length }})</b> &mdash; laporkan di bagian metode naskah SLR</summary>
    <table style="margin-top:6px;font-size:13px">
      <thead><tr><th>Tanggal</th><th>Database</th><th>String / kueri</th><th>Hasil</th><th>Diimpor</th><th>Duplikat</th></tr></thead>
      <tbody>{% for r in riwayat %}<tr><td>{{ r.tanggal }}</td><td>{{ r.database }}</td><td style="overflow-wrap:anywhere">{{ r.kueri }}{% if r.catatan %}<br><span class="catatan">{{ r.catatan }}</span>{% endif %}</td><td>{{ r.hasil }}</td><td>{{ r.diimpor }}</td><td>{{ r.duplikat }}</td></tr>{% endfor %}</tbody>
    </table>
  </details>
  {% endif %}
  {% if rekaman %}
  <div class="deret saring-ja" style="margin-top:16px">
    <span class="catatan">Tampilkan:</span>
    {% for k, v in keputusan_ja.items() %}<button type="button" data-ja="{{ k }}" class="{{ 'aktif' if k == '' else '' }}" onclick="saringJa(this)">{{ v }} (<span class="hitung-ja" data-k="{{ k }}">{{ jumlah_ja[k] }}</span>)</button>{% endfor %}
    <button type="button" data-ja="semua" onclick="saringJa(this)">Semua ({{ rekaman|length }})</button>
  </div>
  <p class="catatan">Sumber: {{ sumber_ja|join(', ') }}. Keputusan tersimpan langsung saat tombol diklik. Setelah selesai menyaring, klik <b>"Selesai &amp; perbarui Excel"</b>.</p>
  <div class="deret">
    <form method="post" action="{{ url_for('rekaman_selesai') }}"><button type="submit">Selesai &amp; perbarui Excel</button></form>
    <form method="post" action="{{ url_for('hapus_semua_rekaman') }}" onsubmit="return confirm('Hapus SEMUA rekaman hasil impor beserta keputusan skriningnya? Tidak bisa dibatalkan.')"><button type="submit" class="bahaya">Hapus semua hasil impor</button></form>
  </div>
  <div id="daftar-ja">
  {% for r in rekaman %}
    <div class="ringkasan rek" data-ja="{{ r.keputusan or '' }}" id="rek-{{ r.id }}" style="padding:10px 14px;{% if (r.keputusan or '') != '' %}display:none{% endif %}">
      <b>{{ r.judul or '(tanpa judul)' }}</b><br>
      <span class="catatan">{{ r.penulis or 'Penulis tidak diketahui' }} ({{ r.tahun or 't.t.' }}){% if r.jurnal %} &middot; <i>{{ r.jurnal }}</i>{% endif %} &middot; {{ r.sumber }}
        {% if r.doi %} &middot; <a href="https://doi.org/{{ r.doi }}" target="_blank">DOI</a>{% endif %}</span>
      {% if r.abstrak %}<details><summary>Abstrak</summary><p style="font-size:14px;margin:6px 0">{{ r.abstrak }}</p></details>{% else %}<br><span class="peringatan">Tidak ada abstrak di file impor.</span>{% endif %}
      <div class="deret" style="margin:8px 0 0">
        <span class="slr status-ja slr-{{ {'': 'belum', 'lolos': 'masuk', 'keluar': 'keluar', 'duplikat': 'ragu'}[r.keputusan or ''] }}">{{ keputusan_ja[r.keputusan or ''] }}{% if r.alasan and r.keputusan in ('keluar', 'duplikat') %}: {{ r.alasan }}{% endif %}</span>
        {% if r.keputusan == 'lolos' %}<span class="slr {{ 'slr-masuk' if r.ada_pdf else 'slr-ragu' }}">{{ '&#128196; PDF sudah diupload'|safe if r.ada_pdf else 'Belum ada PDF: unduh lalu upload di bagian 1' }}</span>{% endif %}
        <button type="button" class="sekunder" onclick="putuskan('{{ r.id }}', 'lolos')">&#10004; Lolos</button>
        <input type="text" id="alasan-{{ r.id }}" list="daftar-alasan" placeholder="Alasan dikecualikan" style="width:240px">
        <button type="button" class="bahaya" onclick="putuskan('{{ r.id }}', 'keluar')">&#10008; Kecualikan</button>
        <button type="button" class="sekunder" onclick="putuskan('{{ r.id }}', '')" title="Kembalikan ke Belum disaring">&#8634;</button>
      </div>
    </div>
  {% endfor %}
  </div>
  {% endif %}
</div>

<div class="kartu" id="prisma">
  <h2>8. Diagram PRISMA 2020</h2>
  <p class="catatan">Terhitung otomatis dari Protokol SLR, hasil skrining judul/abstrak (bagian 7), dan keputusan tiap artikel. Unduh sebagai gambar untuk ditempel ke Word.</p>
  <div class="deret">
    <button type="button" onclick="unduhPrismaPng(this)">&#11015;&#65039; Unduh diagram (PNG)</button>
    <a class="tombol" style="background:#fff;color:var(--biru);border:1px solid var(--biru)" href="{{ url_for('unduh_prisma_svg') }}" download="Diagram-PRISMA-2020.svg">Unduh SVG</a>
    <a class="catatan" href="{{ url_for('unduh_prisma_svg') }}" target="_blank">lihat pratinjau</a>
  </div>
  {% for w in prisma.peringatan %}<p class="peringatan">&#9888;&#65039; {{ w }}</p>{% endfor %}
  <p class="catatan">Jalur kiri: rekaman hasil pencarian database yang diimpor di bagian 7 (dan angka manual di Protokol). Jalur kanan: PDF yang diunggah langsung di bagian 1 dan tidak cocok dengan rekaman yang lolos skrining{% if prisma.manual %} &mdash; <b>saat ini digabung ke jalur database karena angka manual di Protokol SLR diisi</b>{% endif %}.</p>
  {% set lain = prisma.lain_identifikasi > 0 %}
  <div class="gulir-x"><div class="prisma prisma-2{% if not lain %} satu-jalur{% endif %}">
    <div></div><div class="kepala-jalur">Identifikasi melalui database dan register</div>
    {% if lain %}<div class="kepala-jalur lain">Identifikasi melalui metode lain (PDF diunggah langsung)</div>{% endif %}

    <div class="tahap">Identifikasi</div>
    <div class="kotak">Rekaman dari database/register<br><b>n = {{ prisma.identifikasi }}</b>{% if prisma.sumber %}<br><span class="catatan">Sumber: {{ prisma.sumber }}</span>{% endif %}</div>
    <div class="kotak keluar">Dihapus sebelum skrining:<br>Rekaman duplikat <b>n = {{ prisma.duplikat }}</b></div>
    {% if lain %}<div class="kotak">PDF diunggah langsung<br><b>n = {{ prisma.lain_identifikasi }}</b></div>
    <div class="kotak keluar">Duplikat PDF dihapus<br><b>n = {{ prisma.lain_duplikat }}</b></div>{% endif %}

    <div class="tahap">Skrining</div>
    <div class="kotak">Rekaman disaring (judul/abstrak)<br><b>n = {{ prisma.disaring }}</b></div>
    <div class="kotak keluar">Rekaman dikecualikan<br><b>n = {{ prisma.keluar_ja }}</b></div>
    {% if lain %}<div></div><div class="kotak keluar">{% if prisma.lain_keluar_ja %}Dikecualikan dari judul/abstrak<br><b>n = {{ prisma.lain_keluar_ja }}</b>{% else %}<span class="catatan">(tidak ada skrining judul/abstrak terpisah)</span>{% endif %}</div>{% endif %}

    <div class="tahap">Skrining</div>
    <div class="kotak">Laporan dicari untuk diambil<br><b>n = {{ prisma.dicari }}</b></div>
    <div class="kotak keluar">Laporan tidak berhasil diperoleh<br><b>n = {{ prisma.tidak_diperoleh }}</b></div>
    {% if lain %}<div class="kotak">Laporan dicari untuk diambil<br><b>n = {{ prisma.lain_dicari }}</b></div>
    <div class="kotak keluar">Laporan tidak berhasil diperoleh<br><b>n = 0</b></div>{% endif %}

    <div class="tahap">Kelayakan</div>
    <div class="kotak">Laporan dinilai kelayakannya<br><b>n = {{ prisma.dinilai_a }}</b></div>
    <div class="kotak keluar">Laporan dikecualikan <b>n = {{ prisma.keluar_ft_a }}</b>
      {% for a, n in prisma.alasan_a %}<br>&bull; {{ a }} (n = {{ n }}){% endfor %}</div>
    {% if lain %}<div class="kotak">Laporan dinilai kelayakannya<br><b>n = {{ prisma.lain_dinilai }}</b>{% if prisma.belum %}<br><span class="peringatan">termasuk {{ prisma.belum }} yang belum diputuskan</span>{% endif %}</div>
    <div class="kotak keluar">Laporan dikecualikan <b>n = {{ prisma.lain_keluar_ft }}</b>
      {% for a, n in prisma.lain_alasan %}<br>&bull; {{ a }} (n = {{ n }}){% endfor %}</div>{% endif %}

    <div class="tahap">Disertakan</div>
    <div class="kotak disertakan">Studi yang disertakan dalam tinjauan <b>n = {{ prisma.masuk }}</b>{% if lain %}<br><span class="catatan">dari database n = {{ prisma.masuk_a }} &middot; dari metode lain n = {{ prisma.masuk_b }}</span>{% endif %}</div>
  </div></div>
</div>

<div class="kartu" id="statistik">
  <h2>9. Statistik Publikasi</h2>
  <p class="catatan">Berdasarkan {{ stat.dasar }} (n = {{ stat.jumlah }}). Data lengkapnya ada di Excel lembar "Statistik".</p>
  {% if stat.jumlah %}
  <div class="dua-kolom">
    {% for g in stat.grup %}
    <div style="margin-bottom:18px"><b>{{ g.judul }}</b>
      <div class="batang" style="margin-top:8px">
      {% for j, n in g.item %}<span title="{{ j }}" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">{{ j }}</span><div><div class="isi" style="width:{{ (n / g.maks * 100)|round(1) }}%"></div></div><span>{{ n }}</span>{% endfor %}
      </div></div>
    {% endfor %}
  </div>
  {% else %}<p class="kosong">Belum ada penelitian.</p>{% endif %}
</div>

<div class="kartu" id="topik-baru" style="border:1px solid #f1c0c0">
  <h2>Hapus semua &amp; mulai topik baru</h2>
  <p class="catatan">Mengosongkan website untuk topik lain: semua PDF, ringkasan, matriks, data pencarian dan skrining,
  Protokol SLR, kesimpulan, serta folder PDF Rapi/Lolos/Tidak Lolos <b>dipindahkan</b> ke folder
  <b>Arsip Topik</b> di folder website. Tidak ada yang dihapus permanen, dan topik lama bisa dipulihkan dari daftar di bawah.
  Tutup dulu file Excel atau PDF dari topik ini bila sedang dibuka.</p>
  <button type="button" style="background:#c62828" onclick="hapusSemua(this)">&#128465;&#65039; Hapus semua &amp; mulai topik baru</button>
  <div id="status-hapus" style="margin-top:8px;white-space:pre-line"></div>
  {% if arsip %}
  <h3 style="margin-top:18px">Arsip topik</h3>
  <div class="tabel-gulir"><table>
    <tr><th>Judul topik</th><th>Diarsipkan</th><th>PDF</th><th>Disertakan</th><th>Hasil pencarian</th><th></th></tr>
    {% for a in arsip %}
    <tr><td>{{ a.judul }}</td><td>{{ a.waktu or '' }}</td><td>{{ a.pdf if a.pdf is defined else '' }}</td>
      <td>{{ a.disertakan if a.disertakan is defined else '' }}</td><td>{{ a.rekaman if a.rekaman is defined else '' }}</td>
      <td><button type="button" data-nama="{{ a.nama }}" onclick="pulihkanArsip(this)">Pulihkan</button></td></tr>
    {% endfor %}
  </table></div>
  {% endif %}
</div>

<p class="catatan">&#9888;&#65039; Abstrak dan data pustaka diambil otomatis; kesimpulan buatan AI juga wajib dicek ulang dengan PDF aslinya, terutama angka statistik, nama alat ukur, dan hasil, sebelum dipakai dalam tulisan ilmiah.</p>
</main>
</div>

<script>
function kirimPintas(url) {
  const f = document.createElement("form"); f.method = "post"; f.action = url;
  document.body.appendChild(f); f.submit(); return false;
}
function cariArtikel(q) {
  q = q.trim().toLowerCase();
  document.querySelectorAll("tr.baris-p:not(.detail-p)").forEach(tr => {
    const detail = document.querySelector('tr.detail-p[data-induk="' + tr.id.replace("baris-", "") + '"]');
    const teks = (tr.textContent + " " + (detail ? detail.textContent : "")).toLowerCase();
    const sembunyi = !!q && !teks.includes(q);
    tr.classList.toggle("tak-cocok", sembunyi);
    if (detail) detail.classList.toggle("tak-cocok", sembunyi);
  });
  if (q && location.hash !== "#daftar") document.getElementById("daftar").scrollIntoView({behavior: "smooth"});
}
(function () {
  const tautan = [...document.querySelectorAll(".samping a[href^='#']")].filter(a => a.getAttribute("href").length > 1);
  const judul = document.getElementById("judul-halaman");
  const bagian = tautan.map(a => document.querySelector(a.getAttribute("href"))).filter(Boolean);
  tautan.forEach(a => a.addEventListener("click", () => document.body.classList.remove("menu-buka")));
  function tandai() {
    let aktif = bagian[0];
    for (const b of bagian) if (b.getBoundingClientRect().top < 120) aktif = b;
    tautan.forEach(a => {
      const cocok = a.getAttribute("href") === "#" + aktif.id;
      a.classList.toggle("aktif", cocok);
      if (cocok) judul.textContent = [...a.childNodes].filter(n => n.nodeType === 3).map(n => n.textContent).join("").trim();
    });
  }
  window.addEventListener("scroll", tandai, {passive: true}); tandai();
})();

async function kirim(url, tombol, statusId, isi) {
  const status = document.getElementById(statusId);
  document.querySelectorAll("button").forEach(b => b.disabled = true);
  const mulai = Date.now();
  const tampil = () => {
    const d = Math.floor((Date.now() - mulai) / 1000);
    status.innerHTML = '<span class="proses"><span class="putar"></span>Sedang diproses... ' + d + ' detik (jangan tutup halaman ini)</span>';
  };
  tampil(); const t = setInterval(tampil, 1000);
  try {
    const r = await fetch(url, { method: "POST", body: isi || null });
    const data = await r.json();
    clearInterval(t);
    if (data.ok) { location.reload(); return; }
    status.innerHTML = '<div class="galat"></div>'; status.firstChild.textContent = data.galat;
  } catch (e) {
    clearInterval(t);
    status.innerHTML = '<div class="galat">Koneksi ke website terputus. Pastikan jendela "Website Penelitian" masih terbuka.</div>';
  }
  document.querySelectorAll("button").forEach(b => b.disabled = false);
}
function saringPustaka() {
  const pilih = document.querySelector('input[name="cakupan-pustaka"]:checked');
  const cakupan = pilih ? pilih.value : "semua";
  const bersih = document.getElementById("pustaka-bersih").checked;
  let n = 0;
  document.querySelectorAll("#daftar-pustaka p").forEach(p => {
    const tampil = (cakupan === "semua" || p.dataset.slr === "masuk") && (!bersih || p.dataset.layak === "1");
    p.style.display = tampil ? "" : "none";
    if (tampil) n++;
  });
  document.getElementById("jumlah-pustaka").textContent = n;
  document.getElementById("unduh-pustaka").href = "/unduh/daftar-pustaka.txt?cakupan=" + cakupan + "&bersih=" + (bersih ? 1 : 0);
}
if (document.getElementById("daftar-pustaka")) saringPustaka();
async function salinPustaka(tombol) {
  const refs = [...document.querySelectorAll("#daftar-pustaka p")].filter(p => p.style.display !== "none").map(p => p.querySelector(".ref"));
  const htmlTeks = refs.map(r => '<p style="margin-left:0.5in;text-indent:-0.5in;font-family:Times New Roman;font-size:12pt;line-height:2">' + r.innerHTML + '</p>').join("");
  const polos = refs.map(r => r.innerText).join("\n\n");
  const status = document.getElementById("status-salin");
  try {
    await navigator.clipboard.write([new ClipboardItem({
      "text/html": new Blob([htmlTeks], {type: "text/html"}),
      "text/plain": new Blob([polos], {type: "text/plain"})
    })]);
    status.textContent = "Tersalin! Tempel di Word dengan Ctrl+V (huruf miring ikut terbawa).";
  } catch (e) {
    try { await navigator.clipboard.writeText(polos); status.textContent = "Tersalin (tanpa huruf miring)."; }
    catch (e2) { status.textContent = "Gagal menyalin. Blok teksnya lalu tekan Ctrl+C."; }
  }
}
function ringkas(id, tombol) { kirim("/ringkas/" + id, tombol, "status-" + id); }
let jumlahOpenalex = null;
async function cekOpenalex(tombol) {
  const f = document.getElementById("form-openalex");
  const el = document.getElementById("hasil-cek-openalex");
  const p = new URLSearchParams(new FormData(f));
  tombol.disabled = true;
  el.innerHTML = '<span class="proses"><span class="putar"></span>Menghubungi OpenAlex...</span>';
  try {
    const d = await (await fetch("/openalex/cek?" + p)).json();
    if (!d.ok) { el.innerHTML = '<div class="galat">' + esc(d.galat) + '</div>'; }
    else {
      jumlahOpenalex = d.jumlah;
      el.innerHTML = '<b>' + d.jumlah + ' hasil ditemukan.</b>' + (d.jumlah > d.maks ? ' <span class="peringatan">Lebih dari ' + d.maks + ': persempit string pencarian.</span>' : '') +
        (d.contoh.length ? '<br>Contoh: <ul style="margin:4px 0">' + d.contoh.map(c => '<li>' + esc(c) + '</li>').join("") + '</ul>' : '');
    }
  } catch (e) { el.innerHTML = '<div class="galat">Koneksi ke website terputus.</div>'; }
  tombol.disabled = false;
}
function konfirmasiOpenalex(f) {
  const teks = jumlahOpenalex === null ? "Cari di OpenAlex dan impor semua hasilnya ke daftar skrining?"
    : "Impor " + jumlahOpenalex + " hasil dari OpenAlex ke daftar skrining?";
  if (!confirm(teks)) return false;
  document.getElementById("hasil-cek-openalex").innerHTML = '<span class="proses"><span class="putar"></span>Mengambil data dari OpenAlex... (bisa sampai 1 menit untuk ratusan hasil)</span>';
  f.querySelectorAll("button").forEach(b => b.disabled = true);
  return true;
}
async function unduhPrismaPng(tombol) {
  tombol.disabled = true;
  try {
    const svg = await (await fetch("/prisma.svg?t=" + Date.now())).text();
    const gambar = new Image();
    gambar.src = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(svg);
    await gambar.decode();
    const skala = 3;                                  // resolusi tinggi (cetak 300 dpi)
    const kanvas = document.createElement("canvas");
    kanvas.width = gambar.width * skala; kanvas.height = gambar.height * skala;
    const ctx = kanvas.getContext("2d");
    ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, kanvas.width, kanvas.height);
    ctx.scale(skala, skala); ctx.drawImage(gambar, 0, 0);
    const a = document.createElement("a");
    a.download = "Diagram-PRISMA-2020.png";
    a.href = kanvas.toDataURL("image/png");
    a.click();
  } catch (e) { alert("Gagal membuat PNG. Coba tombol 'Unduh SVG'."); }
  tombol.disabled = false;
}
let pilihanJa = "";
function saringJa(tombol) {
  pilihanJa = tombol.dataset.ja;
  document.querySelectorAll(".saring-ja button").forEach(b => b.classList.toggle("aktif", b === tombol));
  document.querySelectorAll("#daftar-ja .rek").forEach(d => {
    d.style.display = (pilihanJa === "semua" || d.dataset.ja === pilihanJa) ? "" : "none";
  });
}
const labelJa = {"": "Belum disaring", "lolos": "Lolos (ambil teks lengkap)", "keluar": "Dikecualikan", "duplikat": "Duplikat"};
const kelasJa = {"": "slr-belum", "lolos": "slr-masuk", "keluar": "slr-keluar", "duplikat": "slr-ragu"};
async function putuskan(id, keputusan) {
  const kotak = document.getElementById("rek-" + id);
  const alasan = (document.getElementById("alasan-" + id).value || "").trim();
  const data = new URLSearchParams({keputusan, alasan});
  let hasil;
  try { hasil = await (await fetch("/rekaman/" + id, {method: "POST", body: data})).json(); }
  catch (e) { alert("Koneksi ke website terputus."); return; }
  if (!hasil.ok) { alert(hasil.galat); return; }
  const lama = kotak.dataset.ja;
  kotak.dataset.ja = keputusan;
  const lencana = kotak.querySelector(".status-ja");
  lencana.className = "slr status-ja " + kelasJa[keputusan];
  lencana.textContent = labelJa[keputusan] + (keputusan === "keluar" ? ": " + (alasan || "Tanpa alasan") : "");
  document.querySelectorAll(".hitung-ja").forEach(h => {
    if (h.dataset.k === lama) h.textContent = +h.textContent - 1;
    if (h.dataset.k === keputusan) h.textContent = +h.textContent + 1;
  });
  if (pilihanJa !== "semua" && pilihanJa !== keputusan) kotak.style.display = "none";
}
let pilihanSaring = "semua";
function saring(tombol) {
  pilihanSaring = tombol.dataset.saring;
  document.querySelectorAll(".saring button").forEach(b => b.classList.toggle("aktif", b === tombol));
  terapkanSaring();
}
function terapkanSaring() {
  const elTema = document.getElementById("saring-tema");
  const tema = elTema ? elTema.value : "";
  document.querySelectorAll("tr.baris-p").forEach(tr => {
    const cocokStatus = pilihanSaring === "semua" || tr.dataset.slr === pilihanSaring;
    const cocokTema = !tema || (tr.dataset.tema || "").includes("|" + tema + "|");
    tr.style.display = cocokStatus && cocokTema ? "" : "none";
  });
}
function hitungPilih() {
  const t = document.getElementById("tombol-hapus-banyak");
  if (t) t.textContent = "Hapus yang dicentang (" + document.querySelectorAll(".pilih:checked").length + ")";
}

let pantau = null, sudahSelesai = -1;
function esc(t) { const d = document.createElement("div"); d.textContent = t; return d.innerHTML; }
async function mulaiSemua() {
  document.getElementById("tombol-semua").disabled = true;
  const r = await fetch("/ringkas-semua", { method: "POST" });
  const data = await r.json();
  if (!data.ok) { document.getElementById("status-semua").innerHTML = '<div class="galat">' + esc(data.galat) + '</div>'; return; }
  cekSemua();
}
async function stopSemua() {
  await fetch("/ringkas-semua/stop", { method: "POST" });
  document.getElementById("tombol-stop").disabled = true;
  document.getElementById("tombol-stop").textContent = "Menghentikan setelah penelitian ini...";
}
async function cekSemua() {
  let s;
  try { s = await (await fetch("/ringkas-semua/status")).json(); } catch (e) { return; }
  const el = document.getElementById("status-semua");
  const stop = document.getElementById("tombol-stop");
  if (!el) return;
  let isi = "";
  if (s.jalan) {
    document.getElementById("tombol-semua").disabled = true;
    stop.style.display = "";
    isi = '<span class="proses"><span class="putar"></span>Proses ' + s.selesai + ' dari ' + s.total +
          ' (berhasil ' + s.berhasil + ', gagal ' + s.gagal.length + ')' +
          (s.sekarang ? ' &mdash; sedang: ' + esc(s.sekarang) : '') + '</span>' +
          ' <a href="/" class="catatan">muat ulang untuk melihat hasil terbaru</a>';
    if (!pantau) pantau = setInterval(cekSemua, 3000);
  } else {
    stop.style.display = "none";
    if (pantau) { clearInterval(pantau); pantau = null; if (s.selesai > 0) { location.reload(); return; } }
    if (s.total && s.catatan) isi = '<span class="catatan"><b>' + esc(s.catatan) + '</b> Berhasil ' + s.berhasil + ' dari ' + s.total + '.</span>';
  }
  if (s.gagal.length) isi += '<details><summary>' + s.gagal.length + ' gagal &mdash; lihat detail</summary><div class="galat">' + s.gagal.map(esc).join("\n\n") + '</div></details>';
  el.innerHTML = isi;
}
cekSemua();
function hapusSemua(tombol) {
  const k = prompt('Semua data topik ini (PDF, ringkasan, skrining, protokol, kesimpulan) akan dipindahkan ke folder "Arsip Topik" dan website menjadi kosong.\n\nKetik HAPUS untuk melanjutkan:');
  if (k === null) return;
  kirim("/hapus-semua", tombol, "status-hapus", new URLSearchParams({konfirmasi: k}));
}
function pulihkanArsip(tombol) {
  const nama = tombol.dataset.nama;
  if (!confirm('Pulihkan topik "' + nama + '"?\n\nTopik yang sedang aktif akan diarsipkan dulu, jadi tidak ada yang hilang.')) return;
  kirim("/pulihkan-arsip", tombol, "status-hapus", new URLSearchParams({nama: nama}));
}
function kesimpulan(tombol) {
  const pilih = document.querySelector('input[name="cakupan-kesimpulan"]:checked');
  kirim("/kesimpulan", tombol, "status-kesimpulan", new URLSearchParams({cakupan: pilih ? pilih.value : ""}));
}
</script>
</body>
</html>
"""


def _waktu_pendek(t):
    t = (t or "").replace("T", " ")
    try:
        return datetime.strptime(t[:16], "%Y-%m-%d %H:%M").strftime("%d %b %Y, %H:%M")
    except ValueError:
        return t[:16]


def grafik_tren(db, rekaman):
    """Grafik garis (SVG) jumlah artikel per tahun: PDF yang diupload vs hasil pencarian database."""
    def hitung(daftar):
        n = {}
        for x in daftar:
            m = re.search(r"(19|20)\d{2}", str(x.get("tahun") or ""))
            if m:
                n[int(m.group())] = n.get(int(m.group()), 0) + 1
        return n
    seri = [("PDF diupload", "#4f6ef7", hitung(db)),
            ("Hasil pencarian", "#ff7a59", hitung([r for r in rekaman if r.get("keputusan") != "duplikat"]))]
    tahun = sorted({t for _, _, n in seri for t in n})
    if not tahun:
        return ""
    a, b = tahun[0], max(tahun[-1], tahun[0] + 1)
    maks = max(max(n.values(), default=0) for _, _, n in seri) or 1
    L, T, W, H = 34, 12, 610, 190
    x = lambda th: L + (th - a) / (b - a) * W
    y = lambda v: T + H - v / maks * H
    o = [f'<svg viewBox="0 0 {L + W + 12} {T + H + 30}" class="grafik" role="img" aria-label="Tren publikasi per tahun">']
    for i in range(5):
        v = maks * i / 4
        o.append(f'<line x1="{L}" x2="{L + W}" y1="{y(v):.1f}" y2="{y(v):.1f}" class="grid"/>'
                 f'<text x="{L - 6}" y="{y(v) + 4:.1f}" text-anchor="end">{v:.0f}</text>')
    langkah = max(1, round((b - a) / 10))
    for th in range(a, b + 1, langkah):
        o.append(f'<text x="{x(th):.1f}" y="{T + H + 20}" text-anchor="middle">{th}</text>')
    for nama, warna, n in seri:
        if not n:
            continue
        titik = [(x(th), y(n.get(th, 0)), th, n.get(th, 0)) for th in range(a, b + 1)]
        garis = " ".join(f"{px:.1f},{py:.1f}" for px, py, _, _ in titik)
        o.append(f'<polygon points="{L},{T + H} {garis} {L + W},{T + H}" fill="{warna}" opacity=".10"/>')
        o.append(f'<polyline points="{garis}" fill="none" stroke="{warna}" stroke-width="2.5" stroke-linejoin="round"/>')
        for px, py, th, v in titik:
            if v:
                o.append(f'<circle cx="{px:.1f}" cy="{py:.1f}" r="3.6" fill="#fff" stroke="{warna}" stroke-width="2">'
                         f'<title>{nama} {th}: {v}</title></circle>')
    o.append("</svg>")
    return Markup("".join(o))


WARNA_ARAH = {"syariah": "#1aa179", "sama": "#4f6ef7", "konvensional": "#ff7a59",
              "campuran": "#f5b83d", "tidak": "#b8c0cc"}


ARAH_SINGKAT = {"syariah": "Syariah", "sama": "Sama", "konvensional": "Konv.", "campuran": "Camp.",
                "tidak": "Tdk band.", "belum": "Belum"}
BELUM_KRISIS = "Belum dikategorikan"


def pecah_negara(teks):
    """Memecah 'Malaysia, Indonesia dan Pakistan' jadi 3 negara, tetapi pemisah di dalam tanda kurung
    diabaikan: '22 negara (OKI dan non-OKI)' tetap 1 entri."""
    teks = (teks or "").strip()
    bagian, kini, dalam, i = [], "", 0, 0
    while i < len(teks):
        c = teks[i]
        if dalam == 0:
            m = re.match(r"[,;/]|\s+(dan|and|&)\s+", teks[i:], flags=re.I)
            if m:
                bagian.append(kini)
                kini, i = "", i + m.end()
                continue
        if c == "(":
            dalam += 1
        elif c == ")":
            dalam = max(dalam - 1, 0)
        kini += c
        i += 1
    bagian.append(kini)
    return [b.strip() for b in bagian if b.strip()] or ["(belum diisi)"]


def bahas_krisis(p):
    if not TOPIK.get("konteks"):
        return False
    return (p.get("krisis") or "") not in ("", "tidak") or bool(p.get("arah_krisis"))


def vote_counting(db):
    masuk = [p for p in db if p.get("slr") == "masuk"]
    def hitung(kunci, daftar, cadangan=None):
        baris = []
        for k in WARNA_ARAH:
            kena = [p for p in daftar if p.get(kunci) == k]
            if kena:
                baris.append({"kunci": k, "label": ARAH[k], "n": len(kena), "warna": WARNA_ARAH[k],
                              "persen": round(len(kena) / len(daftar) * 100), "artikel": kena})
        sisa = [p for p in daftar if p.get(kunci) not in WARNA_ARAH]
        if cadangan and sisa:
            baris.append({"kunci": "belum", "label": cadangan, "n": len(sisa), "warna": "#dfe3ea",
                          "persen": round(len(sisa) / len(daftar) * 100), "artikel": sisa})
        return baris
    arah = hitung("arah", masuk)
    krisis_daftar = [p for p in masuk if bahas_krisis(p)]
    krisis = hitung("arah_krisis", krisis_daftar, cadangan=BELUM_KRISIS)
    negara = {}
    for p in masuk:
        for n in pecah_negara(p.get("negara")):
            baris = negara.setdefault(n, {k: 0 for k in WARNA_ARAH})
            if p.get("arah") in baris:
                baris[p["arah"]] += 1
    negara = sorted(negara.items(), key=lambda x: (-sum(x[1].values()), x[0]))
    return {"masuk": masuk, "arah": arah, "krisis": krisis, "negara": negara,
            "terisi": sum(1 for p in masuk if p.get("arah")),
            "n_krisis": len(krisis_daftar)}


def dasbor(db, rekaman, pr, riwayat):
    tak_dup = [r for r in rekaman if r.get("keputusan") != "duplikat"]
    lolos = sum(1 for r in rekaman if r.get("keputusan") == "lolos")
    diputuskan = sum(1 for p in db if p.get("slr") in ("masuk", "keluar"))
    ja_selesai = sum(1 for r in tak_dup if r.get("keputusan"))
    kpi = [
        {"warna": "biru", "ikon": "&#128196;", "angka": len(db), "label": "Artikel PDF",
         "kaki": f"{sum(1 for p in db if p.get('ringkasan_html') or p.get('judul'))} sudah ada datanya", "ke": "#daftar"},
        {"warna": "hijau", "ikon": "&#128269;", "angka": len(rekaman), "label": "Hasil pencarian",
         "kaki": f"{lolos} lolos skrining judul/abstrak", "ke": "#skrining"},
        {"warna": "merah", "ikon": "&#9203;", "angka": len(db) - diputuskan, "label": "Belum diputuskan",
         "kaki": "perlu dibaca teks lengkapnya", "ke": "#daftar"},
        {"warna": "tosca", "ikon": "&#9989;", "angka": pr["masuk"], "label": "Disertakan dalam SLR",
         "kaki": f"{sum(1 for p in db if p.get('slr') == 'keluar')} dikecualikan", "ke": "#prisma"},
    ]
    persen = round(diputuskan / len(db) * 100) if db else 0
    persen_ja = round(ja_selesai / len(tak_dup) * 100) if tak_dup else 0
    terbaru = sorted(db, key=lambda p: p.get("diupload", ""), reverse=True)[:6]
    aktivitas = [{"waktu": p.get("diupload", ""), "ikon": "&#128196;", "judul": "PDF diupload",
                  "isi": bersih(p.get("judul")) or p.get("file", "")} for p in db]
    aktivitas += [{"waktu": r.get("tanggal", ""), "ikon": "&#128269;", "judul": f"Pencarian {r.get('database', '')}",
                   "isi": f"{r.get('hasil', 0)} hasil, {r.get('diimpor', 0)} diimpor"} for r in riwayat]
    aktivitas = sorted(aktivitas, key=lambda e: e["waktu"].replace("T", " "), reverse=True)[:7]
    for e in aktivitas:
        e["waktu"] = _waktu_pendek(e["waktu"])
    return {"kpi": kpi, "persen": persen, "persen_ja": persen_ja, "diputuskan": diputuskan,
            "ja_selesai": ja_selesai, "ja_total": len(tak_dup), "terbaru": terbaru, "aktivitas": aktivitas,
            "grafik": grafik_tren(db, rekaman), "jam": datetime.now().strftime("%H:%M"),
            "vote": vote_counting(db)}



# ---------------- hapus semua / arsip topik ----------------
INFO_ARSIP = "info-arsip.json"


def folder_proyek():
    """(nama di dalam arsip, folder asli) untuk semua data satu topik."""
    return [("data", DATA), ("papers", PAPERS), (FOLDER_RAPI.name, FOLDER_RAPI),
            (FOLDER_LOLOS.name, FOLDER_LOLOS), (FOLDER_TIDAK.name, FOLDER_TIDAK)]


def kosong(p):
    return p.is_dir() and all(kosong(x) for x in p.iterdir())


def isi_proyek():
    """Daftar (file/folder sumber, path relatif di arsip). Folder kosong dilewati."""
    item = []
    for nama, d in folder_proyek():
        if d.exists():
            item += [(f, Path(nama) / f.name) for f in d.iterdir() if not kosong(f)]
    item += [(f, Path(f.name)) for f in BASE.glob("Diagram-PRISMA-2020.*")]
    return item


def pindahkan(item, dasar):
    gagal = []
    for src, rel in item:
        dst = dasar / rel
        dst.parent.mkdir(parents=True, exist_ok=True)
        if dst.is_dir() and kosong(dst):
            shutil.rmtree(dst)
        try:
            shutil.move(str(src), str(dst))
        except OSError as ex:
            gagal.append(f"{rel}: {ex.strerror or ex}")
    return gagal


def siapkan_folder():
    for d in (PAPERS, DATA, RINGKASAN, TEKS):
        d.mkdir(parents=True, exist_ok=True)


def arsipkan_topik():
    """Memindahkan seluruh data topik aktif ke 'Arsip Topik/<waktu> - <judul>'. Tidak ada yang dihapus permanen."""
    item = isi_proyek()
    if not item:
        return None, []
    db, prot = muat_db(), muat_protokol()
    judul = prot.get("judul_slr") or "Tanpa judul"
    nama = f"{datetime.now():%Y-%m-%d %H%M%S} - " + (re.sub(r'[\\/:*?"<>|.]+', "", judul)[:60].strip() or "Tanpa judul")
    tujuan = ARSIP / nama
    tujuan.mkdir(parents=True)
    (tujuan / INFO_ARSIP).write_text(json.dumps({
        "judul": judul, "waktu": f"{datetime.now():%d-%m-%Y %H:%M}", "pdf": len(db),
        "disertakan": sum(1 for p in db if p.get("slr") == "masuk"),
        "rekaman": len(muat_rekaman())}, ensure_ascii=False, indent=2), encoding="utf-8")
    gagal = pindahkan(item, tujuan)
    siapkan_folder()
    return nama, gagal


def daftar_arsip():
    hasil = []
    if ARSIP.exists():
        for d in sorted(ARSIP.iterdir(), reverse=True):
            if d.is_dir():
                try:
                    info = json.loads((d / INFO_ARSIP).read_text(encoding="utf-8"))
                except (OSError, ValueError):
                    info = {"judul": d.name}
                hasil.append({"nama": d.name, **info})
    return hasil


def pulihkan_topik(nama):
    sumber = ARSIP / nama
    if nama not in {a["nama"] for a in daftar_arsip()}:
        return ["Arsip tidak ditemukan."]
    _, gagal = arsipkan_topik()          # topik yang sedang aktif diarsipkan dulu
    if gagal:
        return gagal
    peta = {n: d for n, d in folder_proyek()}
    item = []
    for f in sumber.iterdir():
        if f.name == INFO_ARSIP:
            continue
        if f.is_dir() and f.name in peta:
            item += [(x, peta[f.name].relative_to(BASE) / x.name) for x in f.iterdir()]
        else:
            item.append((f, Path(f.name)))
    gagal = pindahkan(item, BASE)
    if not gagal:
        shutil.rmtree(sumber, ignore_errors=True)
    siapkan_folder()
    return gagal


@app.route("/hapus-semua", methods=["POST"])
def hapus_semua():
    if (request.form.get("konfirmasi") or "").strip().upper() != "HAPUS":
        return jsonify(ok=False, galat="Dibatalkan: ketik HAPUS (huruf besar) untuk konfirmasi.")
    if massal["jalan"]:
        return jsonify(ok=False, galat="Ringkasan massal sedang berjalan. Klik Stop dulu, lalu coba lagi.")
    with lock:
        nama, gagal = arsipkan_topik()
    if nama is None:
        return jsonify(ok=False, galat="Website sudah kosong, tidak ada yang perlu dihapus.")
    if gagal:
        return jsonify(ok=False, galat="Sebagian file belum bisa dipindahkan karena sedang dibuka (mis. di Excel atau "
                                       "pembaca PDF). Tutup file berikut, lalu klik tombol ini lagi:\n" + "\n".join(gagal[:15]))
    return jsonify(ok=True)


@app.route("/pulihkan-arsip", methods=["POST"])
def pulihkan_arsip():
    if massal["jalan"]:
        return jsonify(ok=False, galat="Ringkasan massal sedang berjalan. Klik Stop dulu, lalu coba lagi.")
    with lock:
        gagal = pulihkan_topik(request.form.get("nama") or "")
    if gagal:
        return jsonify(ok=False, galat="Pemulihan belum selesai:\n" + "\n".join(gagal[:15]))
    return jsonify(ok=True)


@app.before_request
def segarkan_topik():
    terapkan_topik(muat_protokol())


terapkan_topik(muat_protokol())


@app.route("/")
def beranda():
    db = muat_db()
    for p in db:
        f = RINGKASAN / f"{p['id']}.md"
        p["ringkasan_html"] = html(f.read_text(encoding="utf-8")) if f.exists() else ""
    kes_html, kes_waktu = "", ""
    if KESIMPULAN_FILE.exists():
        kes_html = html(KESIMPULAN_FILE.read_text(encoding="utf-8"))
        kes_waktu = datetime.fromtimestamp(KESIMPULAN_FILE.stat().st_mtime).strftime("%d-%m-%Y %H:%M")
    info_file = DATA / "kesimpulan_info.json"
    kes_info = json.loads(info_file.read_text(encoding="utf-8")) if info_file.exists() else None
    for p in db:
        p["apa"] = apa(p)
        p["layak"] = pustaka_layak(p)
        p["perlu_pustaka"] = perlu_pustaka(p)
        p["kurang"] = data_kurang(p)
        p["kualitas_total"], p["kualitas_kat"] = nilai_kualitas(p)
        p["tema_list"] = daftar_tema(p)
    kunci_pdf = {k for p in db for k in kunci_artikel(p)}
    tahun_rentang = re.findall(r"\d{4}", muat_protokol().get("rentang") or "")
    rekaman = muat_rekaman()
    for r in rekaman:
        r["ada_pdf"] = any(k in kunci_pdf for k in kunci_artikel(r))
    return render_template_string(
        TEMPLATE, daftar=db, kolom=KOLOM, pustaka=urut_pustaka(db), pesan=request.args.get("pesan", ""),
        claude_ada=bool(cari_claude()), jumlah_ringkas=sum(1 for p in db if p["ringkasan_html"]),
        kesimpulan_html=kes_html, kesimpulan_waktu=kes_waktu, kesimpulan_info=kes_info, folder_rapi=str(FOLDER_RAPI),
        galat_excel=status_excel["galat"],
        jumlah_rapi=sum(1 for p in db if p.get("file_rapi") and (FOLDER_RAPI / p["file_rapi"]).exists()),
        status_slr=STATUS_SLR, tahap=TAHAP, ekstraksi=EKSTRAKSI, alasan_umum=ALASAN, sintesis=SINTESIS,
        warna_arah=WARNA_ARAH, arah=ARAH, arah_singkat=ARAH_SINGKAT, topik=TOPIK, protokol_topik=PROTOKOL_TOPIK,
        protokol_topik_panjang=PROTOKOL_TOPIK_PANJANG, jenis_sintesis=JENIS_SINTESIS,
        kualitas=KUALITAS, skor_kualitas=SKOR_KUALITAS,
        semua_tema=sorted({t for p in db for t in p["tema_list"]}, key=str.lower),
        jumlah_slr={k: sum(1 for p in db if (p.get("slr") or "") == k) for k in STATUS_SLR},
        duplikat=cari_duplikat(db), protokol=muat_protokol(), protokol_teks=PROTOKOL_TEKS,
        protokol_angka=PROTOKOL_ANGKA, prisma=hitung_prisma(db, muat_protokol()), stat=statistik(db),
        buka=request.args.get("buka", ""), info=request.args.get("info", ""),
        rekaman=rekaman, keputusan_ja=KEPUTUSAN_JA, riwayat=muat_riwayat(),
        jenis_openalex=JENIS_OPENALEX, openalex_maks=OPENALEX_MAKS,
        th_awal=(tahun_rentang + ["", ""])[0], th_akhir=(tahun_rentang[1:] + [""])[0],
        jumlah_ja={k: sum(1 for r in rekaman if (r.get("keputusan") or "") == k) for k in KEPUTUSAN_JA},
        sumber_ja=sorted({r.get("sumber", "") for r in rekaman}),
        dasbor=dasbor(db, rekaman, hitung_prisma(db, muat_protokol()), muat_riwayat()),
        arsip=daftar_arsip(),
    )


@app.route("/slr/<pid>", methods=["POST"])
def simpan_slr(pid):
    with lock:
        db = muat_db()
        p = cari(db, pid)
        if p:
            status = request.form.get("slr", "")
            p["slr"] = status if status in STATUS_SLR else ""
            p["tahap"] = request.form.get("tahap", "teks lengkap")
            p["alasan"] = request.form.get("alasan", "").strip()
            if p["slr"] == "keluar" and not p["alasan"]:
                p["alasan"] = "Tanpa alasan"
            for k, _ in EKSTRAKSI:
                p[k] = request.form.get(k, "").strip()
            for k, _ in KUALITAS:
                nilai = request.form.get(k, "")
                p[k] = nilai if nilai in SKOR_KUALITAS else ""
            for k, _, pilihan in SINTESIS:
                nilai = request.form.get(k, "")
                p[k] = nilai if nilai in pilihan else ""
            p["tema"] = ", ".join(dict.fromkeys(
                t.strip() for t in request.form.get("tema", "").split(",") if t.strip()))
            sinkron_skrining(p)
            simpan_db(db)
    return redirect(url_for("beranda", buka=pid) + f"#baris-{pid}")


@app.route("/protokol", methods=["POST"])
def simpan_protokol():
    prot = {k: request.form.get(k, "").strip() for k, _ in PROTOKOL_TEKS + PROTOKOL_TOPIK}
    prot.update({k: str(angka(request.form.get(k, ""))) if request.form.get(k, "").strip() else ""
                 for k, _ in PROTOKOL_ANGKA})
    with lock:
        PROTOKOL_FILE.write_text(json.dumps(prot, ensure_ascii=False, indent=2), encoding="utf-8")
        perbarui_excel(muat_db())
    return redirect(url_for("beranda") + "#protokol")


@app.route("/prisma.svg")
def unduh_prisma_svg():
    from flask import Response
    svg = prisma_svg(hitung_prisma(muat_db(), muat_protokol()), muat_protokol())
    return Response(svg, mimetype="image/svg+xml",
                    headers={"Content-Disposition": ("attachment" if request.args.get("unduh") else "inline")
                             + "; filename=Diagram-PRISMA-2020.svg"})


def _param_openalex(sumber):
    return (sumber.get("kueri", "").strip(), sumber.get("cakupan", "judul-abstrak"),
            angka(sumber.get("th_awal", "")) or "", angka(sumber.get("th_akhir", "")) or "",
            sumber.get("jenis", "article") if sumber.get("jenis", "article") in JENIS_OPENALEX else "article")


@app.route("/openalex/cek")
def openalex_cek():
    kueri, cakupan, a, b, jenis = _param_openalex(request.args)
    if not kueri:
        return jsonify(ok=False, galat="Isi dulu kata kunci / string pencarian.")
    try:
        d = ambil_openalex(url_openalex(kueri, cakupan, a, b, jenis, per_halaman=5))
    except Exception as e:
        return jsonify(ok=False, galat=f"OpenAlex tidak bisa dihubungi ({type(e).__name__}). Cek koneksi internet "
                                       "atau periksa penulisan string (kurung dan tanda kutip harus berpasangan).")
    contoh = [f"{w.get('display_name')} ({w.get('publication_year')})" for w in d.get("results", [])[:5]]
    return jsonify(ok=True, jumlah=d["meta"]["count"], contoh=contoh, maks=OPENALEX_MAKS)


@app.route("/openalex/impor", methods=["POST"])
def openalex_impor():
    kueri, cakupan, a, b, jenis = _param_openalex(request.form)
    if not kueri:
        return redirect(url_for("beranda", pesan="Isi dulu kata kunci / string pencarian.") + "#skrining")
    karya, halaman, total, putus = [], 1, 0, ""
    try:
        while len(karya) < min(total or OPENALEX_MAKS, OPENALEX_MAKS):
            if halaman > 1:
                time.sleep(1.1)                     # patuhi batas 1 permintaan/detik
            d = ambil_openalex(url_openalex(kueri, cakupan, a, b, jenis, halaman=halaman))
            total = d["meta"]["count"]
            if not d.get("results"):
                break
            karya += d["results"]
            halaman += 1
    except Exception as e:
        putus = f" Pengambilan terhenti di halaman {halaman} ({type(e).__name__}); klik Cari lagi untuk melengkapi (yang sudah ada otomatis ditandai duplikat)."
        if not karya:
            alasan = ("batas pemakaian OpenAlex tercapai, tunggu sebentar atau coba lagi besok"
                      if getattr(e, "code", None) == 429 else f"{type(e).__name__}, cek koneksi internet")
            return redirect(url_for("beranda", pesan=f"Pencarian OpenAlex gagal ({alasan}). Coba lagi.") + "#skrining")
    karya = karya[:OPENALEX_MAKS]
    teks_kueri = (f"{kueri} | cakupan: {'judul + abstrak' if cakupan == 'judul-abstrak' else 'judul + abstrak + teks lengkap'}"
                  f" | tahun: {a or '-'}-{b or '-'} | jenis: {JENIS_OPENALEX[jenis]}")
    with lock:
        n, dup = impor_rekaman([karya_ke_rekaman(w) for w in karya], "OpenAlex")
        catatan = f"hanya {len(karya)} pertama yang diimpor" if total > len(karya) else ""
        catat_riwayat("OpenAlex", teks_kueri, total, n, dup, catatan)
        perbarui_excel(muat_db())
    info = f"OpenAlex: {total} hasil ditemukan, {n} diimpor ({dup} duplikat ditandai otomatis)."
    if putus:
        info += putus
    elif total > len(karya):
        info += f" Hasil lebih dari {OPENALEX_MAKS}: persempit string pencarian supaya semua bisa diimpor."
    return redirect(url_for("beranda", info=info) + "#skrining")


@app.route("/impor", methods=["POST"])
def impor():
    sumber = request.form.get("sumber", "").strip() or "Tidak disebutkan"
    semua, gagal = [], []
    for f in request.files.getlist("berkas"):
        if not f or not f.filename:
            continue
        mentah = f.read()
        urutan = ("utf-16",) if mentah[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig", "cp1252", "latin-1")
        teks = next((mentah.decode(enc) for enc in urutan if _bisa_decode(mentah, enc)), "")
        nama = f.filename.lower()
        try:
            hasil = baca_ris(teks) if (nama.endswith((".ris", ".nbib")) or teks.lstrip().startswith("TY  -")) \
                else baca_csv(teks)
        except Exception as e:
            gagal.append(f"{f.filename} ({type(e).__name__})")
            continue
        if not hasil:
            gagal.append(f"{f.filename} (tidak ada rekaman yang terbaca)")
        semua += hasil
    if not semua:
        return redirect(url_for("beranda", pesan="Tidak ada rekaman yang bisa diimpor. " + "; ".join(gagal)) + "#skrining")
    with lock:
        n, dup = impor_rekaman(semua, sumber)
        nama_file = ", ".join(f.filename for f in request.files.getlist("berkas") if f and f.filename)
        catat_riwayat(sumber, request.form.get("kueri", "").strip() or "(string tidak dicatat)", len(semua), n, dup,
                      f"impor file: {nama_file}")
        perbarui_excel(muat_db())
    info = f"{n} rekaman dari {sumber} berhasil diimpor ({dup} duplikat ditandai otomatis)."
    if gagal:
        info += " Gagal: " + "; ".join(gagal)
    return redirect(url_for("beranda", info=info) + "#skrining")


def _bisa_decode(data, enc):
    try:
        data.decode(enc)
        return True
    except (UnicodeDecodeError, UnicodeError):
        return False


@app.route("/rekaman/<rid>", methods=["POST"])
def putuskan_rekaman(rid):
    keputusan = request.form.get("keputusan", "")
    if keputusan not in KEPUTUSAN_JA:
        return jsonify(ok=False, galat="Keputusan tidak dikenal.")
    with lock:
        rek = muat_rekaman()
        r = next((x for x in rek if x["id"] == rid), None)
        if not r:
            return jsonify(ok=False, galat="Rekaman tidak ditemukan.")
        r["keputusan"] = keputusan
        r["alasan"] = request.form.get("alasan", "").strip() if keputusan in ("keluar", "duplikat") else ""
        if keputusan == "keluar" and not r["alasan"]:
            r["alasan"] = "Tanpa alasan"
        simpan_rekaman(rek)
    return jsonify(ok=True)


@app.route("/rekaman/selesai", methods=["POST"])
def rekaman_selesai():
    """Dipanggil setelah selesai menyaring: memperbarui Excel sekali saja."""
    perbarui_excel(muat_db())
    return redirect(url_for("beranda") + "#skrining")


@app.route("/rekaman/hapus-semua", methods=["POST"])
def hapus_semua_rekaman():
    with lock:
        simpan_rekaman([])
        if RIWAYAT_FILE.exists():
            RIWAYAT_FILE.unlink()
        perbarui_excel(muat_db())
    return redirect(url_for("beranda", info="Semua rekaman hasil impor dihapus.") + "#skrining")


@app.route("/upload", methods=["POST"])
def upload():
    files = [f for f in request.files.getlist("pdf") if f and f.filename]
    if not files:
        return redirect(url_for("beranda", pesan="Pilih minimal satu file PDF."))
    judul = request.form.get("judul", "").strip()
    penulis = request.form.get("penulis", "").strip()
    tahun = request.form.get("tahun", "").strip()
    satu = len(files) == 1
    gagal = []
    with lock:
        db = muat_db()
        for f in files:
            if not f.filename.lower().endswith(".pdf"):
                gagal.append(f"{f.filename} (bukan PDF)")
                continue
            pid = uuid.uuid4().hex[:10]
            nama = secure_filename(f.filename) or "penelitian.pdf"
            nama = f"{pid}_{nama}"
            tujuan = PAPERS / nama
            f.save(str(tujuan))
            teks, halaman, _, _ = ekstrak_teks(tujuan)
            (TEKS / f"{pid}.txt").write_text(teks, encoding="utf-8")
            isian = {"judul": judul, "penulis": penulis, "tahun": tahun} if satu else {}
            db.append({
                "id": pid, "file": nama, "jumlah_hal": halaman,
                "judul": isian.get("judul") or "",
                "penulis": isian.get("penulis") or "",
                "tahun": isian.get("tahun") or "",
                **{k: "" for k, _, _ in KOLOM if k not in ("judul", "penulis", "tahun")},
                "manual": [k for k, v in isian.items() if v],  # diisi sendiri: jangan ditimpa
                "diupload": datetime.now().isoformat(timespec="seconds"),
            })
        simpan_db(db)
    if len(gagal) < len(files):
        mulai_massal()  # file baru langsung diringkas otomatis di latar belakang
    pesan = ("Gagal: " + ", ".join(gagal)) if gagal else ""
    return redirect(url_for("beranda", pesan=pesan))


@app.route("/papers/<path:nama>")
def lihat_pdf(nama):
    return send_from_directory(PAPERS, nama)


# ---------------- ringkas TANPA AI (0 token) ----------------
# Ringkasan = abstrak asli dari PDF. Data pustaka = Crossref (database resmi DOI), lewat DOI di PDF.
POLA_DOI = re.compile(r"\b(10\.\d{4,9}/[^\s\"<>,;]+)", re.I)
JUDUL_ABSTRAK = re.compile(r"(?im)^\s*(?:a\s*b\s*s\s*t\s*r\s*a\s*(?:c\s*t|k)|summary|ringkasan)\b[\s:.\-–—]*")
AKHIR_ABSTRAK = re.compile(
    r"(?im)^\s*(?:key\s*-?\s*words?|kata\s*-?\s*kunci|jel\s+classification|jel\s+codes?|"
    r"(?:1\.?|i\.?)?\s*(?:introduction|pendahuluan|latar\s+belakang)|article\s+info|"
    r"©|copyright|received\b)")


def cari_doi(teks):
    for m in POLA_DOI.finditer(teks[:20000]):
        doi = m.group(1).rstrip(".)]}'")
        if "/" in doi and len(doi) > 8:
            return doi
    return ""


def ambil_abstrak(teks):
    m = JUDUL_ABSTRAK.search(teks[:30000])
    if not m:
        return ""
    sisa = teks[m.end():m.end() + 6000]
    akhir = AKHIR_ABSTRAK.search(sisa, 200)
    abstrak = sisa[:akhir.start()] if akhir else sisa[:2500]
    abstrak = re.sub(r"-\n(?=[a-z])", "", abstrak)       # sambung kata yang terpotong di akhir baris
    abstrak = re.sub(r"\s*\n\s*", " ", abstrak)
    return re.sub(r"\s{2,}", " ", abstrak).strip()


KATA_KECIL = {"a", "an", "and", "as", "at", "but", "by", "for", "in", "nor", "of", "on", "or", "the",
              "to", "with", "from", "into", "vs", "dan", "di", "ke", "dari", "pada", "yang", "untuk", "dengan"}


def rapikan_kapital(teks):
    """Teks yang SELURUHNYA HURUF BESAR diubah jadi Huruf Awal Besar."""
    teks = " ".join((teks or "").split())
    if not teks or not teks.isupper():
        return teks
    kata = teks.lower().split(" ")
    return " ".join(k if (i and k in KATA_KECIL) else k[:1].upper() + k[1:] for i, k in enumerate(kata))


def nama_apa(orang):
    belakang = rapikan_kapital(orang.get("family") or "")
    depan_teks = orang.get("given") or ""
    if not belakang:                                     # hanya nama lengkap: kata terakhir = nama belakang
        bagian = rapikan_kapital(orang.get("name") or "").split()
        belakang, depan_teks = (bagian[-1], " ".join(bagian[:-1])) if bagian else ("", "")
    elif not depan_teks and " " in belakang:
        bagian = belakang.split()
        belakang, depan_teks = bagian[-1], " ".join(bagian[:-1])
    depan = depan_teks.replace("-", " ").replace(".", " ").split()
    inisial = " ".join(f"{d[0].upper()}." for d in depan if d)
    return f"{belakang}, {inisial}" if inisial else belakang


def gabung_penulis(nama):
    nama = [n for n in nama if n]
    if len(nama) <= 1:
        return "".join(nama)
    if len(nama) > 20:                                   # aturan APA 7: 19 pertama ... terakhir
        return ", ".join(nama[:19]) + ", . . . " + nama[-1]
    return ", ".join(nama[:-1]) + ", & " + nama[-1]


def data_crossref(doi):
    import urllib.parse
    import urllib.request
    url = "https://api.crossref.org/works/" + urllib.parse.quote(doi, safe="/")
    req = urllib.request.Request(url, headers={"User-Agent": "WebsitePenelitian/1.0 (lokal)"})
    with urllib.request.urlopen(req, timeout=20) as r:
        w = json.loads(r.read().decode("utf-8"))["message"]
    tanggal = (w.get("published-print") or w.get("published-online") or w.get("issued") or {}).get("date-parts") or [[None]]
    jenis = {"journal-article": "jurnal", "proceedings-article": "prosiding", "book": "buku",
             "book-chapter": "buku", "monograph": "buku", "dissertation": "disertasi"}.get(w.get("type"), "jurnal")
    return {
        "judul": rapikan_kapital(bersihkan_teks((w.get("title") or [""])[0])),
        "penulis": gabung_penulis([nama_apa(a) for a in w.get("author", [])]),
        "tahun": str(tanggal[0][0] or ""),
        "jenis": jenis,
        "jurnal": bersihkan_teks((w.get("container-title") or [""])[0]),
        "volume": bersihkan_teks(w.get("volume", "")),
        "nomor": bersihkan_teks(w.get("issue", "")),
        "halaman": rapikan_halaman(w.get("page", "")),
        "doi": bersihkan_doi(doi),
    }


# ---------------- folder "PDF Rapi" (salinan PDF dengan nama yang rapi) ----------------
POLA_INISIAL = re.compile(r"^([A-Z][a-z]?\.\s*-?\s*)+$")


def nama_belakang_penulis(penulis):
    """'Akhmadi, Sanusi, F., & Dony' -> ['Akhmadi', 'Sanusi', 'Dony'] (nama tunggal tanpa inisial ikut dihitung)."""
    orang = []
    for b in (x.strip() for x in re.split(r",|&", penulis or "")):
        if not b:
            continue
        if POLA_INISIAL.match(b) and orang and not orang[-1][1]:
            orang[-1] = (orang[-1][0], b)
        else:
            orang.append((b, ""))
    return [o[0] for o in orang]


def label_penulis(penulis):
    """'Hasnie, S. S. A., Collazzo, P., & Gillani, A. A.' -> 'Hasnie dkk.'"""
    belakang = nama_belakang_penulis(penulis)
    if not belakang:
        return ""
    if len(belakang) == 1:
        return belakang[0]
    if len(belakang) == 2:
        return f"{belakang[0]} & {belakang[1]}"
    return f"{belakang[0]} dkk."


def aman_windows(teks):
    teks = re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", teks or "")
    return " ".join(teks.split()).strip(" .")


def nama_rapi(p):
    """Nama file baru, atau "" jika data belum cukup (minimal penulis/judul dan tahun)."""
    penulis = aman_windows(label_penulis(bersih(p.get("penulis"))))
    tahun = aman_windows(bersih(p.get("tahun"))) or "t.t."
    judul = aman_windows(bersih(p.get("judul")))
    jurnal = aman_windows(bersih(p.get("jurnal")) or bersih(p.get("institusi")))
    if not (penulis or judul):
        return ""
    awal = f"{penulis or 'Anonim'} ({tahun})"
    jurnal = potong(jurnal, 70)
    sisa = 190 - len(awal) - len(jurnal) - 6               # batas aman panjang nama file Windows
    judul = potong(judul, max(sisa, 50))
    bagian = [awal] + [b for b in (judul, jurnal) if b]
    return " - ".join(bagian) + ".pdf"


def rapikan_entri(p, db):
    """Menyalin PDF ke FOLDER_RAPI (nama rapi) dan ke folder hasil skrining. Panggil di dalam `lock`, lalu simpan_db(db)."""
    _salin_rapi(p, db)
    sinkron_skrining(p)


def sinkron_skrining(p):
    """Disertakan -> "PDF Lolos Skrining", Dikecualikan -> "PDF Tidak Lolos Skrining", status lain -> tidak di keduanya."""
    nama = p.get("file_rapi") or p["file"]
    tujuan = {"masuk": FOLDER_LOLOS, "keluar": FOLDER_TIDAK}.get(p.get("slr") or "")
    lama = p.get("file_skrining") or ""
    for folder in (FOLDER_LOLOS, FOLDER_TIDAK):
        for f in {lama, nama} - {""}:
            if (folder / f).exists() and not (folder == tujuan and f == nama):
                (folder / f).unlink()
    sumber = PAPERS / p["file"]
    if tujuan and sumber.exists():
        tujuan.mkdir(exist_ok=True)
        if not (tujuan / nama).exists():
            shutil.copy2(sumber, tujuan / nama)
        p["file_skrining"] = nama
    else:
        p.pop("file_skrining", None)


def _salin_rapi(p, db):
    nama = nama_rapi(p)
    lama = p.get("file_rapi") or ""
    if not nama:
        return
    terpakai = {q.get("file_rapi") for q in db if q is not p}
    dasar, n = nama[:-4], 2
    while nama in terpakai:
        nama, n = f"{dasar} ({n}).pdf", n + 1
    sumber = PAPERS / p["file"]
    if not sumber.exists():
        return
    FOLDER_RAPI.mkdir(exist_ok=True)
    if lama and lama != nama and (FOLDER_RAPI / lama).exists():
        (FOLDER_RAPI / lama).unlink()
    if lama != nama or not (FOLDER_RAPI / nama).exists():
        shutil.copy2(sumber, FOLDER_RAPI / nama)
    p["file_rapi"] = nama


def proses_ringkas(pid):
    """Meringkas satu penelitian TANPA AI. Mengembalikan pesan galat, atau "" jika berhasil."""
    p = cari(muat_db(), pid)
    if not p:
        return "Penelitian tidak ditemukan."
    teks_file = TEKS / f"{pid}.txt"
    teks = teks_file.read_text(encoding="utf-8") if teks_file.exists() else ""
    if len(teks.strip()) < 200:
        return ("Teks PDF tidak bisa dibaca (kemungkinan PDF hasil scan/gambar). "
                "Isi data lewat \"Edit data\".")
    abstrak = ambil_abstrak(teks)
    doi = bersih(p.get("doi")) or cari_doi(teks)
    data, catatan = {}, []
    if not doi:
        try:
            doi = crossref_cari_judul(teks)
        except Exception:
            doi = ""
    if doi:
        try:
            data = data_crossref(variasi_doi(doi)[0])
        except Exception as e:
            catatan.append(f"Data pustaka dari DOI {doi} tidak bisa diambil ({type(e).__name__}). "
                           "Cek koneksi internet lalu klik \"Ringkas ulang\", atau isi lewat \"Edit data\".")
            data = {"doi": doi}
    else:
        catatan.append("DOI tidak ditemukan di PDF, jadi judul/penulis/tahun perlu diisi lewat \"Edit data\".")
    if not abstrak:
        catatan.append("Bagian abstrak tidak ditemukan di PDF.")
    if not abstrak and not data.get("judul"):
        return " ".join(catatan)
    ringkasan = "## Abstrak\n" + (abstrak or "_Tidak ditemukan._") + "\n\n"
    ringkasan += "_Ringkasan otomatis tanpa AI: abstrak asli dari PDF" + \
                 (", data pustaka dari Crossref (DOI)._" if data.get("judul") else "._")
    if catatan:
        ringkasan += "\n\n> " + " ".join(catatan)
    meta = {k: data.get(kunci, "") for kunci, k, _ in KOLOM}
    (RINGKASAN / f"{pid}.md").write_text(ringkasan, encoding="utf-8")
    with lock:
        db = muat_db()
        q = cari(db, pid)
        if q:
            for kunci, k, _ in KOLOM:
                nilai = bersih(meta.get(k, ""))
                if nilai and kunci not in q.get("manual", []):
                    q[kunci] = nilai
            rapikan_entri(q, db)
            simpan_db(db)
    return ""


# ---------------- lengkapi data pustaka otomatis ----------------
def norm_judul(t):
    return " ".join(re.sub(r"[^a-z0-9]+", " ", bersihkan_teks(t).lower()).split())


def variasi_doi(doi):
    """DOI yang tertulis ganda di PDF ('10.17977/10.17977/um070...') juga dicoba tanpa prefiks ganda."""
    doi = bersihkan_doi(doi) if doi else ""
    if not doi:
        return []
    v = [doi]
    m = re.match(r"^(10\.\d{4,9})/\1/(.+)$", doi)
    if m:
        v.insert(0, f"{m.group(1)}/{m.group(2)}")
    return list(dict.fromkeys(v))


def crossref_cari_judul(teks):
    """Mencari DOI di Crossref dari teks halaman pertama; hanya diterima jika judulnya tertulis di halaman itu."""
    import urllib.parse
    import urllib.request
    awal = norm_judul(teks[:6000])
    kueri = " ".join(teks[:700].split())[:350]
    url = ("https://api.crossref.org/works?rows=8&select=DOI,title&query.bibliographic="
           + urllib.parse.quote(kueri))
    req = urllib.request.Request(url, headers={"User-Agent": "WebsitePenelitian/1.0 (lokal)"})
    with urllib.request.urlopen(req, timeout=20) as r:
        item = json.loads(r.read().decode("utf-8"))["message"].get("items", [])
    for it in item:
        jt = norm_judul((it.get("title") or [""])[0])
        if len(jt.split()) >= 4 and jt in awal:
            return it.get("DOI", "")
    return ""


def meta_ai(teks):
    prompt = ("Berikut teks halaman awal sebuah artikel ilmiah. Ambil data pustakanya dari teks ini saja. "
              "Jangan menebak: kosongkan (tulis -) nilai yang tidak tercantum. Jawab HANYA dengan blok berikut.\n\n"
              "<<<META\nJUDUL: (judul lengkap, huruf kapital seperti kalimat judul biasa, bukan HURUF BESAR SEMUA)\n"
              "PENULIS: (format APA 7: Nama Belakang, Inisial. Pisahkan dengan koma, & sebelum penulis terakhir. "
              "Hapus angka afiliasi. Nama tunggal ditulis apa adanya)\nTAHUN:\nJENIS: (jurnal / prosiding / skripsi / "
              "tesis / disertasi / buku)\nJURNAL: (nama lengkap jurnal)\nVOLUME:\nNOMOR:\nHALAMAN: (mis. 297-308)\n"
              "DOI:\nINSTITUSI: (hanya untuk skripsi/tesis)\nMETA>>>\n\nTEKS:\n" + teks[:7000])
    _, meta = pisah_meta(jalankan_claude(prompt))
    return {kunci: bersih(meta.get(K, "")) for kunci, K, _ in KOLOM}


def perlu_pustaka(p):
    return not all(bersih(p.get(k)) for k in ("judul", "penulis", "tahun"))


def lengkapi_pustaka(pid, pakai_ai=True):
    """Mengisi kolom pustaka yang masih kosong: Crossref (DOI) -> Crossref (cari judul) -> AI.
    Kolom yang sudah terisi atau diedit manual tidak diubah. Mengembalikan sumber datanya."""
    p = cari(muat_db(), pid)
    teks_file = TEKS / f"{pid}.txt"
    teks = teks_file.read_text(encoding="utf-8") if teks_file.exists() else ""
    data, sumber = {}, []
    doi_pdf = bersih(p.get("doi")) or cari_doi(teks)
    for d in variasi_doi(doi_pdf):
        try:
            data = data_crossref(d)
            sumber.append("Crossref (DOI)")
            break
        except Exception:
            pass
    if not data.get("judul") and teks.strip():
        try:
            d = crossref_cari_judul(teks)
            if d:
                data = data_crossref(d)
                sumber.append("Crossref (cari judul)")
        except Exception:
            pass
    if doi_pdf and not data.get("doi"):
        data["doi"] = variasi_doi(doi_pdf)[0]
    kurang = [k for k in ("judul", "penulis", "tahun", "jurnal") if not (bersih(data.get(k)) or bersih(p.get(k)))]
    if kurang and pakai_ai and teks.strip() and cari_claude():
        ai = meta_ai(teks)
        if ai.get("judul"):
            ai["judul"] = rapikan_kapital(ai["judul"])
        if ai.get("halaman"):
            ai["halaman"] = rapikan_halaman(ai["halaman"])
        for k, v in ai.items():
            if v and not bersih(data.get(k)):
                data[k] = v
        sumber.append("AI dari halaman pertama PDF")
    with lock:
        db = muat_db()
        q = cari(db, pid)
        if q:
            for kunci, _, _ in KOLOM:
                nilai = bersih(data.get(kunci, ""))
                if nilai and kunci not in q.get("manual", []) and not bersih(q.get(kunci)):
                    q[kunci] = nilai
            if q.get("doi") and "doi" not in q.get("manual", []) and variasi_doi(q["doi"])[0] != bersihkan_doi(q["doi"]):
                q["doi"] = variasi_doi(q["doi"])[0]        # prefiks DOI yang tertulis ganda di PDF
            # DOI di PDF salah/tidak terdaftar, tetapi Crossref menemukan DOI yang benar lewat judul
            if (sumber and sumber[0].startswith("Crossref") and data.get("doi") and "doi" not in q.get("manual", [])
                    and bersihkan_doi(q.get("doi") or "") != bersihkan_doi(data["doi"])):
                q["doi"] = data["doi"]
            if sumber:
                q["sumber_pustaka"] = " + ".join(sumber)
            rapikan_entri(q, db)
            simpan_db(db)
    return " + ".join(sumber) or "tidak ditemukan"


@app.route("/lengkapi-pustaka", methods=["POST"])
def lengkapi_pustaka_semua():
    if massal["jalan"]:
        return jsonify(ok=False, galat="Ringkasan massal sedang berjalan. Tunggu sampai selesai, lalu coba lagi.")
    target = [p["id"] for p in muat_db() if perlu_pustaka(p)]
    if not target:
        return jsonify(ok=False, galat="Semua artikel sudah punya judul, penulis, dan tahun.")
    hasil = {pid: lengkapi_pustaka(pid) for pid in target}
    sisa = sum(1 for p in muat_db() if p["id"] in hasil and perlu_pustaka(p))
    return jsonify(ok=True, hasil=hasil, sisa=sisa)


# ---------------- ringkas semua (berjalan di latar belakang) ----------------
massal = {"jalan": False, "berhenti": False, "total": 0, "selesai": 0, "berhasil": 0,
          "sekarang": "", "gagal": [], "catatan": ""}
massal_lock = threading.Lock()


def belum_diringkas():
    return [p["id"] for p in muat_db() if not (RINGKASAN / f"{p['id']}.md").exists()]


def kerja_massal():
    """Meringkas satu per satu. File yang diupload saat proses berjalan ikut dikerjakan."""
    dicoba = set()
    while True:
        if massal["berhenti"]:
            massal["catatan"] = "Dihentikan. Penelitian yang sudah diringkas tetap tersimpan."
            break
        with massal_lock:
            antre = [pid for pid in belum_diringkas() if pid not in dicoba]
            massal["total"] = massal["selesai"] + len(antre)
            if not antre:
                massal["catatan"] = "Selesai."
                massal["jalan"] = False   # diubah di dalam kunci: upload baru tidak akan terlewat
                massal["sekarang"] = ""
                return
        pid = antre[0]
        dicoba.add(pid)
        p = cari(muat_db(), pid)
        if not p:
            continue
        massal["sekarang"] = p.get("judul") or p["file"]
        galat = proses_ringkas(pid)
        massal["selesai"] += 1
        if galat:
            massal["gagal"].append(f"{p['file']}: {galat[:300]}")
        else:
            massal["berhasil"] += 1
    massal["jalan"] = False
    massal["sekarang"] = ""


def mulai_massal():
    """Menjalankan peringkasan di latar belakang. Mengembalikan pesan galat, atau "" jika jalan."""
    with massal_lock:
        if massal["jalan"]:
            return ""   # sudah berjalan: file baru otomatis ikut diantre
        if not belum_diringkas():
            return "Semua penelitian sudah diringkas."
        massal.update(jalan=True, berhenti=False, total=0, selesai=0, berhasil=0,
                      sekarang="", gagal=[], catatan="")
        threading.Thread(target=kerja_massal, daemon=True).start()
    return ""


@app.route("/ringkas-semua", methods=["POST"])
def ringkas_semua():
    galat = mulai_massal()
    return jsonify(ok=not galat, galat=galat)


@app.route("/ringkas-semua/status")
def status_massal():
    return jsonify(massal)


@app.route("/ringkas-semua/stop", methods=["POST"])
def stop_massal():
    massal["berhenti"] = True
    return jsonify(ok=True)


@app.route("/ringkas/<pid>", methods=["POST"])
def ringkas(pid):
    galat = proses_ringkas(pid)
    return jsonify(ok=not galat, galat=galat)


KESIMPULAN_PER_ARTIKEL = 2500      # karakter ringkasan per artikel yang dikirim ke Claude


def bahan_kesimpulan(db, cakupan):
    """Menyusun bahan sintesis. cakupan: 'disertakan' (status SLR Disertakan) atau 'semua' (semua yang sudah diringkas)."""
    bagian = []
    pilih = [p for p in db if p.get("slr") == "masuk"] if cakupan == "disertakan" else db
    for p in urut_pustaka(pilih):
        f = RINGKASAN / f"{p['id']}.md"
        ringkas = f.read_text(encoding="utf-8").strip() if f.exists() else ""
        ekstrak = [f"- {label}: {p[k]}" for k, label in EKSTRAKSI if (p.get(k) or "").strip()]
        ekstrak += [f"- {label}: {pil[p[k]]}" for k, label, pil in SINTESIS if p.get(k)]
        if not (ringkas or ekstrak):
            continue
        kat = nilai_kualitas(p)[1]
        if kat:
            ekstrak.append(f"- Kualitas: {kat}")
        if len(ringkas) > KESIMPULAN_PER_ARTIKEL:
            ringkas = potong(ringkas, KESIMPULAN_PER_ARTIKEL)
        label = f"{sitasi(p)} - {bersih(p.get('judul')) or p['file']}"
        bagian.append(f"### Penelitian {len(bagian) + 1}: {label}\n" + "\n".join(ekstrak) +
                      ("\n\n" + ringkas if ringkas else ""))
    return bagian


@app.route("/kesimpulan", methods=["POST"])
def kesimpulan():
    db = muat_db()
    cakupan = request.form.get("cakupan") or ("disertakan" if any(p.get("slr") == "masuk" for p in db) else "semua")
    bagian = bahan_kesimpulan(db, cakupan)
    if not bagian:
        return jsonify(ok=False, galat="Tidak ada penelitian yang bisa disintesis untuk pilihan ini "
                                       "(belum diringkas / belum ada yang Disertakan).")
    prot = muat_protokol()
    konteks = []
    if prot.get("judul_slr"):
        konteks.append(f"Topik tinjauan: {prot['judul_slr']}")
    if prot.get("pertanyaan"):
        konteks.append(f"Pertanyaan penelitian:\n{prot['pertanyaan']}")
    if prot.get("inklusi"):
        konteks.append(f"Kriteria inklusi:\n{prot['inklusi']}")
    dasar = ("artikel yang DISERTAKAN dalam SLR" if cakupan == "disertakan"
             else "semua artikel yang sudah diringkas (termasuk yang belum/tidak disertakan)")
    prompt = (
        "Kamu adalah asisten peneliti untuk systematic literature review (SLR). Sesuaikan istilah dan analisis "
        "dengan bidang studi pada topik di bawah; jangan mengasumsikan bidang lain.\n\n"
        + ("\n\n".join(konteks) + "\n\n" if konteks else "")
        + f"Berikut data {len(bagian)} {dasar}. Buat SINTESIS LINTAS STUDI dalam BAHASA INDONESIA, format Markdown, "
        "dengan bagian:\n\n"
        "## Gambaran Umum\n(2-4 kalimat: cakupan studi, negara, periode, dan metode)\n\n"
        "## Tabel Perbandingan\n(tabel Markdown: Penulis (Tahun) | Negara/Konteks | Desain & Sampel | "
        "Ukuran/Variabel Utama | Hasil Utama; satu baris per studi)\n\n"
        "## Jawaban atas Pertanyaan Penelitian\n(satu subbagian per pertanyaan penelitian jika ada)\n\n"
        "## Persamaan\n\n## Perbedaan\n\n## Research Gap (Celah Penelitian)\n\n"
        "## Saran untuk Penelitian Berikutnya\n\n## Kesimpulan\n\n"
        "Aturan: sebut penelitian dengan format (Penulis, Tahun). Gunakan HANYA informasi dari data di bawah. "
        "Jangan mengarang angka. Format list: beri satu baris kosong sebelum setiap list, dan menjorokkan list "
        "bersarang tepat 4 spasi. Langsung tulis sintesisnya tanpa kalimat pembuka.\n\n"
        "===== DATA PENELITIAN =====\n\n" + "\n\n".join(bagian)
    )
    try:
        hasil = jalankan_claude(prompt[:MAKS_KARAKTER * 2])
    except Exception as e:
        return jsonify(ok=False, galat=str(e))
    KESIMPULAN_FILE.write_text(hasil, encoding="utf-8")
    (DATA / "kesimpulan_info.json").write_text(json.dumps({"cakupan": cakupan, "jumlah": len(bagian)}), encoding="utf-8")
    return jsonify(ok=True)


@app.route("/edit/<pid>", methods=["POST"])
def edit(pid):
    with lock:
        db = muat_db()
        p = cari(db, pid)
        if p:
            manual = set(p.get("manual", []))
            for kunci, _, _ in KOLOM:
                baru = bersihkan_teks(request.form.get(kunci, ""))
                if kunci == "halaman":
                    baru = rapikan_halaman(baru)
                if baru != (p.get(kunci) or ""):
                    p[kunci] = baru
                    if baru:
                        manual.add(kunci)      # diisi sendiri: tidak akan ditimpa saat Ringkas ulang
                    else:
                        manual.discard(kunci)  # dikosongkan: boleh diisi otomatis lagi
            p["manual"] = sorted(manual)
            rapikan_entri(p, db)   # nama file di folder "PDF Rapi" ikut diperbarui
            simpan_db(db)
    return redirect(url_for("beranda") + f"#baris-{pid}")


@app.route("/rapikan-semua", methods=["POST"])
def rapikan_semua():
    with lock:
        db = muat_db()
        for p in db:
            rapikan_entri(p, db)
        simpan_db(db)
    return redirect(url_for("beranda") + "#folder-rapi")


@app.route("/perbarui-excel", methods=["POST"])
def perbarui_excel_route():
    perbarui_excel(muat_db())
    return redirect(url_for("beranda") + "#folder-rapi")


@app.route("/buka-excel", methods=["POST"])
def buka_excel():
    if not EXCEL_DAFTAR.exists():
        perbarui_excel(muat_db())
    if EXCEL_DAFTAR.exists():
        os.startfile(str(EXCEL_DAFTAR))   # membuka di Microsoft Excel
    return redirect(url_for("beranda") + "#folder-rapi")


@app.route("/buka-folder", methods=["POST"])
def buka_folder():
    folder = {"lolos": FOLDER_LOLOS, "tidak": FOLDER_TIDAK}.get(request.args.get("f", ""), FOLDER_RAPI)
    folder.mkdir(exist_ok=True)
    os.startfile(str(folder))   # membuka folder di Windows Explorer
    return redirect(url_for("beranda") + "#folder-rapi")


@app.route("/unduh/matriks.xlsx")
def unduh_matriks():
    buf = BytesIO()
    buat_matriks(muat_db()).save(buf)
    buf.seek(0)
    nama = f"Matriks-Literatur-{datetime.now():%Y-%m-%d}.xlsx"
    return send_file(buf, as_attachment=True, download_name=nama,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def sitasi(p):
    return f"{label_penulis(p.get('penulis')) or bersih(p.get('judul'))[:40] or p.get('file', '')} ({p.get('tahun') or 't.t.'})"


def daftar_sitasi(artikel):
    return "; ".join(sitasi(p) for p in sorted(artikel, key=lambda p: (str(p.get("tahun") or ""), p.get("penulis") or "")))


RUJUKAN_METODE = [
    ("Campbell", "Campbell, M., McKenzie, J. E., Sowden, A., Katikireddi, S. V., Brennan, S. E., Ellis, S., "
     "Hartmann-Boyce, J., Ryan, R., Shepperd, S., Thomas, J., Welch, V., & Thomson, H. (2020). Synthesis without "
     "meta-analysis (SWiM) in systematic reviews: Reporting guideline. <i>BMJ</i>, <i>368</i>, l6890. "
     "https://doi.org/10.1136/bmj.l6890"),
    ("McKenzie", "McKenzie, J. E., & Brennan, S. E. (2019). Synthesizing and presenting findings using other methods. "
     "Dalam J. P. T. Higgins, J. Thomas, J. Chandler, M. Cumpston, T. Li, M. J. Page, & V. A. Welch (Ed.), "
     "<i>Cochrane handbook for systematic reviews of interventions</i> (Edisi ke-2, hlm. 321&ndash;347). Wiley. "
     "https://doi.org/10.1002/9781119536604.ch12"),
    ("Page", "Page, M. J., McKenzie, J. E., Bossuyt, P. M., Boutron, I., Hoffmann, T. C., Mulrow, C. D., Shamseer, L., "
     "Tetzlaff, J. M., Akl, E. A., Brennan, S. E., Chou, R., Glanville, J., Grimshaw, J. M., Hr&oacute;bjartsson, A., "
     "Lalu, M. M., Li, T., Loder, E. W., Mayo-Wilson, E., McDonald, S., &hellip; Moher, D. (2021). The PRISMA 2020 "
     "statement: An updated guideline for reporting systematic reviews. <i>BMJ</i>, <i>372</i>, n71. "
     "https://doi.org/10.1136/bmj.n71"),
]


def persen(n, total):
    return f"{n / total * 100:.1f}".replace(".", ",") if total else "0,0"


def gabung_kata(daftar):
    daftar = [x for x in daftar if x]
    if len(daftar) <= 1:
        return "".join(daftar)
    return ", ".join(daftar[:-1]) + (", dan " if len(daftar) > 2 else " dan ") + daftar[-1]


def nama_negara_teks(n):
    m = re.match(r"^(\d+)\s+negara\s*(\((.*)\))?", n)
    return f"satu studi lintas {m.group(1)} negara{' (' + m.group(3) + ')' if m.group(3) else ''}" if m else n


METODE_UMUM = [
    ("regresi", r"regresi|regression"),
    ("uji beda (uji t/ANOVA/Mann-Whitney)", r"t-test|uji t\b|anova|mann-whitney|wilcoxon|uji beda"),
    ("SEM/PLS", r"\bsem\b|\bpls\b|structural equation"),
    ("eksperimen/kuasi-eksperimen", r"eksperimen|experiment"),
    ("survei/kuesioner", r"survei|survey|kuesioner|questionnaire"),
    ("wawancara/analisis tematik", r"wawancara|interview|tematik|thematic"),
    ("rasio Sharpe/Treynor/Jensen", r"sharpe|treynor|jensen"),
    ("model multifaktor", r"fama|carhart|multifaktor|four-factor|empat faktor"),
    ("DEA", r"\bdea\b"),
    ("regresi panel", r"panel"),
    ("statistik deskriptif", r"deskriptif|descriptive"),
    ("meta-analisis", r"meta-anal"),
]
POLA_KUALITATIF = r"kualitatif|qualitative|wawancara|interview|fenomenolog|studi kasus|case study|tematik|thematic"
POLA_KUANTITATIF = (r"kuantitatif|quantitative|regresi|regression|t-test|uji t\b|anova|survei|survey|eksperimen|"
                    r"experiment|sharpe|panel|korelasi|correlation|\bsem\b|\bpls\b")


def kutip_kurung(artikel):
    urut = sorted(artikel, key=lambda p: (str(p.get("tahun") or ""), p.get("penulis") or ""))
    return "(" + "; ".join(f"{label_penulis(p.get('penulis')) or 'Anonim'}, {p.get('tahun') or 't.t.'}" for p in urut) + ")"


def hitung_kata(masuk, pola_daftar, kolom):
    hasil = []
    for nama, pola in pola_daftar:
        n = sum(1 for p in masuk if re.search(pola, " ".join(str(p.get(k) or "") for k in kolom), re.I))
        if n:
            hasil.append((nama, n))
    return sorted(hasil, key=lambda x: -x[1])


def tanpa_label_rq(rq):
    return re.sub(r"^\s*RQ\s*\d+\s*[:.)-]\s*", "", rq).strip()


def jadi_tujuan(rq):
    q = re.sub(r"^\s*RQ\s*\d+\s*[:.)-]\s*", "", rq).strip().rstrip("?").strip()
    if re.match(r"(?i)bagaimana\s", q):
        return "Menganalisis " + q[10:].strip() + "."
    if re.match(r"(?i)faktor apa(\s+saja)?\s+yang\s", q):
        return "Mengidentifikasi faktor yang " + re.sub(r"(?i)^faktor apa(\s+saja)?\s+yang\s+", "", q) + "."
    if re.match(r"(?i)apakah\s", q):
        return "Menguji apakah " + q[7:].strip() + "."
    return "Menjawab pertanyaan: " + q + "."


def teks_inline(t):
    """Satu baris Markdown sederhana -> HTML aman (**tebal**, *miring*), tanpa penanda daftar di depannya."""
    t = re.sub(r"^\s*([-*•]|\d+[.)])\s+", "", t or "").strip()
    h = str(escape(t))
    h = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", h)
    return re.sub(r"\*(.+?)\*", r"<i>\1</i>", h)


def baris_protokol(prot, kunci):
    return [b for b in (prot.get(kunci) or "").splitlines() if b.strip()]


def rujukan_tambahan(prot):
    return [teks_inline(b) for b in baris_protokol(prot, "rujukan_tambahan")]


def pico_html(prot):
    e = lambda t: str(escape(t or ""))
    if (prot.get("pico") or "").strip():
        return "Fokus tinjauan dirumuskan dengan kerangka berikut: " + e(prot["pico"].strip())
    kon = e(TOPIK.get("konteks")) or "[isi]"
    if TOPIK["jenis"] == "perbandingan":
        return (f"Fokus tinjauan dirumuskan dengan kerangka PICO: <i>Population</i> = [isi]; <i>Intervention</i> = "
                f"{e(TOPIK['a'])}; <i>Comparison</i> = {e(TOPIK['b'])}; <i>Outcome</i> = [isi]; <i>Context</i> = {kon}. "
                "[Sesuaikan bila perlu.]")
    return (f"Fokus tinjauan dirumuskan dengan kerangka PICO: <i>Population</i> = [isi]; <i>Intervention/Exposure</i> = "
            f"{e(TOPIK['a'])}; <i>Comparison</i> = [isi atau tidak ada]; <i>Outcome</i> = {e(TOPIK['b'])}; "
            f"<i>Context</i> = {kon}. [Sesuaikan bila perlu.]")


def aturan_sintesis_html():
    e = lambda t: str(escape(t or ""))
    if TOPIK["jenis"] == "perbandingan":
        dua = (f"<li><b>{e(ARAH['syariah'])}</b> atau <b>{e(kecil(ARAH['konvensional']))}</b>: kesimpulan penulis dan "
               "mayoritas ukuran yang diuji menunjukkan keunggulan salah satu kelompok;</li>")
        sama = f"<li><b>{e(ARAH['sama'])}</b>: tidak ada perbedaan yang signifikan secara statistik;</li>"
    else:
        dua = (f"<li><b>{e(ARAH['syariah'])}</b> atau <b>{e(kecil(ARAH['konvensional']))}</b>: pengaruh signifikan "
               "secara statistik dengan arah tersebut pada mayoritas ukuran yang diuji;</li>")
        sama = f"<li><b>{e(ARAH['sama'])}</b>: tidak ada pengaruh yang signifikan secara statistik;</li>"
    faktor = e(kecil(TOPIK["judul_faktor"])) + (f" ({e(TOPIK['rq_faktor'])})" if TOPIK["rq_faktor"] else "")
    return ("<p>Karena ukuran, desain, dan metode antarstudi beragam, meta-analisis tidak memungkinkan. Temuan "
            "disintesis secara naratif dengan <i>vote counting</i> berdasarkan arah efek (McKenzie &amp; Brennan, 2019) "
            "dan dilaporkan mengikuti pedoman SWiM (Campbell dkk., 2020). Aturan klasifikasinya sebagai berikut:</p><ul>"
            + dua + sama +
            "<li><b>Campuran</b>: hasil berbeda antarukuran, antarkelompok, atau antarsubperiode;</li>"
            f"<li><b>{e(ARAH['tidak'])}</b>: studi tidak {e(TOPIK['kerja'])} secara langsung; studi ini dipakai untuk "
            f"membahas {faktor}, bukan untuk vote counting.</li></ul>")


def variabel_terbanyak(artikel, minimal=2):
    hit = {}
    for p in artikel:
        teks = re.split(r"\bterhadap\b|\bon\b", p.get("variabel") or "")[0]
        bagian = {re.sub(r"\(.*?\)", "", x).strip(" .:").lower()
                  for x in re.split(r",|;|/|\bdan\b|\band\b|&", teks)}
        for b in bagian:
            if 2 < len(b) < 40:
                hit[b] = hit.get(b, 0) + 1
    return sorted([(k, n) for k, n in hit.items() if n >= minimal], key=lambda x: -x[1])


def bab_pendahuluan_tinjauan(prot, v, pr):
    """HTML BAB I dan BAB II. Bagian yang tidak bisa diturunkan dari data diberi [kurung siku]."""
    e = lambda t: str(escape(t or ""))
    masuk = v["masuk"]
    grup = {b["kunci"]: b["artikel"] for b in v["arah"]}
    kr = [p for p in masuk if bahas_krisis(p)]
    kr_a = [p for p in kr if p.get("arah_krisis") == "syariah"]
    tahun = sorted(int(p["tahun"]) for p in masuk if str(p.get("tahun") or "").isdigit())
    rq = [b.strip() for b in (prot.get("pertanyaan") or "").splitlines() if b.strip()]
    impor, rencana = sumber_database(prot)
    frasa = e(TOPIK["frasa"])
    o = []
    t = o.append

    # =========================== BAB I ===========================
    t("<h2>BAB I PENDAHULUAN</h2><h3>1.1 Latar belakang</h3>")
    if (prot.get("latar_belakang") or "").strip():
        t(str(html(prot["latar_belakang"])))
    else:
        t("<p>[Tulis latar belakang: fenomena dan data terkini tentang topik, serta mengapa topik ini penting. Isian "
          "&ldquo;BAB I: paragraf pembuka&rdquo; di Protokol SLR otomatis masuk ke sini.]</p>")
    kal = [f"{e(ARAH[k].lower())} {e(kutip_kurung(grup[k]))}"
           for k in ("syariah", "konvensional", "sama", "campuran") if grup.get(k)]
    if kal:
        awal = (f"Bukti empiris mengenai {frasa} belum seragam. Sebagian penelitian menyimpulkan " if len(kal) > 1
                else f"Bukti empiris mengenai {frasa} masih terbatas. Penelitian yang ada menyimpulkan ")
        t("<p>" + awal + gabung_kata(kal) + ". Perbedaan hasil dapat muncul karena perbedaan negara, periode, subjek, "
          "dan metode yang digunakan.</p>")
    if kr:
        kon = e(kecil(TOPIK["konteks"]))
        t(f"<p>Temuan tersebut juga perlu dilihat pada konteks {kon}. Sebanyak {len(kr)} studi membahas konteks ini"
          + (f"; sebagian di antaranya menyimpulkan {e(ARAH['syariah'].lower())} {e(kutip_kurung(kr_a))}" if kr_a else "")
          + ". Oleh karena itu, konteks ini dianalisis tersendiri dalam penelitian ini.</p>")
    t("<p>Banyaknya temuan yang tersebar dan saling berbeda menuntut adanya tinjauan yang mengumpulkan, menilai "
      "kualitas, dan menyintesis bukti secara sistematis dan transparan. Oleh karena itu, penelitian ini melakukan "
      "<i>systematic literature review</i> (SLR) yang dilaporkan mengikuti pedoman PRISMA 2020 (Page dkk., 2021)"
      f"{' terhadap studi yang terbit pada ' + str(tahun[0]) + '&ndash;' + str(tahun[-1]) if tahun else ''}. "
      "[Sebutkan review atau meta-analisis sebelumnya yang relevan, lalu jelaskan celah yang diisi penelitian ini.]</p>")

    t("<h3>1.2 Rumusan masalah</h3>")
    if rq:
        t("<p>Berdasarkan latar belakang tersebut, rumusan masalah penelitian ini adalah sebagai berikut.</p><ol>" +
          "".join(f"<li>{e(tanpa_label_rq(q))}</li>" for q in rq) + "</ol>")
    else:
        t("<p>[Tuliskan rumusan masalah di Protokol SLR.]</p>")
    t("<h3>1.3 Tujuan penelitian</h3>")
    if rq:
        t("<p>Sesuai rumusan masalah, tujuan penelitian ini adalah sebagai berikut.</p><ol>" +
          "".join(f"<li>{e(jadi_tujuan(q))}</li>" for q in rq) + "</ol>")
    else:
        t("<p>[Tuliskan tujuan penelitian.]</p>")
    t(f"<h3>1.4 Manfaat penelitian</h3><ol><li><b>Manfaat teoretis</b>: memberikan sintesis bukti terkini tentang "
      f"{frasa}, serta memetakan celah penelitian yang dapat ditindaklanjuti.</li>")
    manfaat = baris_protokol(prot, "manfaat")
    t("".join(f"<li>{teks_inline(m)}</li>" for m in manfaat) if manfaat else
      "<li>[Tambahkan manfaat praktis bagi pihak terkait. Isian &ldquo;BAB I: manfaat praktis&rdquo; di Protokol SLR "
      "otomatis masuk ke sini.]</li>")
    t("</ol><h3>1.5 Batasan penelitian</h3><ol>")
    t(f"<li>Sumber literatur adalah basis data {e(impor or rencana) or '[nama database]'}"
      f"{', ditambah artikel yang diperoleh melalui metode lain' if pr.get('lain_identifikasi') else ''}.</li>")
    if prot.get("rentang"):
        t(f"<li>Artikel yang ditinjau terbit pada rentang tahun {e(prot['rentang'])}.</li>")
    t("<li>Artikel yang ditinjau adalah artikel dengan data empiris yang memenuhi kriteria inklusi pada subbab 3.3.</li>"
      "<li>Sintesis dilakukan secara naratif dengan <i>vote counting</i> berdasarkan arah temuan, bukan "
      "meta-analisis besar efek.</li></ol>")
    t("<h3>1.6 Sistematika penulisan</h3><ol>"
      "<li><b>BAB I Pendahuluan</b> berisi latar belakang, rumusan masalah, tujuan, manfaat, batasan, dan "
      "sistematika penulisan.</li>"
      "<li><b>BAB II Tinjauan Pustaka</b> berisi landasan teori, penelitian terdahulu, dan kerangka pemikiran.</li>"
      "<li><b>BAB III Metode Penelitian</b> berisi desain SLR, strategi pencarian, kriteria inklusi dan eksklusi, "
      "proses seleksi, ekstraksi data, penilaian kualitas, dan sintesis.</li>"
      "<li><b>BAB IV Hasil dan Pembahasan</b> berisi hasil seleksi, karakteristik dan kualitas studi, serta "
      "jawaban atas setiap rumusan masalah.</li>"
      "<li><b>BAB V Kesimpulan</b> berisi kesimpulan, implikasi, keterbatasan, dan saran.</li></ol>")

    # =========================== BAB II ===========================
    t("<h2>BAB II TINJAUAN PUSTAKA</h2>")
    tp = (prot.get("tinjauan_pustaka") or "").strip()
    if tp:
        t(str(html(tp)))
        n = len(re.findall(r"(?m)^###\s", tp)) or 1
    else:
        t(f"<h3>2.1 Landasan teori</h3><p>[Uraikan konsep {e(kecil(TOPIK['a']))} dan {e(kecil(TOPIK['b']))}, serta "
          "teori yang mendasari hubungan keduanya, beserta rujukannya. Isian &ldquo;BAB II: landasan teori&rdquo; di "
          "Protokol SLR otomatis masuk ke sini, dan rujukannya ditambahkan di kolom rujukan tambahan.]</p>")
        n = 1
    t(f"<h3>2.{n + 1} Penelitian terdahulu</h3>")
    if masuk:
        awal = sorted(masuk, key=lambda p: str(p.get("tahun") or ""))[:1]
        negara = [n_ for n_, _ in v["negara"][:3]]
        t(f"<p>Penelitian tentang {frasa} telah dilakukan setidaknya sejak {e(str(awal[0].get('tahun') or ''))} "
          f"{e(kutip_kurung(awal))}"
          + (f" dan terkonsentrasi di {gabung_kata([e(x) for x in negara])}" if negara else "")
          + f". Rincian {len(masuk)} studi yang memenuhi kriteria inklusi disajikan pada Tabel 4.1 dan disintesis pada "
          "BAB IV. [Tambahkan review atau meta-analisis sebelumnya serta penelitian penting yang tidak masuk SLR karena "
          "di luar kriteria, beserta alasan perbedaannya.]</p>")
    else:
        t("<p>[Belum ada studi yang disertakan.]</p>")
    t(f"<h3>2.{n + 2} Kerangka pemikiran</h3>")
    kon = e(kecil(TOPIK["konteks"]))
    t(f"<p>Gambar 2.1 menunjukkan alur pemikiran penelitian ini. {kapital(frasa)} telah diteliti oleh berbagai studi "
      "dengan hasil yang beragam" + (f", dan hasilnya dapat berbeda menurut konteks {kon}" if TOPIK["konteks"] else "") +
      ". Bukti empiris tersebut dikumpulkan, dinilai kualitasnya, dan disintesis melalui SLR untuk menjawab rumusan "
      "masalah. [Sesuaikan dengan teori pada subbab sebelumnya.]</p>")
    if TOPIK["jenis"] == "perbandingan":
        alur = (f"<td>{e(TOPIK['a'])}</td><td>vs</td><td>{e(TOPIK['b'])}</td><td>&rarr;</td>"
                f"<td>Arah temuan<br>({e(TOPIK['judul_arah'])})</td>")
    else:
        alur = (f"<td>{e(TOPIK['a'])}<br>(variabel bebas)</td><td>&rarr;</td><td>{e(TOPIK['b'])}<br>(variabel terikat)"
                "</td><td>&rarr;</td><td>Arah pengaruh<br>(positif, negatif, tidak signifikan)</td>")
    t("<p><b>Gambar 2.1</b> Kerangka pemikiran</p><table class='diagram'><tr>" + alur +
      "<td>&rarr;</td><td>Sintesis SLR: <i>vote counting</i> arah temuan</td></tr><tr><td colspan='3'>"
      + (f"Konteks khusus: {e(TOPIK['konteks'])}" if TOPIK["konteks"] else "Konteks: negara, periode, subjek")
      + "</td><td></td><td colspan='3'>Variabel lain dari studi pendukung</td></tr></table>")
    return "".join(o)


def bab_kesimpulan(prot, v, pr):
    """HTML BAB V yang diturunkan dari hasil vote counting, ekstraksi, dan PRISMA."""
    e = lambda t: str(escape(t or ""))
    masuk = v["masuk"]
    komp = [p for p in masuk if p.get("arah") in WARNA_ARAH and p.get("arah") != "tidak"]
    nonkomp = [p for p in masuk if p.get("arah") == "tidak"]
    hit = {k: sum(1 for p in komp if p.get("arah") == k) for k in ("syariah", "konvensional", "sama", "campuran")}
    impor, rencana = sumber_database(prot)
    A = {k: e(re.sub(r"\s*\(.*?\)", "", ARAH[k]).lower()) for k in WARNA_ARAH}
    rq = lambda k: f" ({e(TOPIK[k])})" if TOPIK.get(k) else ""
    o = []
    t = o.append
    t("<h2>BAB V KESIMPULAN</h2><h3>5.1 Kesimpulan</h3>")
    t(f"<p>Penelitian ini meninjau secara sistematis {len(masuk)} studi tentang {e(TOPIK['frasa'])}. Kesimpulan untuk "
      "setiap rumusan masalah adalah sebagai berikut.</p><ol>")

    if komp:
        n = len(komp)
        rinci = gabung_kata([f"{hit[k]} studi ({persen(hit[k], n)}%) menyimpulkan {A[k]}"
                             for k in ("syariah", "campuran", "sama", "konvensional") if hit[k]])
        dom = max(hit, key=hit.get)
        if hit[dom] / n >= 0.6 and dom != "campuran":
            simpul = (f"Mayoritas studi menyimpulkan {A[dom]}, sehingga bukti cenderung konsisten pada arah tersebut, "
                      "meskipun <i>vote counting</i> tidak memperhitungkan besar efek.")
        else:
            if hit["syariah"] > hit["konvensional"]:
                banding = f"Studi yang menyimpulkan {A['syariah']} lebih banyak daripada yang menyimpulkan {A['konvensional']}"
            elif hit["konvensional"] > hit["syariah"]:
                banding = f"Studi yang menyimpulkan {A['konvensional']} lebih banyak daripada yang menyimpulkan {A['syariah']}"
            else:
                banding = f"Jumlah studi yang menyimpulkan {A['syariah']} dan {A['konvensional']} seimbang"
            lain = hit["campuran"] + hit["sama"]
            simpul = (f"{banding}, tetapi {lain} studi ({persen(lain, n)}%) memberikan hasil campuran atau tidak "
                      "signifikan. Dengan demikian, bukti belum konsisten; hasilnya bergantung pada negara, periode, "
                      "subjek, dan ukuran yang dipakai.")
        tinggi = [p for p in komp if nilai_kualitas(p)[1] == "Tinggi"]
        sens = ""
        if tinggi and len(tinggi) < n:
            ts = sum(1 for p in tinggi if p.get("arah") == "syariah")
            tk = sum(1 for p in tinggi if p.get("arah") == "konvensional")
            sama_pola = (ts > tk) == (hit["syariah"] > hit["konvensional"]) and (ts < tk) == (hit["syariah"] < hit["konvensional"])
            sens = (f" Gambaran ini {'tetap sama' if sama_pola else 'berubah'} ketika hanya {len(tinggi)} studi "
                    f"berkualitas tinggi yang dihitung ({ts} {A['syariah']}, {tk} {A['konvensional']}).")
        t(f"<li><b>{e(TOPIK['judul_utama'])}{rq('rq_utama')}.</b> Dari {n} studi yang {e(TOPIK['kerja'])} secara "
          f"langsung, {rinci}. {simpul}{sens}</li>")
    else:
        t(f"<li><b>{e(TOPIK['judul_utama'])}{rq('rq_utama')}.</b> [Belum ada studi yang diberi arah temuan.]</li>")

    var = variabel_terbanyak(nonkomp or masuk)
    if nonkomp or var:
        t(f"<li><b>{e(TOPIK['judul_faktor'])}{rq('rq_faktor')}.</b> "
          + (f"Variabel yang paling sering diteliti adalah {gabung_kata([f'{e(k)} ({n_} studi)' for k, n_ in var[:5]])}. " if var else "")
          + (f"Sebanyak {len(nonkomp)} studi tidak {e(TOPIK['kerja'])} secara langsung, tetapi meneliti variabel atau "
             "aspek yang terkait (Tabel 4.4). " if nonkomp else "")
          + "[Rangkum dalam satu atau dua kalimat faktor yang pengaruhnya paling konsisten.]</li>")

    if TOPIK["konteks"]:
        kon = e(kecil(TOPIK["konteks"]))
        kr = [p for p in masuk if bahas_krisis(p)]
        kom_kr = [p for p in kr if p.get("arah_krisis") in WARNA_ARAH and p.get("arah_krisis") != "tidak"]
        if kom_kr:
            nk = len(kom_kr)
            ks = sum(1 for p in kom_kr if p.get("arah_krisis") == "syariah")
            kk = sum(1 for p in kom_kr if p.get("arah_krisis") == "konvensional")
            if ks / nk >= 0.6:
                simpul = (f"Mayoritas bukti pada konteks ini menyimpulkan {A['syariah']}, meskipun jumlah studinya masih "
                          "terbatas")
            elif kk / nk >= 0.6:
                simpul = (f"Mayoritas bukti pada konteks ini menyimpulkan {A['konvensional']}, meskipun jumlah studinya "
                          "masih terbatas")
            else:
                simpul = "Bukti pada konteks ini belum cukup konsisten untuk ditarik kesimpulan"
            t(f"<li><b>Konteks {kon}{rq('rq_konteks')}.</b> Sebanyak {len(kr)} studi membahas konteks {kon}, dan {nk} "
              f"di antaranya {e(TOPIK['kerja'])} secara langsung. Dari {nk} studi tersebut, {ks} menyimpulkan "
              f"{A['syariah']} dan {nk - ks} lainnya memberikan hasil berbeda. {simpul}.</li>")
        else:
            t(f"<li><b>Konteks {kon}{rq('rq_konteks')}.</b> [Belum ada studi yang dikategorikan pada konteks ini.]</li>")
    t("</ol>")

    t("<h3>5.2 Implikasi</h3><ol>")
    imp = baris_protokol(prot, "implikasi")
    t("".join(f"<li>{teks_inline(x)}</li>" for x in imp) if imp else
      "<li>[Implikasi bagi praktisi.]</li><li>[Implikasi bagi pembuat kebijakan.]</li>"
      "<li>[Implikasi bagi peneliti selanjutnya.]</li>")
    t("</ol><h3>5.3 Keterbatasan</h3><ol>")
    t(f"<li>Pencarian database hanya dilakukan pada {e(impor or rencana) or '[nama database]'}"
      f"{', sedangkan sebagian besar studi diperoleh melalui metode lain' if pr.get('masuk_b', 0) > pr.get('masuk_a', 0) else ''}.</li>")
    if pr.get("tidak_diperoleh"):
        t(f"<li>Sebanyak {pr['tidak_diperoleh']} laporan tidak berhasil diperoleh teks lengkapnya sehingga tidak "
          "dapat dinilai.</li>")
    t("<li><i>Vote counting</i> hanya menghitung arah temuan dan tidak memperhitungkan besar efek maupun ukuran "
      "sampel setiap studi.</li>")
    nama = {}
    for p in masuk:
        b = nama_belakang_penulis(p.get("penulis"))
        if b:
            nama[b[0]] = nama.get(b[0], 0) + 1
    ulang = [k for k, c in nama.items() if c > 1]
    if ulang:
        t(f"<li>Beberapa studi berasal dari tim penulis yang sama ({e(gabung_kata(ulang))}) sehingga sampel "
          "datanya mungkin tumpang-tindih.</li>")
    t("<li>[Tambahkan keterbatasan lain, mis. jumlah penyaring dan bahasa artikel.]</li></ol>")

    t("<h3>5.4 Saran penelitian selanjutnya</h3><ol>")
    satu = [n for n, bar in v["negara"] if sum(bar.values()) == 1 and not re.match(r"^\d+\s+negara", n)]
    if satu:
        t(f"<li>Memperbanyak penelitian di negara yang masih jarang diteliti, seperti {e(gabung_kata(satu))}.</li>")
    t("<li>Melakukan meta-analisis apabila studi melaporkan ukuran efek yang sebanding.</li>"
      "<li>Memperluas pencarian ke lebih banyak database dan memperbarui tinjauan secara berkala.</li>"
      "<li>[Tambahkan saran yang spesifik untuk topik ini.]</li></ol>")
    return "".join(o)


def buat_draf(db):
    e = lambda t: str(escape(t or ""))

    def daftar_html(teks, bernomor=False):
        baris = [re.sub(r"^\s*([-*•]|\d+[.)])\s*", "", b).strip() for b in (teks or "").splitlines()]
        baris = [b for b in baris if b]
        if not baris:
            return ""
        tag = "ol" if bernomor else "ul"
        return f"<{tag}>" + "".join(f"<li>{e(b)}</li>" for b in baris) + f"</{tag}>"

    prot = muat_protokol()
    terapkan_topik(prot)
    pr = hitung_prisma(db, prot)
    v = vote_counting(db)
    masuk = v["masuk"]
    komparatif = [p for p in masuk if p.get("arah") in WARNA_ARAH and p.get("arah") != "tidak"]
    nonkomp = [p for p in masuk if p.get("arah") == "tidak"]
    riwayat = muat_riwayat()
    rek = muat_rekaman()
    tahun = sorted(int(p["tahun"]) for p in masuk if str(p.get("tahun") or "").isdigit())
    urut = lambda d: sorted(d, key=lambda p: (str(p.get("tahun") or ""), p.get("penulis") or ""))
    no_tabel = iter(range(1, 50))
    o = []
    tambah = o.append
    tambah(f"<h1>{e(prot.get('judul_slr') or 'Systematic Literature Review')}</h1>")
    tambah(bab_pendahuluan_tinjauan(prot, v, pr))

    # =========================== BAB III ===========================
    tambah("<h2>BAB III METODE PENELITIAN</h2>")
    tambah("<h3>3.1 Desain penelitian</h3>")
    tambah("<p>Penelitian ini menggunakan metode <i>systematic literature review</i> (SLR) yang dilaporkan mengikuti "
           "pedoman PRISMA 2020 (Page dkk., 2021). [Tambahkan 1&ndash;2 kalimat rasional mengapa SLR diperlukan.] "
           "" + pico_html(prot) + "</p>")
    if prot.get("pertanyaan"):
        tambah("<p>Pertanyaan penelitian (<i>research question</i>, RQ) yang dijawab adalah:</p>" + daftar_html(prot["pertanyaan"]))
    else:
        tambah("<p>[Tuliskan pertanyaan penelitian.]</p>")
    tambah("<p>[Sebutkan apakah protokol tinjauan diregistrasi (mis. di OSF atau PROSPERO). Jika tidak, nyatakan "
           "terus terang.]</p>")

    tambah("<h3>3.2 Sumber data dan strategi pencarian</h3>")
    impor, rencana = sumber_database(prot)
    db_nama = impor or rencana
    tambah(f"<p>Pencarian literatur dilakukan pada basis data {e(db_nama) or '[nama database]'}"
           f"{' dengan rentang tahun terbit ' + e(prot.get('rentang')) if prot.get('rentang') else ''}"
           f"{'; pencarian terakhir dilakukan pada ' + e(prot.get('tanggal')) if prot.get('tanggal') else ''}. "
           "[Jelaskan alasan pemilihan database dan rentang tahun.] String pencarian yang digunakan adalah:</p>")
    if prot.get("string"):
        tambah(f"<p class='kode'>{e(prot['string'])}</p>")
    if riwayat:
        t = next(no_tabel)
        tambah(f"<p>Rincian setiap pencarian dicatat pada Tabel 3.{t}.</p><p><b>Tabel 3.{t}</b> Riwayat pencarian</p>"
               "<table><tr><th>Tanggal</th><th>Database</th><th>Kueri dan filter</th><th>Hasil</th><th>Diimpor</th></tr>")
        for r in riwayat:
            tambah(f"<tr><td>{e(r.get('tanggal'))}</td><td>{e(r.get('database'))}</td><td>{e(r.get('kueri'))}</td>"
                   f"<td>{r.get('hasil', '')}</td><td>{r.get('diimpor', '')}</td></tr>")
        tambah("</table>")
    if pr["lain_identifikasi"]:
        tambah(f"<p><b>Pencarian melalui metode lain.</b> Selain pencarian database, {pr['lain_identifikasi']} artikel "
               "diperoleh melalui [sebutkan sumbernya: penelusuran manual di Google Scholar/Garuda/SINTA/situs jurnal, "
               "penelusuran daftar pustaka (<i>backward snowballing</i>), atau sitasi ke depan (<i>forward citation</i>)], "
               "dengan kata kunci [sebutkan] pada [tanggal].</p>")

    tambah("<h3>3.3 Kriteria inklusi dan eksklusi</h3>")
    tambah("<p>Kriteria inklusi:</p>" + (daftar_html(prot.get("inklusi"), True) or "<p>[isi kriteria inklusi]</p>"))
    tambah("<p>Kriteria eksklusi:</p>" + (daftar_html(prot.get("eksklusi"), True) or "<p>[isi kriteria eksklusi]</p>"))

    tambah("<h3>3.4 Proses seleksi</h3>")
    tambah("<p>Duplikat dihapus secara otomatis berdasarkan kecocokan DOI atau judul yang dinormalisasi, lalu diperiksa "
           "ulang secara manual. Seleksi dilakukan dalam dua tahap: (1) judul dan abstrak setiap rekaman disaring "
           "terhadap kriteria inklusi dan eksklusi; (2) teks lengkap artikel yang lolos dibaca untuk memastikan "
           "kelayakannya. [Sebutkan jumlah penyaring, apakah bekerja independen, cara menyelesaikan perbedaan pendapat, "
           "serta alat bantu yang dipakai (mis. aplikasi web pribadi untuk pencatatan skrining).] Alur seleksi "
           "disajikan pada Gambar 4.1.</p>")

    tambah("<h3>3.5 Ekstraksi data</h3>")
    label_ekstrak = [lbl[0].lower() + lbl[1:] for _, lbl in EKSTRAKSI]
    tambah("<p>Dari setiap artikel yang disertakan diekstraksi data berikut ke dalam matriks literatur: penulis dan "
           "tahun, " + ", ".join(label_ekstrak) + ", ukuran atau instrumen yang dipakai, serta arah temuan (" + e(TOPIK["judul_arah"]) + "). [Sebutkan siapa yang mengekstraksi, apakah formulir diuji coba lebih dulu, dan tindakan bila "
           "data tidak dilaporkan (mis. ditulis &ldquo;tidak dilaporkan&rdquo;).]</p>")

    tambah("<h3>3.6 Penilaian kualitas</h3>")
    tambah("<p>Kualitas metodologis setiap artikel dinilai dengan lima butir berikut [sebutkan sumber/adaptasi "
           "instrumen, mis. kriteria kualitas Kitchenham &amp; Charters (2007) atau JBI Critical Appraisal Checklist]. "
           "Setiap butir diberi skor 2 (ya), 1 (sebagian), atau 0 (tidak), sehingga skor total berkisar 0&ndash;10. "
           "Artikel dengan skor 8&ndash;10 dikategorikan berkualitas tinggi, 5&ndash;7 sedang, dan di bawah 5 rendah "
           "[jelaskan alasan ambang ini dan siapa penilainya].</p><ol>")
    for _, lbl in KUALITAS:
        tambah(f"<li>{e(lbl)}</li>")
    tambah("</ol>")

    tambah("<h3>3.7 Sintesis data</h3>")
    tambah(aturan_sintesis_html() +
           "<p>Persentase vote counting dihitung dari studi yang membandingkan secara langsung. Sebagai analisis "
           "sensitivitas, vote counting diulang hanya pada studi berkualitas tinggi. Keterbatasan teknik ini adalah besar "
           "efek dan signifikansi statistik tidak ikut diperhitungkan. [Tambahkan cara menilai bias pelaporan dan tingkat "
           "kepastian bukti, atau nyatakan bahwa keduanya tidak dilakukan.]</p>")

    # =========================== BAB IV ===========================
    tambah("<h2>BAB IV HASIL DAN PEMBAHASAN</h2>")
    tambah("<h3>4.1 Hasil seleksi studi</h3>")
    al = lambda d: gabung_kata([f"{a[:1].lower() + a[1:]} ({n})" for a, n in d])
    alasan_ja = {}
    for r in rek:
        if r.get("keputusan") == "keluar":
            a = (r.get("alasan") or "tanpa alasan").strip()
            alasan_ja[a] = alasan_ja.get(a, 0) + 1
    ja_teks = f" dengan alasan {al(sorted(alasan_ja.items(), key=lambda x: -x[1]))}" if alasan_ja else ""
    hasil_a = (f"{pr['keluar_ft_a']} dikeluarkan ({al(pr['alasan_a'])})" if pr["keluar_ft_a"]
               else ("seluruhnya memenuhi kriteria" if pr["dinilai_a"] != 2 else "keduanya memenuhi kriteria"))
    tambah(f"<p>Pencarian pada database menghasilkan {pr['identifikasi']} rekaman. Setelah {pr['duplikat']} duplikat "
           f"dihapus, {pr['disaring']} rekaman disaring berdasarkan judul dan abstrak dan {pr['keluar_ja']} di antaranya "
           f"dikeluarkan{ja_teks}. Dari {pr['dicari']} laporan yang dicari, {pr['tidak_diperoleh']} tidak berhasil "
           f"diperoleh teks lengkapnya, sehingga {pr['dinilai_a']} laporan dinilai kelayakannya dan {hasil_a}.</p>")
    if pr["lain_identifikasi"]:
        ja_lain = f" dan {pr['lain_keluar_ja']} dikecualikan dari judul/abstrak" if pr["lain_keluar_ja"] else ""
        tambah(f"<p>Melalui metode lain diperoleh {pr['lain_identifikasi']} artikel. Setelah {pr['lain_duplikat']} "
               f"duplikat dihapus{ja_lain}, {pr['lain_dinilai']} laporan dinilai kelayakannya dan {pr['lain_keluar_ft']} "
               f"dikeluarkan ({al(pr['lain_alasan'])}).</p>")
    tambah(f"<p>Secara keseluruhan, {pr['masuk']} studi disertakan dalam sintesis ({pr['masuk_a']} dari database dan "
           f"{pr['masuk_b']} dari metode lain). Alur seleksi disajikan pada Gambar 4.1.</p>")
    # Gambar 4.1 sebagai tabel (terbaca di Word tanpa gambar)
    def sel(teks, n=None, tebal=False):
        isi = e(teks) + (f"<br><b>(n = {n})</b>" if n is not None else "")
        return f"<td class='prisma{' tebal' if tebal else ''}'>{isi}</td>"
    kosong = "<td class='kosong'></td>"
    lain = pr["lain_identifikasi"] > 0
    al_list = lambda d: "".join(f"<br>&bull; {e(a)} (n = {n})" for a, n in d)
    tambah("<p><b>Gambar 4.1</b> Diagram alur PRISMA 2020</p><table class='diagram'>")
    tambah("<tr><th></th><th colspan='2'>Identifikasi melalui database dan register</th>"
           + ("<th colspan='2'>Identifikasi melalui metode lain</th>" if lain else "") + "</tr>")
    tambah("<tr><th>Identifikasi</th>" + sel(f"Rekaman dari database ({db_nama or '-'})", pr["identifikasi"])
           + sel("Duplikat dihapus", pr["duplikat"])
           + ((sel("Rekaman dari metode lain", pr["lain_identifikasi"]) + sel("Duplikat dihapus", pr["lain_duplikat"]))
              if lain else "") + "</tr>")
    tambah("<tr><th>Skrining</th>" + sel("Rekaman disaring", pr["disaring"]) + sel("Rekaman dikecualikan", pr["keluar_ja"])
           + ((kosong + (sel("Dikecualikan dari judul/abstrak", pr["lain_keluar_ja"]) if pr["lain_keluar_ja"] else kosong))
              if lain else "") + "</tr>")
    tambah("<tr><th></th>" + sel("Laporan dicari untuk diambil", pr["dicari"])
           + sel("Laporan tidak berhasil diperoleh", pr["tidak_diperoleh"])
           + ((sel("Laporan dicari untuk diambil", pr["lain_dicari"]) + sel("Laporan tidak berhasil diperoleh", 0))
              if lain else "") + "</tr>")
    tambah("<tr><th>Kelayakan</th>" + sel("Laporan dinilai kelayakannya", pr["dinilai_a"])
           + f"<td class='prisma'>Laporan dikecualikan<br><b>(n = {pr['keluar_ft_a']})</b>{al_list(pr['alasan_a'])}</td>"
           + ((sel("Laporan dinilai kelayakannya", pr["lain_dinilai"])
               + f"<td class='prisma'>Laporan dikecualikan<br><b>(n = {pr['lain_keluar_ft']})</b>{al_list(pr['lain_alasan'])}</td>")
              if lain else "") + "</tr>")
    tambah(f"<tr><th>Disertakan</th><td class='prisma tebal' colspan='{4 if lain else 2}'>Studi yang disertakan dalam "
           f"tinjauan<br><b>(n = {pr['masuk']})</b>"
           + (f"<br>dari database n = {pr['masuk_a']}; dari metode lain n = {pr['masuk_b']}" if lain else "")
           + "</td></tr></table>")

    # ---- 4.2 karakteristik
    tambah("<h3>4.2 Karakteristik studi</h3>")
    negara = v["negara"]
    teratas = [(n, sum(b.values())) for n, b in negara]
    utama = [x for x in teratas if x[1] >= 3]
    sisa = [x for x in teratas if x[1] < 3]
    per_masa = {}
    for th in tahun:
        kunci = "sebelum 2015" if th < 2015 else ("2015&ndash;2020" if th <= 2020 else "2021 ke atas")
        per_masa[kunci] = per_masa.get(kunci, 0) + 1
    metode = hitung_kata(masuk, METODE_UMUM, ["analisis", "desain"])
    pend = {"kuantitatif": 0, "kualitatif": 0, "metode campuran": 0}
    for p in masuk:
        t = " ".join(str(p.get(k) or "") for k in ("desain", "analisis"))
        if re.search(r"mixed[- ]?method|metode campuran", t, re.I):
            pend["metode campuran"] += 1
        elif re.search(POLA_KUALITATIF, t, re.I) and not re.search(POLA_KUANTITATIF, t, re.I):
            pend["kualitatif"] += 1
        else:
            pend["kuantitatif"] += 1
    multi = any(len(pecah_negara(p.get("negara"))) > 1 for p in masuk)
    tambah(f"<p>Sebanyak {len(masuk)} studi yang disertakan terbit pada "
           f"{str(tahun[0]) + '&ndash;' + str(tahun[-1]) if tahun else '[rentang tahun]'} "
           f"({gabung_kata([f'{n} studi {k}' for k, n in per_masa.items()])}). "
           + (f"{gabung_kata([f'{e(n)} ({c})' for n, c in utama])} paling banyak diteliti; " if utama else "")
           + (f"{'sisanya ' if utama else 'Negara yang diteliti adalah '}"
              f"{gabung_kata([e(nama_negara_teks(n)) + (f' ({c})' if c > 1 else '') for n, c in sisa])}. " if sisa else "")
           + ("Jumlah per negara melebihi jumlah studi karena sebagian studi mencakup lebih dari satu negara. " if multi else "")
           + "Berdasarkan pendekatannya, " + gabung_kata([f"{n} studi {k}" for k, n in pend.items() if n]) + ". "
           + (f"Teknik analisis yang paling sering dipakai adalah "
              f"{gabung_kata([f'{k} ({n} studi)' for k, n in metode[:5]])}. " if metode else "")
           + "[Tambahkan sebaran karakteristik penting lainnya, mis. jenjang, subjek, atau jenis objek yang diteliti.] "
           "Ringkasan setiap studi disajikan pada Tabel 4.1.</p>")
    tambah("<p><b>Tabel 4.1</b> Karakteristik studi yang disertakan</p><table><tr><th>No</th><th>Studi</th>"
           "<th>Negara</th><th>Sampel dan periode</th><th>Teknik analisis</th><th>Arah temuan</th><th>Kualitas</th></tr>")
    for i, p in enumerate(urut(masuk), 1):
        t, kat = nilai_kualitas(p)
        tambah(f"<tr><td>{i}</td><td>{e(sitasi(p))}</td><td>{e(p.get('negara'))}</td><td>{e(p.get('sampel'))}</td>"
               f"<td>{e(p.get('analisis'))}</td><td>{e(ARAH.get(p.get('arah') or '', ''))}</td>"
               f"<td>{e(kat)}{f' ({t})' if kat else ''}</td></tr>")
    tambah("</table>")

    # ---- 4.3 kualitas
    tambah("<h3>4.3 Kualitas studi</h3>")
    kual = {}
    for p in masuk:
        k = nilai_kualitas(p)[1] or "belum dinilai"
        kual[k] = kual.get(k, 0) + 1
    tambah("<p>Hasil penilaian kualitas menunjukkan " +
           gabung_kata([f"{n} studi berkualitas {k.lower()}" for k, n in sorted(kual.items(), key=lambda x: -x[1])]) +
           ". Tidak ada studi yang dikeluarkan karena skor kualitasnya; skor dipakai dalam analisis sensitivitas "
           "pada subbab 4.4. Skor per butir disajikan pada Lampiran 1.</p>")

    # ---- 4.4 vote counting
    rqtag = lambda k: f" ({e(TOPIK[k])})" if TOPIK.get(k) else ""
    s_utama, s_konteks = 4, (5 if TOPIK["konteks"] else None)
    s_faktor = 6 if TOPIK["konteks"] else 5
    tambah(f"<h3>4.{s_utama} {e(TOPIK['judul_utama'])}{rqtag('rq_utama')}</h3>")
    nk = len(komparatif)
    tambah(f"<p>Seluruh {len(masuk)} studi diklasifikasikan menurut arah temuannya (Tabel 4.2). Dari jumlah tersebut, "
           f"{nk} studi {e(TOPIK['kerja'])} secara langsung"
           + (f", sedangkan {len(nonkomp)} studi tidak dan dibahas pada subbab 4.{s_faktor}" if nonkomp else "")
           + f". Persentase arah temuan dihitung dari {nk} studi tersebut (studi komparatif).</p>")
    tambah("<p><b>Tabel 4.2</b> Vote counting arah temuan</p><table><tr><th>Arah temuan</th><th>Jumlah studi</th>"
           f"<th>% dari semua studi (n = {len(masuk)})</th><th>% dari studi komparatif (n = {nk})</th><th>Studi</th></tr>")
    for b in v["arah"]:
        komp = b["kunci"] != "tidak"
        tambah(f"<tr><td>{e(b['label'])}</td><td>{b['n']}</td><td>{persen(b['n'], len(masuk))}</td>"
               f"<td>{persen(b['n'], nk) if komp else '&ndash;'}</td><td>{e(daftar_sitasi(b['artikel']))}</td></tr>")
    tambah(f"<tr><th>Total</th><th>{len(masuk)}</th><th>100,0</th><th>{'100,0' if nk else '&ndash;'}</th><th></th></tr></table>")

    def ringkas_kelompok(artikel):
        negara_k = {}
        for p in artikel:
            for n in pecah_negara(p.get("negara")):
                negara_k[n] = negara_k.get(n, 0) + 1
        th = sorted(int(p["tahun"]) for p in artikel if str(p.get("tahun") or "").isdigit())
        neg = gabung_kata([e(nama_negara_teks(n)) + (f" ({c})" if c > 1 else "")
                           for n, c in sorted(negara_k.items(), key=lambda x: -x[1])])
        rentang = (f"{th[0]}" if th[0] == th[-1] else f"{th[0]}&ndash;{th[-1]}") if th else "-"
        return neg or "[negara belum diisi]", rentang

    for b in v["arah"]:
        if b["kunci"] == "tidak":
            continue
        neg, rentang = ringkas_kelompok(b["artikel"])
        tambah(f"<p><b>{e(b['label'])}</b> ({b['n']} studi; {persen(b['n'], nk)}% dari studi komparatif). Studi dalam "
               f"kelompok ini meneliti {neg} dan terbit pada {rentang}. [Tulis sintesis: kesamaan periode, desain, dan "
               "karakteristik sampel dalam kelompok ini.] Temuan masing-masing studi:</p><ul>")
        for p in urut(b["artikel"]):
            tambah(f"<li>{e(sitasi(p))}: {e(p.get('temuan'))}</li>")
        tambah("</ul>")
    tinggi = [p for p in komparatif if nilai_kualitas(p)[1] == "Tinggi"]
    if tinggi:
        hit = {}
        for p in tinggi:
            hit[p["arah"]] = hit.get(p["arah"], 0) + 1
        tambah(f"<p><b>Analisis sensitivitas.</b> Jika hanya studi komparatif berkualitas tinggi yang dihitung "
               f"(n = {len(tinggi)}), hasilnya: " +
               gabung_kata([f"{ARAH[k].lower()} {n} ({persen(n, len(tinggi))}%)" for k, n in
                            sorted(hit.items(), key=lambda x: -x[1])]) + ".</p>")

    # per negara
    kolom = [k for k in WARNA_ARAH]
    if negara:
        tambah(f"<p><b>Per negara.</b> Sebaran arah temuan per negara disajikan pada Tabel 4.3."
               + (" Studi multinegara dihitung pada setiap negara yang ditelitinya." if multi else "") + "</p>")
        tambah(f"<p><b>Tabel 4.3</b> Arah temuan per negara</p><table><tr><th>Negara</th>"
               + "".join(f"<th>{e(ARAH[k])}</th>" for k in kolom) + "<th>Total</th></tr>")
        for n, bar in negara:
            tambah(f"<tr><td>{e(n)}</td>" + "".join(f"<td>{bar[k] or ''}</td>" for k in kolom)
                   + f"<td>{sum(bar.values())}</td></tr>")
        tambah("</table>")
        tafsir = []
        label = {k: re.sub(r"\s*\(.*?\)", "", ARAH[k]).lower() for k in ("syariah", "konvensional", "sama", "campuran")}
        for n, bar in negara:
            komp_n = sum(c for k, c in bar.items() if k != "tidak")
            if komp_n >= 3:
                rinci = gabung_kata([f"{bar[k]} {v}" for k, v in label.items() if bar.get(k)])
                tafsir.append(f"di {e(n)}, dari {komp_n} studi komparatif: {rinci}")
        if tafsir:
            teks_tafsir = "; ".join(tafsir)
            tambah("<p>" + teks_tafsir[:1].upper() + teks_tafsir[1:] + ". [Tambahkan interpretasi perbedaan antarnegara.]</p>")

    # ---- 4.5 konteks khusus
    if TOPIK["konteks"]:
        kon = e(kecil(TOPIK["konteks"]))
        tambah(f"<h3>4.{s_konteks} Temuan pada konteks {kon}{rqtag('rq_konteks')}</h3>")
        kr = [p for p in masuk if bahas_krisis(p)]
        if kr:
            tambah(f"<p>Sebanyak {len(kr)} studi membahas konteks {kon}. Rinciannya menurut kategori:</p><ul>")
            kategori = TOPIK["kat"] + [("", "Kategori belum diisi")]
            dikenal = {k for k, _ in TOPIK["kat"]}
            for kode, lbl in kategori:
                kel = [p for p in kr if ((p.get("krisis") or "") == kode if kode else (p.get("krisis") or "") not in dikenal)]
                if not kel:
                    continue
                isi = "; ".join(f"{e(sitasi(p))}: {e(ARAH.get(p.get('arah_krisis') or '', '') if p.get('arah_krisis') else BELUM_KRISIS).lower()}"
                                for p in urut(kel))
                tambah(f"<li><b>{e(lbl)}</b> ({len(kel)} studi): {isi}.</li>")
            tambah("</ul>")
            kom_kr = [p for p in kr if p.get("arah_krisis") in WARNA_ARAH and p.get("arah_krisis") != "tidak"]
            if kom_kr:
                hit = {}
                for p in kom_kr:
                    hit[p["arah_krisis"]] = hit.get(p["arah_krisis"], 0) + 1
                tambah(f"<p>Dari {len(kom_kr)} studi yang {e(TOPIK['kerja'])} pada konteks {kon}, " +
                       gabung_kata([f"{n} menyimpulkan {ARAH[k].lower()}" for k, n in sorted(hit.items(), key=lambda x: -x[1])]) +
                       ". Studi yang tidak menguji langsung hanya dipakai sebagai latar. [Tulis narasi: pola per "
                       "kategori dan penjelasannya.]</p>")
        else:
            tambah(f"<p>[Belum ada artikel yang diberi konteks {kon}.]</p>")

    # ---- studi pendukung / faktor
    tambah(f"<h3>4.{s_faktor} {e(TOPIK['judul_faktor'])}{rqtag('rq_faktor')}</h3>")
    if nonkomp:
        bahan = f" sebagai bahan untuk menjawab {e(TOPIK['rq_faktor'])}" if TOPIK["rq_faktor"] else ""
        tambah(f"<p>Sebanyak {len(nonkomp)} studi tidak {e(TOPIK['kerja'])} secara langsung, tetapi meneliti variabel "
               f"atau aspek yang terkait. Variabel dan temuannya dirangkum pada Tabel 4.4{bahan}. [Kelompokkan menurut "
               "variabel/faktor dan tulis arah pengaruhnya.]</p>")
        tambah(f"<p><b>Tabel 4.4</b> Studi pendukung{' (bahan ' + e(TOPIK['rq_faktor']) + ')' if TOPIK['rq_faktor'] else ''}"
               "</p><table><tr><th>Studi</th><th>Negara</th><th>Variabel</th><th>Temuan utama</th></tr>")
        for p in urut(nonkomp):
            tambah(f"<tr><td>{e(sitasi(p))}</td><td>{e(p.get('negara'))}</td><td>{e(p.get('variabel'))}</td>"
                   f"<td>{e(p.get('temuan'))}</td></tr>")
        tambah("</table>")
    else:
        tambah("<p>[Semua studi yang disertakan menguji arah temuan secara langsung.]</p>")

    tambah(f"<h3>4.{s_faktor + 1} Pembahasan</h3><p>[Lengkapi bagian ini:]</p><ol>"
           "<li>[Jawaban ringkas untuk setiap RQ.]</li>"
           "<li>[Alasan hasil berbeda antarnegara, antarperiode, atau antarkonteks, dikaitkan dengan teori di BAB II.]</li>"
           "<li>[Perbandingan dengan review atau meta-analisis sebelumnya.]</li>"
           "<li>[Keterbatasan SLR ini: jumlah database, teks lengkap yang tidak diperoleh, jumlah penyaring, vote "
           "counting yang mengabaikan besar efek, sampel yang tumpang-tindih antarstudi dari tim penulis yang sama.]</li>"
           "<li>[Implikasi praktis bagi pihak terkait.]</li>"
           "<li>[Saran penelitian lanjutan.]</li></ol>")
    tambah(bab_kesimpulan(prot, v, pr))

    # ---- daftar pustaka
    tambah("<h2>DAFTAR PUSTAKA</h2>")
    entri = [(re.sub(r"<[^>]+>", "", str(apa(p))).lower(), str(apa(p))) for p in masuk]
    entri += [(re.sub(r"<[^>]+>", "", teks).lower(), teks) for _, teks in RUJUKAN_METODE]
    entri += [(re.sub(r"<[^>]+>", "", teks).lower(), teks) for teks in rujukan_tambahan(prot)]
    for _, teks in sorted(entri):
        tambah(f"<p class='pustaka'>{teks}</p>")

    # ---- lampiran skor kualitas
    tambah("<h2>LAMPIRAN 1. Skor penilaian kualitas per butir</h2><table><tr><th>Studi</th>"
           + "".join(f"<th>Q{i}</th>" for i in range(1, len(KUALITAS) + 1)) + "<th>Total</th><th>Kategori</th></tr>")
    for p in urut(masuk):
        t, kat = nilai_kualitas(p)
        tambah(f"<tr><td>{e(sitasi(p))}</td>" + "".join(f"<td>{e(p.get(k) or '-')}</td>" for k, _ in KUALITAS)
               + f"<td>{'' if t is None else t}</td><td>{e(kat)}</td></tr>")
    tambah("</table><p>" + "; ".join(f"Q{i} = {e(lbl)}" for i, (_, lbl) in enumerate(KUALITAS, 1)) + ".</p>")

    gaya = ("body{font-family:'Times New Roman';font-size:12pt;line-height:1.5}h1{font-size:14pt;text-align:center}"
            "h2{font-size:12pt;margin-top:18pt}h3{font-size:12pt;font-style:italic}"
            "table{border-collapse:collapse;width:100%;font-size:10pt}td,th{border:1px solid #000;padding:3pt;vertical-align:top}"
            "th{background:#e7e7e7}.kode{font-family:Consolas;font-size:10pt;background:#f3f3f3;padding:6pt}"
            ".pustaka{padding-left:36pt;text-indent:-36pt}"
            "table.diagram td.prisma{text-align:center;vertical-align:middle;padding:6pt}"
            "table.diagram td.tebal{border:2.2pt solid #000}table.diagram td.kosong{border:none}"
            "table.diagram th{background:#2557a7;color:#fff}")
    return ("<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'>"
            f"<head><meta charset='utf-8'><title>Draf SLR BAB I-V</title><style>{gaya}</style></head><body>"
            + "\n".join(o) + "</body></html>")


@app.route("/unduh/draf-metode-hasil.doc")
def unduh_draf():
    buf = BytesIO(buat_draf(muat_db()).encode("utf-8"))
    return send_file(buf, as_attachment=True, download_name=f"Draf-SLR-BAB-I-V-{datetime.now():%Y-%m-%d}.doc",
                     mimetype="application/msword")


BELUM_KESIMPULAN = ("# Kesimpulan Keseluruhan\n\n_Belum dibuat. Buka bagian 3 (Kesimpulan Keseluruhan) di website "
                    "lalu klik \"Buat Kesimpulan Keseluruhan\"._\n")


def teks_kesimpulan():
    return KESIMPULAN_FILE.read_text(encoding="utf-8") if KESIMPULAN_FILE.exists() else BELUM_KESIMPULAN


def kesimpulan_word(md):
    gaya = ("body{font-family:'Times New Roman';font-size:12pt;line-height:1.5}h1,h2{font-size:13pt}h3{font-size:12pt}"
            "table{border-collapse:collapse;width:100%;font-size:10pt}td,th{border:1px solid #000;padding:3pt;vertical-align:top}"
            "th{background:#e7e7e7}")
    judul = muat_protokol().get("judul_slr") or "Kesimpulan Keseluruhan"
    return ("<html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'>"
            f"<head><meta charset='utf-8'><title>Kesimpulan</title><style>{gaya}</style></head><body>"
            f"<h1>{escape(judul)}</h1>{html(md)}</body></html>")


def teks_ringkasan_hasil(db):
    """Ringkasan statistik + PRISMA dalam teks polos (untuk paket ZIP)."""
    prot = muat_protokol()
    pr = hitung_prisma(db, prot)
    st = statistik(db)
    v = vote_counting(db)
    o = [f"RINGKASAN HASIL PENELITIAN - {prot.get('judul_slr') or 'SLR'}",
         f"Dibuat: {datetime.now():%d-%m-%Y %H:%M}", "",
         "PRISMA 2020", "-----------",
         f"Database/register ({pr.get('sumber') or '-'}): ditemukan {pr['identifikasi']}, duplikat {pr['duplikat']}, "
         f"disaring {pr['disaring']}, dikecualikan {pr['keluar_ja']}, dicari {pr['dicari']}, "
         f"tidak diperoleh {pr['tidak_diperoleh']}, dinilai {pr['dinilai_a']}, dikecualikan {pr['keluar_ft_a']}",
         f"Metode lain (PDF diunggah): {pr['lain_identifikasi']}, duplikat {pr['lain_duplikat']}, "
         f"dinilai {pr['lain_dinilai']}, dikecualikan {pr['lain_keluar_ft']}",
         *[f"  - {a}: {n}" for a, n in pr["alasan"]],
         f"Disertakan: {pr['masuk']} (database {pr['masuk_a']}, metode lain {pr['masuk_b']})",
         *[f"Catatan: {w}" for w in pr["peringatan"]], "",
         "VOTE COUNTING", "-------------",
         *[f"{b['label']}: {b['n']} ({b['persen']}%)" for b in v["arah"]],
         f"Saat krisis ({v['n_krisis']} artikel):", *[f"  - {b['label']}: {b['n']}" for b in v["krisis"]], "",
         f"STATISTIK (dasar: {st['dasar']}, n = {st['jumlah']})", "----------"]
    for g in st["grup"]:
        o += ["", g["judul"]] + [f"  {k}: {n}" for k, n in g["item"]]
    return "\n".join(o) + "\n"


@app.route("/unduh/kesimpulan.md")
def unduh_kesimpulan_md():
    buf = BytesIO(teks_kesimpulan().encode("utf-8-sig"))
    return send_file(buf, as_attachment=True, download_name="Kesimpulan-Keseluruhan.md", mimetype="text/markdown")


@app.route("/unduh/kesimpulan.doc")
def unduh_kesimpulan_doc():
    buf = BytesIO(kesimpulan_word(teks_kesimpulan()).encode("utf-8"))
    return send_file(buf, as_attachment=True, download_name="Kesimpulan-Keseluruhan.doc", mimetype="application/msword")


@app.route("/unduh/paket-hasil.zip")
def unduh_paket():
    import zipfile
    db = muat_db()
    prot = muat_protokol()
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        md = teks_kesimpulan()
        z.writestr("1-Kesimpulan-Keseluruhan.md", md)
        z.writestr("1-Kesimpulan-Keseluruhan.doc", kesimpulan_word(md))
        xb = BytesIO()
        buat_matriks(db).save(xb)
        z.writestr("2-Matriks-Literatur.xlsx", xb.getvalue())
        pus = "\n\n".join(apa(p, format_html=False) for p in pilih_pustaka(db, "slr"))
        z.writestr("3-Daftar-Pustaka-APA7-SLR.txt", "\ufeffDAFTAR PUSTAKA\n\n" + (pus or "(Belum ada artikel yang disertakan.)") + "\n")
        z.writestr("4-Diagram-PRISMA-2020.svg", prisma_svg(hitung_prisma(db, prot), prot))
        z.writestr("5-Ringkasan-Statistik-dan-PRISMA.txt", "\ufeff" + teks_ringkasan_hasil(db))
        z.writestr("6-Draf-SLR-BAB-I-V.doc", buat_draf(db))
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"Paket-Hasil-Penelitian-{datetime.now():%Y-%m-%d}.zip",
                     mimetype="application/zip")


@app.route("/unduh/daftar-pustaka.txt")
def unduh_pustaka():
    cakupan = "semua" if request.args.get("cakupan") == "semua" else "slr"
    pilih = pilih_pustaka(muat_db(), cakupan, request.args.get("bersih", "1") != "0")
    teks = "\n\n".join(apa(p, format_html=False) for p in pilih)
    buf = BytesIO(("DAFTAR PUSTAKA\n\n" + teks + "\n").encode("utf-8-sig"))
    nama = "Daftar-Pustaka-APA7" + ("-SLR" if cakupan == "slr" else "-Semua") + ".txt"
    return send_file(buf, as_attachment=True, download_name=nama, mimetype="text/plain")


def hapus_penelitian(daftar_id):
    """Menghapus penelitian beserta PDF, teks, dan ringkasannya. Mengembalikan jumlah yang dihapus."""
    daftar_id = set(daftar_id)
    with lock:
        db = muat_db()
        hapus_ini = [p for p in db if p["id"] in daftar_id]
        for p in hapus_ini:
            rapi = [FOLDER_RAPI / p["file_rapi"]] if p.get("file_rapi") else []
            if p.get("file_skrining"):
                rapi += [FOLDER_LOLOS / p["file_skrining"], FOLDER_TIDAK / p["file_skrining"]]
            for f in (PAPERS / p["file"], RINGKASAN / f"{p['id']}.md", TEKS / f"{p['id']}.txt", *rapi):
                if f.exists():
                    f.unlink()
        if hapus_ini:
            simpan_db([p for p in db if p["id"] not in daftar_id])
    return len(hapus_ini)


@app.route("/hapus/<pid>", methods=["POST"])
def hapus(pid):
    hapus_penelitian([pid])
    return redirect(url_for("beranda"))


@app.route("/hapus-banyak", methods=["POST"])
def hapus_banyak():
    hapus_penelitian(request.form.getlist("pid"))
    return redirect(url_for("beranda"))


if __name__ == "__main__":
    import webbrowser
    rapikan_data_lama()
    threading.Timer(2, lambda: webbrowser.open("http://127.0.0.1:5000")).start()
    print("\n  Website Penelitian berjalan di: http://127.0.0.1:5000")
    print("  Biarkan jendela ini terbuka. Tutup jendela ini untuk mematikan website.\n")
    app.run(host="127.0.0.1", port=5000, debug=False, threaded=True)