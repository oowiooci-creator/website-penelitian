# Website Penelitian – alat bantu Systematic Literature Review (SLR)

Website lokal (Flask) untuk mengelola artikel penelitian dan menyusun SLR:

- Upload PDF → judul, penulis, tahun, jurnal, DOI, dan abstrak diambil otomatis (PDF + Crossref, tanpa AI).
- Salinan PDF diberi nama rapi `Penulis (Tahun) - Judul - Jurnal.pdf` dan daftar Excel diperbarui otomatis.
- Protokol SLR, pencarian langsung di OpenAlex, impor CSV/RIS, skrining judul/abstrak, penilaian kualitas, label tema.
- Diagram PRISMA 2020 (PNG/SVG), statistik publikasi, matriks literatur, daftar pustaka APA 7.

## Menjalankan

1. Pasang Python 3, lalu: `pip install flask pypdf openpyxl markdown`
2. Jalankan `Jalankan Website.bat` (atau `python app.py`).
3. Buka http://127.0.0.1:5000

## Isi repo

- `app.py`: seluruh program website.
- `data/`: protokol SLR, hasil skrining, riwayat pencarian, dan ringkasan (abstrak).

PDF jurnal dan teks lengkap hasil ekstrak PDF **tidak** disertakan karena hak ciptanya milik penerbit.
