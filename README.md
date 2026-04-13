# Cerebrum-SD

Bimbel Matematika SD gratis dengan gaya interaktif ala Brilliant & Duolingo. Berbasis Kurikulum Merdeka, Fase C (Kelas 5-6).

## Fitur

- Pembelajaran step-by-step interaktif (visual-intro, explore, sort, slider, pick challenge, reveal)
- Gamifikasi: XP, Level, Streak
- 7 topik Matematika, 100 langkah, 78 tantangan
- 100% gratis, model donasi ala Khan Academy
- Single HTML file — tanpa backend, tanpa database

## Cara Update Konten

1. Edit file `MateKu_Master_Konten.xlsx` (tambah soal, materi, topik baru)
2. Jalankan converter:
   ```bash
   pip install openpyxl
   python convert.py
   ```
3. File `index.html` akan ter-generate otomatis
4. Push ke GitHub → Vercel otomatis deploy ulang

## Tech Stack

- Pure HTML/CSS/JavaScript (no framework)
- Python + openpyxl (converter)
- Spreadsheet sebagai CMS

## Deploy

Project ini di-deploy via **Vercel** yang terhubung ke GitHub repository.

## Lisensi

MIT — Bebas digunakan dan dimodifikasi.
