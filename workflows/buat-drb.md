# SOP: Membuat Dokumen Rancang Bangun untuk Proyek Baru

Prosedur lengkap menghasilkan DRB standar Permenkomdigi 6/2025 Pasal 9 dari sebuah
proyek software, memakai struktur proyek ini. Eksekutor: Amanises (+ sub-agent per bab).

## Prasyarat
- venv aktif: `./.venv/Scripts/python.exe` (Windows)
- mmdc terpasang (`mmdc --version`), Edge terpasang
- Word COM siap untuk PDF final

## Langkah

### 1. Kurasi korpus proyek
1. Buat folder `konteks/<proyek>/`.
2. **Inventarisasi dulu, baru salin.** Enumerasi seluruh isi arsip/repo dan klasifikasikan
   per komponen runtime (frontend, backend/script, workflow otomasi seperti n8n,
   konfigurasi deploy, dokumen). SEMUA komponen yang hidup di produksi wajib punya
   wakil di korpus - termasuk definisi workflow (JSON) karena fitur sering hanya
   terlihat di sana, bukan di kode aplikasi.
3. Salin HANYA materi sumber: dokumen (PRD/rules), kode kunci, definisi workflow,
   plan/sesi relevan, hasil riset. JANGAN salin node_modules, credential, .env berisi nilai.
4. Secret scan wajib:
   `grep -rliE "(client_secret|BEGIN PRIVATE KEY|AIza[A-Za-z0-9_-]{10})" konteks/<proyek>/`
   Harus nihil atau hanya placeholder template (`ENV_VAR=` kosong). Temuan nyata =
   hapus/redaksi dari korpus.
5. Siapkan `assets/logo.png` (raster, bukan SVG) dan `assets/screenshot-app/`.
6. **Checklist kelengkapan korpus** (centang sebelum lanjut):
   - [ ] Setiap komponen runtime punya wakil file di konteks/
   - [ ] Definisi workflow/otomasi ikut dikurasi
   - [ ] Konfigurasi deployment (compose/service) ikut dikurasi

### 2. Profil administratif
1. Salin `config/profil-sample.yaml` -> `config/profil-<proyek>.yaml`, ubah isinya.
2. Field `PERLU_ISI` dikumpulkan dan dimintakan ke pemilik proyek SEKALI di akhir.
3. `logo_path` harus menunjuk PNG.

### 3. Diagram desain
1. Tulis `.mmd` di `konteks/<proyek>/diagrams/`: use-case (graph LR), arsitektur (TB),
   ERD (erDiagram dari skema nyata), alur proses (TD).
2. Render: `python tools/render_diagrams.py` (butuh mmdc + tools/puppeteer-config.json).
3. Verifikasi visual tiap PNG (vision_analyze) sebelum dipakai.

### 4. Gate 1 - outline
1. Susun outline per bab (poin + sumber korpus per poin) dari korpus.
2. Cek kelengkapan 7 muatan Pasal 9 (checklist di bawah).
3. **Audit fitur silang**: enumerasi node/endpoint/pekerjaan dari SETIAP komponen
   runtime di korpus (misal daftar node n8n + daftar fungsi .gs), lalu pastikan tiap
   kemampuan yang terlihat oleh pengguna punya tempat di outline. Fitur yang hanya
   ada di workflow otomasi mudah terlewat bila audit hanya membaca kode aplikasi.
4. Sajikan ke pemilik proyek. STOP sampai disetujui.

### 5. Penulisan bab (agent-driven)
1. Untuk tiap bab tebal: isi `workflows/templates/brief-bab.md` dengan potongan
   korpus UTUH yang relevan, delegasikan via delegate_task (model warisan induk).
2. Bab pendek ditulis sendiri dengan gaya yang sama.
3. Butuh ilustrasi AI? Selalu sisipkan `<!--GEN: desk | prompt-->` - JANGAN skip.
4. Simpan draft ke `output/<proyek>/draft/bab-i.md` .. `bab-viii.md`
   (nama file romawi kecil; kontrak assembler).

### 6. Rakit draft
```
python tools/assemble.py --profil config/profil-<p>.yaml \
  --draft output/<p>/draft --out output/<p>/DRB-<p>-draft-v0.1.docx
```
Manifest slot ilustrasi otomatis: `output/<p>/gambar-perlu-generate.md`.

### 7. Gate 2 - review manusia
1. Serahkan path DOCX. Catat revisi per bab.
2. Revisi = edit markdown bab, rakit ulang. Jangan edit DOCX manual.
3. Ulangi sampai disetujui.

### 8. Final
1. Isi field PERLU_ISI di profil (nomor dokumen, tim, tanggal).
2. Rakit ulang + `python tools/export_pdf.py <docx> --out output/<p>/DRB-<p>-final-v1.0.pdf`

## Checklist muatan Pasal 9 (Gate 1)
- [ ] Pemodelan rancang bangun (use case / diagram kelas)
- [ ] Alur proses PELAYANAN unit kerja yang didukung aplikasi (bukan proses bisnis
      instansi secara keseluruhan - jangan overclaim; aplikasi umumnya mengotomasi
      sub-proses dukungan, bukan proses inti instansi)
- [ ] Pemetaan fungsi - basis data (ERD/kamus data)
- [ ] Hak akses & peran pengguna
- [ ] Antarmuka/navigasi layar per layar (screenshot/mockup)
- [ ] Kendali internal: validasi, otorisasi, log aktivitas
- [ ] Integrasi antar-aplikasi (termasuk notifikasi email/pesan otomatis dari workflow)

## Batasan keras
- Generator TIDAK pernah membaca selain `konteks/<proyek>/` + `config/profil-<p>.yaml`.
- Isi dokumen tidak pernah di-hardcode di script.
- Setiap klaim prosa punya jejak sumber `<!-- src: ... -->`.
- Tanpa approval tidak ada: instalasi baru, push publik, biaya.
