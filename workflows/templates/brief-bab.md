# Template Brief Penulisan Bab (untuk sub-agent)

Salin template ini, isi semua bagian `<...>`, tempelkan potongan korpus yang relevan
secara UTUH di bagian bawah. Sub-agent tidak boleh membaca folder lain.

---

## Tugas
Kamu menulis SATU bab Dokumen Rancang Bangun aplikasi pemerintah:
- Proyek: `<nama aplikasi>`
- Bab: `<BAB IV - RANCANG BANGUN SISTEM>`
- File keluaran: `output/<proyek>/draft/bab-iv.md`

## Sumber
HANYA gunakan potongan korpus di bawah. Jika informasi yang kamu butuhkan tidak ada,
tulis `[PERLU DATA: ...]` - JANGAN mengarang.

## Gaya
- Bahasa Indonesia formal administratif; istilah teknis boleh English.
- Tanpa emdash. Kalimat padat, tidak bertele-tele.
- Setiap paragraf faktual harus bisa dilacak ke sumber; tambahkan komentar HTML
  `<!-- src: <file-korpus> -->` di akhir paragraf tersebut (tidak ikut dicetak).
- Panjang target: `<N> paragraf` (biasanya 5-12).

## Struktur wajib bab ini
1. `<sub-bab 4.1 ...>`
2. `<sub-bab 4.2 ...>`
(Sesuai outline Gate 1 yang sudah disetujui.)

## Format markdown yang didukung assembler
- `## Judul sub-bab`, `### Judul sub-sub-bab`
- `- butir`
- `![caption](path gambar relatif dari root)` untuk diagram PNG yang sudah ada
- `<!--GEN: deskripsi | prompt-->` jika butuh ilustrasi AI (jangan skip, selalu sisipkan)
- Tabel markdown biasa; beri caption dengan baris `Tabel: nama caption` tepat di atas tabel.

## Output
Satu file markdown lengkap. Tidak ada pembuka/penutup di luar isi bab.

## Potongan korpus
```
<tempel file-file korpus yang relevan di sini, utuh>
```
