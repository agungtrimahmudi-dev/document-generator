# Generator Dokumen Rancang Bangun (DRB)
Automation pembuatan dokumen rancang bangun bergaya instansi pemerintah Indonesia (Permenkomdigi 6/2025 Pasal 9). Pilot: a digital intake form project.

Struktur WAT:
- workflows/   SOP eksekusi (buat-drb.md)
- tools/       script Python deterministik (satu tanggung jawab per script)
- config/      profil administratif per proyek (YAML)
- konteks/     korpus kurasi per proyek (satu-satunya yang dibaca generator untuk isi)
- data/        arsip sumber (zip, dsb)
- output/      draft DOCX, manifest gambar, PDF final
- tests/       pytest + fixtures offline
- .tmp/runs/   artefak sementara per run

Plan: .hermes/plans/2026-08-24_103505-generator-drb.md
Riset standar: riset_drb/catatan_sumber_drb.md + a reference document from a public sector project
