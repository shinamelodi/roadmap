# Sobat Pengadaan — Roadmap & Action Tracker

Aplikasi dashboard interaktif berbasis **Streamlit** untuk memantau eksekusi roadmap 6 bulan **Sobat Pengadaan** (*Memahami Aturan, Memudahkan Pengadaan*).

## Fitur Utama (7 Modul)

1. **Dashboard Eksekutif** — Ringkasan progres 4 fase, proyeksi omzet vs laba bersih, kontribusi produk, dan daftar aksi prioritas tinggi.
2. **Roadmap & Milestone** — Visualisasi linimasa Gantt interaktif dan pengelolaan 14 milestone beserta *Definition of Done*.
3. **Checklist Eksekusi** — 48 tugas harian/mingguan dengan filter fase, kategori, status, dan pencarian cepat.
4. **KPI & Indikator** — 15 indikator pencapaian dengan target monetisasi yang tersinkronisasi otomatis dari modul simulasi.
5. **Bank Konten PBJ** — Manajemen ide dan status produksi konten berbasis 5 tahap alur PBJ.
6. **Simulasi Monetisasi** — Simulasi harga, volume penjualan, biaya operasional, dan biaya payment gateway untuk proyeksi profit 6 bulan.
7. **Kepatuhan & Tech Stack** — Audit mandiri 5 pilar kepatuhan etik ASN dan pemetaan tech stack/model AI.

## Instalasi

Pastikan Python 3.10+ sudah terpasang, lalu instal seluruh dependensi:

```bash
pip install -r requirements.txt
```

## Cara Menjalankan

- **Windows (sekali klik):** jalankan `run_roadmap.bat`
- **Terminal / PowerShell:**
  ```bash
  python -m streamlit run app_roadmap.py
  ```

## Penyimpanan & Backup Data

- Seluruh perubahan disimpan secara lokal pada file `data_roadmap_sobat_pengadaan.json` sehingga aman untuk sinkronisasi via Git.
- Melalui sidebar, Anda dapat mengekspor snapshot ke **Excel (`.xlsx`)**, mengunduh backup **JSON (`.json`)**, memulihkan dari file backup, atau melakukan reset ke data bawaan.
