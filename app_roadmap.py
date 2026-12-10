import io
import json
import os
from datetime import date, datetime
import pandas as pd
import streamlit as st

try:
    import plotly.express as px
    import plotly.graph_objects as go
    HAS_PLOTLY = True
except ImportError:
    HAS_PLOTLY = False

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ==============================================================================
# KONFIGURASI HALAMAN & IDENTITAS VISUAL SOBAT PENGADAAN
# ==============================================================================
st.set_page_config(
    page_title="Sobat Pengadaan — Roadmap & Action Tracker",
    page_icon="🏛️",
    layout="wide",
    initial_sidebar_state="expanded",
)

NAVY = "#1B2A4A"
TEAL = "#3D8B8B"
GOLD = "#C9A961"
OFF_WHITE = "#F8F8F6"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, "data_roadmap_sobat_pengadaan.json")

st.markdown(
    f"""
    <style>
        .brand-banner {{
            background: linear-gradient(90deg, {NAVY} 0%, {TEAL} 100%);
            padding: 1.2rem 1.5rem;
            border-radius: 12px;
            color: #FFFFFF;
            margin-bottom: 1.2rem;
            border-left: 6px solid {GOLD};
        }}
        .brand-banner h2 {{
            margin: 0;
            color: #FFFFFF;
            font-size: 1.55rem;
        }}
        .brand-banner p {{
            margin: 0.25rem 0 0 0;
            color: #E2E8F0;
            font-size: 0.95rem;
        }}
        div[data-testid="stMetric"] {{
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-top: 4px solid {TEAL};
            padding: 0.9rem 1rem;
            border-radius: 10px;
            box-shadow: 0 1px 3px rgba(0, 0, 0, 0.04);
        }}
        div[data-testid="stMetricValue"] {{
            color: {NAVY};
            font-weight: 700;
        }}
        .section-title {{
            color: {NAVY};
            font-weight: 700;
            font-size: 1.15rem;
            margin-top: 0.5rem;
            margin-bottom: 0.6rem;
            border-bottom: 2px solid {GOLD};
            padding-bottom: 0.25rem;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# DATA BAWAAN (SEED DATA — SELURUH 7 MODUL SOBAT PENGADAAN)
# ==============================================================================
def get_default_data() -> dict:
    return {
        "meta": {
            "last_updated": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "brand": "Sobat Pengadaan",
            "tagline": "Memahami Aturan, Memudahkan Pengadaan",
        },
        "checklist": [
            # FASE 1: FONDASI & PRODUK PERDANA (Hari 1-30)
            {"ID": "F1-01", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 1", "Kategori": "Kepatuhan/Etik", "Aktivitas": "Tetapkan pedoman operasional independen Sobat Pengadaan (jam non-dinas, tanpa atribut BP2JK, murni regulasi publik).", "Alat": "Dokumen SOP Pribadi", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2026-12-13", "Catatan": ""},
            {"ID": "F1-02", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 1", "Kategori": "Website", "Aktivitas": "Finalisasi kerangka landing page Sobat Pengadaan dengan palet Navy (#1B2A4A), Teal (#3D8B8B), Gold (#C9A961).", "Alat": "Antigravity (Neon/Sonnet)", "Status": "Sedang Berjalan", "Prioritas": "Tinggi", "Target": "2026-12-16", "Catatan": "Website sedang dalam tahap pembangunan."},
            {"ID": "F1-03", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 1", "Kategori": "Website", "Aktivitas": "Susun menu navigasi berbasis 5 Tahap Alur PBJ (Perencanaan, Persiapan, Pemilihan, Kontrak, Serah Terima/SPSE) + tombol jalur baca.", "Alat": "Antigravity (Hydrogen)", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2026-12-18", "Catatan": ""},
            {"ID": "F1-04", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 2", "Kategori": "Website", "Aktivitas": "Pasang halaman Blog Artikel SEO, halaman Katalog Produk Digital, dan form tangkap kontak (Lead Magnet).", "Alat": "Next.js/React + Form WA/Email", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2026-12-22", "Catatan": ""},
            {"ID": "F1-05", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 2", "Kategori": "Video & Konten", "Aktivitas": "Revisi video 'Mini Kompetisi E-Katalog V6': perbaiki tulisan 'Rp 200 M' -> 'Rp 200 Juta' (menit 01:40) & rapikan overlay istilah asing.", "Alat": "FFmpeg / Editor Ringan", "Status": "Sedang Berjalan", "Prioritas": "Tinggi", "Target": "2026-12-23", "Catatan": "Draft video 6m26s sudah jadi dari Gemini Notebook."},
            {"ID": "F1-06", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 2", "Kategori": "Video & Konten", "Aktivitas": "Buat 3 klip pendek vertikal 9:16 (45-60 detik) dari materi Mini Kompetisi V6 tanpa watermark menggunakan brand Sobat Pengadaan.", "Alat": "Remotion / Manim", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2026-12-26", "Catatan": "Hook: Gembok otomatis, Ghosting pemenang, Batas 200 Juta."},
            {"ID": "F1-07", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 3", "Kategori": "Marketing/Funnel", "Aktivitas": "Buat 1 Lead Magnet gratis berkualitas tinggi: 'Checklist Anti-Gugur Mini Kompetisi V6 + Matriks Kewenangan PP vs Pokja (PDF)'.", "Alat": "Canva / HTML-PDF", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2026-12-29", "Catatan": ""},
            {"ID": "F1-08", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 3", "Kategori": "Produk Digital", "Aktivitas": "Rakit Produk Pintu Masuk #1: Database Excel AHSP Otomatis (Bidang Cipta Karya / Bina Marga) dari hasil ekstraksi app_ahsp.py.", "Alat": "app_ahsp.py + openpyxl + VBA", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-01-02", "Catatan": "Pastikan formula & makro teruji bersih di Excel Windows."},
            {"ID": "F1-09", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 3", "Kategori": "Produk Digital", "Aktivitas": "Rekam video demo 3 menit (screen recording) cara memakai Database Excel AHSP + tulis panduan singkat PDF (1-2 halaman).", "Alat": "OBS Studio + PDF", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-01-04", "Catatan": ""},
            {"ID": "F1-10", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 4", "Kategori": "Marketing/Funnel", "Aktivitas": "Daftar & aktifkan Payment Gateway produk digital lokal (Mayar / Lynk.id / Scalev) untuk pengiriman file Excel otomatis 24 jam.", "Alat": "Mayar / Lynk.id", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-01-06", "Catatan": ""},
            {"ID": "F1-11", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 4", "Kategori": "Website", "Aktivitas": "Deploy website ke domain resmi (sobatpengadaan.id / .com), pasang Google Analytics 4 & Google Search Console.", "Alat": "Vercel/Cloudflare + GA4/GSC", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-01-08", "Catatan": ""},
            {"ID": "F1-12", "Fase": "Fase 1: Fondasi", "Minggu": "Minggu 4", "Kategori": "Video & Konten", "Aktivitas": "Publikasikan paket perdana: 1 Artikel Tuntas Mini Kompetisi V6 + 1 Video YouTube penuh + 3 Klip Pendek (Reels/TikTok/Shorts).", "Alat": "YouTube, IG, TikTok, Web", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-01-10", "Catatan": "Soft launch resmi Sobat Pengadaan."},

            # FASE 2: MESIN KONTEN & AKUISISI TRAFIK (Hari 31-60)
            {"ID": "F2-01", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 5", "Kategori": "Teknis/Automasi", "Aktivitas": "Integrasikan Gemini API Key (.env) ke pipeline buat_video.py / produksi.mjs untuk mengubah artikel teks -> JSON adegan otomatis.", "Alat": "Gemini API + Python/Node.js", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-01-14", "Catatan": ""},
            {"ID": "F2-02", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 5", "Kategori": "Teknis/Automasi", "Aktivitas": "Selesaikan app auto-dubbing Streamlit (FFmpeg + Gemini + Edge-TTS) untuk video sinematik NotebookLM berbahasa Indonesia.", "Alat": "Streamlit + FFmpeg + Edge-TTS", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-01-17", "Catatan": ""},
            {"ID": "F2-03", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 5", "Kategori": "Video & Konten", "Aktivitas": "Produksi & terbitkan Konten #2 & #3 (Tahap Persiapan): Cara Hitung AHSP Terbaru & Komponen Biaya SMKK Konstruksi.", "Alat": "Web + YouTube + 6 Shorts", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-01-20", "Catatan": "Sisipkan CTA kontekstual ke Database Excel AHSP."},
            {"ID": "F2-04", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 6", "Kategori": "Video & Konten", "Aktivitas": "Produksi & terbitkan Konten #4 & #5 (Tahap Pemilihan): Bedah Perlem LKPP Terbaru vs Lama & Cek Kualifikasi SBU/KD.", "Alat": "Web + YouTube + 6 Shorts", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-01-27", "Catatan": ""},
            {"ID": "F2-05", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 6", "Kategori": "Produk Digital", "Aktivitas": "Siapkan Lead Magnet #2: 'Sampel 10 Item Excel AHSP + Rumus Otomatis' untuk menarik praktisi penyusun HPS/RAB.", "Alat": "Excel (openpyxl)", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-01-29", "Catatan": ""},
            {"ID": "F2-06", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 7", "Kategori": "Video & Konten", "Aktivitas": "Produksi & terbitkan Konten #6 & #7: Analisis Kewajaran Harga di Bawah 80% HPS & Tata Cara Klarifikasi Penawaran.", "Alat": "Web + YouTube + 6 Shorts", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-02-03", "Catatan": ""},
            {"ID": "F2-07", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 7", "Kategori": "Marketing/Funnel", "Aktivitas": "Buat urutan pesan sapaan otomatis (WhatsApp/Email Welcome Series 3 hari) bagi pengunduh Lead Magnet menuju produk Excel AHSP.", "Alat": "Email Marketing / WA Tool", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-02-05", "Catatan": ""},
            {"ID": "F2-08", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 8", "Kategori": "Video & Konten", "Aktivitas": "Produksi & terbitkan Konten #8 & #9: Mekanisme Sanggah & Sanggah Banding serta Kesalahan Umum Evaluasi Teknis.", "Alat": "Web + YouTube + 6 Shorts", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-02-10", "Catatan": ""},
            {"ID": "F2-09", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 8", "Kategori": "Produk Digital", "Aktivitas": "Lengkapi Produk Pintu Masuk #2: Database Excel AHSP untuk bidang kedua (Bina Marga Lampiran V / Umum) + paket Pro Bundle.", "Alat": "app_ahsp.py + Excel", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-02-12", "Catatan": "Opsi individu (99rb) & Pro Bundle (399rb)."},
            {"ID": "F2-10", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 8", "Kategori": "Marketing/Funnel", "Aktivitas": "Kumpulkan minimal 5 testimoni asli dari pembeli pertama Database Excel AHSP & pasang di landing page sebagai bukti sosial.", "Alat": "WA / Form Feedback + Web", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-02-14", "Catatan": ""},
            {"ID": "F2-11", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 8", "Kategori": "Website", "Aktivitas": "Audit performa SEO awal via Google Search Console & YouTube Studio: identifikasi 3 topik dengan klik/tanya terbanyak.", "Alat": "GSC + YouTube Studio", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-02-15", "Catatan": ""},
            {"ID": "F2-12", "Fase": "Fase 2: Mesin Konten", "Minggu": "Minggu 8", "Kategori": "Marketing/Funnel", "Aktivitas": "Buat survei singkat 3 pertanyaan ke database kontak untuk memvalidasi topik kelas praktik berbayar pertama.", "Alat": "Google Forms / Tally", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-02-16", "Catatan": ""},

            # FASE 3: VALIDASI KELAS PRAKTIK & KONVERSI (Hari 61-90)
            {"ID": "F3-01", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 9", "Kategori": "Produk Digital", "Aktivitas": "Susun kurikulum Kelas Praktik #1 (misal: 'Praktik Penyusunan HPS & AHSP Otomatis + Simulasi Mini Kompetisi V6').", "Alat": "Gemini 4 Carbon + Google Docs", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-02-20", "Catatan": "Fokus 80% screen recording praktik & bedah kertas kerja."},
            {"ID": "F3-02", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 9", "Kategori": "Produk Digital", "Aktivitas": "Siapkan paket file kerja peserta kelas: Template Kertas Kerja HPS, Kertas Kerja Kewajaran Harga, & Slide PPTX resolusi penuh.", "Alat": "Excel + PPTX + PDF", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-02-23", "Catatan": ""},
            {"ID": "F3-03", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 9", "Kategori": "Website", "Aktivitas": "Bangun halaman penjualan (Sales Page) khusus Kelas Live Workshop dengan video preview streaming 2-3 menit (tanpa download).", "Alat": "Antigravity + YouTube Unlisted", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-02-25", "Catatan": ""},
            {"ID": "F3-04", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 10", "Kategori": "Marketing/Funnel", "Aktivitas": "Buka pendaftaran Pre-Order (Early Bird) Live Workshop 2 sesi akhir pekan khusus ke pembeli Excel & database kontak.", "Alat": "Broadcast WA/Email + Mayar", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-03-01", "Catatan": "Validasi pasar sebelum produksi penuh."},
            {"ID": "F3-05", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 10", "Kategori": "Video & Konten", "Aktivitas": "Produksi & terbitkan Konten #10 & #11 (Tahap Kontrak): Adendum Kontrak, MC-0/MC-100 & Eskalasi Harga Konstruksi.", "Alat": "Web + YouTube + 6 Shorts", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-03-04", "Catatan": ""},
            {"ID": "F3-06", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 11", "Kategori": "Marketing/Funnel", "Aktivitas": "Jalankan kampanye hitung mundur penutupan pendaftaran Workshop (3 klip pendek + 2 studi kasus di media sosial).", "Alat": "Remotion + IG/TikTok/YT", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-03-08", "Catatan": ""},
            {"ID": "F3-07", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 11", "Kategori": "Produk Digital", "Aktivitas": "Eksekusi Live Workshop Batch 1 (Sabtu & Minggu, di luar jam kerja) dengan rekaman layar HD berkualitas jernih.", "Alat": "Zoom + OBS Studio", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-03-14", "Catatan": ""},
            {"ID": "F3-08", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 12", "Kategori": "Produk Digital", "Aktivitas": "Edit rekaman Live Workshop menjadi 8-12 modul video terstruktur + unggah ke platform LMS tertutup (Evergreen Course).", "Alat": "Mayar LMS / Utas / Website", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-03-18", "Catatan": ""},
            {"ID": "F3-09", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 12", "Kategori": "Marketing/Funnel", "Aktivitas": "Kumpulkan testimoni video/teks peserta Batch 1 & tambahkan ke halaman penjualan Evergreen Course.", "Alat": "Form Evaluasi + Sales Page", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-03-20", "Catatan": ""},
            {"ID": "F3-10", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 12", "Kategori": "Video & Konten", "Aktivitas": "Produksi & terbitkan Konten #12 (Tahap Serah Terima): Panduan Lengkap PHO, FHO, dan Masa Pemeliharaan Konstruksi.", "Alat": "Web + YouTube + 3 Shorts", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-03-22", "Catatan": ""},
            {"ID": "F3-11", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 12", "Kategori": "Marketing/Funnel", "Aktivitas": "Pasang penawaran upsell otomatis: pembeli Excel AHSP langsung ditawari diskon khusus upgrade ke Kelas Praktik.", "Alat": "Mayar / Checkout Funnel", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-03-24", "Catatan": ""},
            {"ID": "F3-12", "Fase": "Fase 3: Validasi Kelas", "Minggu": "Minggu 12", "Kategori": "Kepatuhan/Etik", "Aktivitas": "Review kuartal pertama: evaluasi omzet, biaya, tingkat kepuasan pembeli, serta audit kepatuhan netralitas konten.", "Alat": "Dashboard Streamlit ini", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-03-26", "Catatan": ""},

            # FASE 4: SKALABILITAS, BUNDEL PRO & SAAS SPSE (Bulan 4-6)
            {"ID": "F4-01", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 13-14", "Kategori": "Teknis/Automasi", "Aktivitas": "Audit & stabilisasi aplikasi spse-scraper-react (backend Python + frontend React) agar siap diakses multi-pengguna via web.", "Alat": "Antigravity + spse-scraper-react", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-04-09", "Catatan": ""},
            {"ID": "F4-02", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 14-15", "Kategori": "Teknis/Automasi", "Aktivitas": "Tambahkan fitur AI Ringkasan Syarat Kualifikasi & Filter Paket SPSE menggunakan Gemini API di backend Python.", "Alat": "Gemini API + Python Backend", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-04-16", "Catatan": ""},
            {"ID": "F4-03", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 15-16", "Kategori": "Produk Digital", "Aktivitas": "Deploy versi Beta Web Dashboard Monitoring SPSE (akses berlangganan bulanan) khusus untuk 20-30 pengguna awal (early adopters).", "Alat": "Render / VPS + Auth", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-04-23", "Catatan": "Data murni bersumber dari portal publik SPSE."},
            {"ID": "F4-04", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 16-18", "Kategori": "Produk Digital", "Aktivitas": "Rilis 'Sobat Pengadaan Pro Bundle' (Semua Bidang AHSP + SMKK + Template Kontrak + Akses Update Regulasi 1 Tahun).", "Alat": "Website + Payment Gateway", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-05-07", "Catatan": "Target utama tim kontraktor/konsultan (daya beli tinggi)."},
            {"ID": "F4-05", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 17-20", "Kategori": "Video & Konten", "Aktivitas": "Pertahankan ritme konsisten: minimal 2 artikel SEO + 2 video YouTube + 6 klip pendek setiap minggu (+16 paket konten baru).", "Alat": "Pipeline Otomatis Penuh", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-05-21", "Catatan": ""},
            {"ID": "F4-06", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 18-19", "Kategori": "Produk Digital", "Aktivitas": "Susun & luncurkan Kelas Praktik #2: 'Manajemen Administrasi Kontrak Konstruksi (MC-0, Adendum, Eskalasi s.d. FHO)'.", "Alat": "Zoom Live -> Evergreen LMS", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-05-24", "Catatan": ""},
            {"ID": "F4-07", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 19-20", "Kategori": "Marketing/Funnel", "Aktivitas": "Buka program Afiliasi / Referral bagi alumni kelas & pembeli Pro Bundle (komisi 15-20% per penjualan).", "Alat": "Fitur Afiliasi Mayar/Lynk", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-05-28", "Catatan": ""},
            {"ID": "F4-08", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 20-21", "Kategori": "Website", "Aktivitas": "Tambahkan fitur Kalkulator Interaktif Gratis sederhana di website (Kalkulator Denda Keterlambatan / Simulasi SBU) untuk magnet SEO.", "Alat": "React / Next.js", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-06-04", "Catatan": ""},
            {"ID": "F4-09", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 21-22", "Kategori": "Marketing/Funnel", "Aktivitas": "Uji coba iklan berbayar skala kecil (Meta/Google Ads Rp 50rb/hari) khusus mengarahkan trafik ke Lead Magnet berkonversi tertinggi.", "Alat": "Meta Ads / Google Ads", "Status": "Belum Mulai", "Prioritas": "Rendah", "Target": "2027-06-11", "Catatan": "Hanya jalankan jika konversi organik sudah terbukti positif."},
            {"ID": "F4-10", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 22-23", "Kategori": "Teknis/Automasi", "Aktivitas": "Luncurkan publik Dashboard Monitoring SPSE v1.0 dengan skema langganan bulanan/tahunan (pendapatan berulang / recurring).", "Alat": "spse-scraper-react + Payment", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-06-18", "Catatan": ""},
            {"ID": "F4-11", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 23-24", "Kategori": "Marketing/Funnel", "Aktivitas": "Bangun komunitas alumni/pelanggan aktif (Grup WA/Telegram terkurasi) untuk retensi & pembaruan regulasi berkala.", "Alat": "Telegram / WA Community", "Status": "Belum Mulai", "Prioritas": "Sedang", "Target": "2027-06-22", "Catatan": ""},
            {"ID": "F4-12", "Fase": "Fase 4: Skala & SaaS", "Minggu": "Minggu 24", "Kategori": "Kepatuhan/Etik", "Aktivitas": "Evaluasi Semester 1 menyeluruh: review profitabilitas per lini produk, optimasi otomasi, dan susun Roadmap Semester 2.", "Alat": "Dashboard & Analitik", "Status": "Belum Mulai", "Prioritas": "Tinggi", "Target": "2027-06-28", "Catatan": ""},
        ],
        "milestones": [
            {"No": 1, "Fase": "Fase 1: Fondasi", "Milestone": "Website & Identitas Brand Live", "Deliverable": "Landing page Sobat Pengadaan online dengan navigasi 5 Tahap PBJ, Blog, & Katalog.", "DoD": "Domain aktif HTTPS, tampilan mobile rapi, GA4 & GSC terhubung.", "Mulai": "2026-12-09", "Target": "2027-01-08", "Status": "Sedang Berjalan"},
            {"No": 2, "Fase": "Fase 1: Fondasi", "Milestone": "Rilis Konten Perdana (Mini Kompetisi V6)", "Deliverable": "1 Artikel SEO tuntas + 1 Video YouTube (revisi Rp 200 Juta) + 3 Klip 9:16.", "DoD": "Zero salah ketik angka/regulasi, terbit serentak di Web, YT, IG, TikTok.", "Mulai": "2026-12-15", "Target": "2027-01-10", "Status": "Sedang Berjalan"},
            {"No": 3, "Fase": "Fase 1: Fondasi", "Milestone": "Lead Magnet & Produk Pintu Masuk #1 Siap Jual", "Deliverable": "PDF Checklist Anti-Gugur + Database Excel AHSP Otomatis + Payment Gateway aktif.", "DoD": "Uji coba checkout berhasil & pengiriman file Excel otomatis berjalan lancar.", "Mulai": "2026-12-22", "Target": "2027-01-10", "Status": "Belum Mulai"},
            {"No": 4, "Fase": "Fase 2: Mesin Konten", "Milestone": "Otomatisasi Pipeline Konten Penuh", "Deliverable": "Skrip Artikel->JSON->Video (Gemini API) + App Auto-Dubbing Streamlit berjalan.", "DoD": "Waktu produksi 1 paket konten (artikel+YT+3 shorts) turun di bawah 4 jam.", "Mulai": "2027-01-11", "Target": "2027-01-20", "Status": "Belum Mulai"},
            {"No": 5, "Fase": "Fase 2: Mesin Konten", "Milestone": "Konsistensi Publikasi 8 Paket Konten Baru", "Deliverable": "Total 9 Artikel SEO tuntas, 9 Video YouTube, & 27 Klip Pendek aktif.", "DoD": "Trafik organik mulai masuk di GSC & minimal 150 kontak terkumpul via Lead Magnet.", "Mulai": "2027-01-15", "Target": "2027-02-14", "Status": "Belum Mulai"},
            {"No": 6, "Fase": "Fase 2: Mesin Konten", "Milestone": "Traksi Penjualan Pertama & Testimoni", "Deliverable": "Penjualan organik Produk Excel AHSP (Individu & Pro Bundle) + 5 testimoni asli.", "DoD": "Minimal 15 transaksi tervalidasi tanpa komplain error rumus Excel.", "Mulai": "2027-01-25", "Target": "2027-02-16", "Status": "Belum Mulai"},
            {"No": 7, "Fase": "Fase 3: Validasi Kelas", "Milestone": "Validasi Pasar via Pre-Order Live Workshop", "Deliverable": "Sales page + video preview 2 menit + pembukaan pendaftaran Batch 1.", "DoD": "Minimal 10 peserta berbayar mendaftar sebelum kelas dimulai (validasi demand).", "Mulai": "2027-02-17", "Target": "2027-03-08", "Status": "Belum Mulai"},
            {"No": 8, "Fase": "Fase 3: Validasi Kelas", "Milestone": "Eksekusi Live Workshop & Konversi Evergreen", "Deliverable": "2 sesi praktik akhir pekan (screen recording) + unggah 8-12 modul ke LMS.", "DoD": "Kepuasan peserta >= 4.5/5 & Evergreen Course siap dijual otomatis 24 jam.", "Mulai": "2027-03-09", "Target": "2027-03-20", "Status": "Belum Mulai"},
            {"No": 9, "Fase": "Fase 3: Validasi Kelas", "Milestone": "Funnel Otomatis & Upsell Aktif", "Deliverable": "Alur Lead Magnet -> WA/Email Series -> Excel AHSP -> Upsell Kelas berjalan.", "DoD": "Transaksi produk digital terjadi secara pasif tiap minggu tanpa promosi manual.", "Mulai": "2027-03-15", "Target": "2027-03-26", "Status": "Belum Mulai"},
            {"No": 10, "Fase": "Fase 4: Skala & SaaS", "Milestone": "Rilis Beta Dashboard Monitoring SPSE", "Deliverable": "Aplikasi web spse-scraper-react + ringkasan AI Gemini online untuk 20-30 beta user.", "DoD": "Server stabil, login aktif, data paket SPSE publik terbarui otomatis.", "Mulai": "2027-04-01", "Target": "2027-04-23", "Status": "Belum Mulai"},
            {"No": 11, "Fase": "Fase 4: Skala & SaaS", "Milestone": "Peluncuran Sobat Pengadaan Pro Bundle", "Deliverable": "Paket lengkap semua bidang AHSP + SMKK + Template Kontrak + Update 1 tahun.", "DoD": "Menjadi penyumbang margin terbesar dari segmen penyedia/kontraktor.", "Mulai": "2027-04-15", "Target": "2027-05-07", "Status": "Belum Mulai"},
            {"No": 12, "Fase": "Fase 4: Skala & SaaS", "Milestone": "Rilis Kelas Praktik #2 (Manajemen Kontrak)", "Deliverable": "Modul praktik MC-0, Adendum, Eskalasi s.d. FHO + file kerja administrasi.", "DoD": "Terjual ke alumni Batch 1 (repeat order) dan pembeli baru.", "Mulai": "2027-05-01", "Target": "2027-05-24", "Status": "Belum Mulai"},
            {"No": 13, "Fase": "Fase 4: Skala & SaaS", "Milestone": "Peluncuran Publik SPSE SaaS & Program Afiliasi", "Deliverable": "Langganan bulanan Dashboard SPSE terbuka + sistem komisi afiliasi aktif.", "DoD": "Pendapatan berulang (MRR) terbentuk dari minimal 25 pelanggan aktif.", "Mulai": "2027-05-20", "Target": "2027-06-18", "Status": "Belum Mulai"},
            {"No": 14, "Fase": "Fase 4: Skala & SaaS", "Milestone": "Audit Semester 1 & Ekosistem Komunitas", "Deliverable": "Total 25+ Artikel SEO, 25+ Video YT, 75+ Shorts, 1.000+ database kontak.", "DoD": "Target omzet 6 bulan tercapai & kepatuhan etik ASN terjaga 100%.", "Mulai": "2027-06-15", "Target": "2027-06-28", "Status": "Belum Mulai"},
        ],
        "kpi": [
            {"No": 1, "Pilar": "Website & SEO", "Indikator": "Jumlah Artikel Tuntas PBJ Terbit", "Satuan": "Artikel", "Target_Bln1": 2.0, "Target_Bln3": 12.0, "Target_Bln6": 28.0, "Realisasi": 0.0, "Sumber": "CMS Website / Blog", "Link": None},
            {"No": 2, "Pilar": "Website & SEO", "Indikator": "Pengunjung Organik Bulanan Website", "Satuan": "Visitor/bln", "Target_Bln1": 300.0, "Target_Bln3": 2500.0, "Target_Bln6": 8000.0, "Realisasi": 0.0, "Sumber": "Google Analytics 4 & GSC", "Link": None},
            {"No": 3, "Pilar": "Website & SEO", "Indikator": "Rata-rata Durasi Baca Artikel", "Satuan": "Menit", "Target_Bln1": 2.5, "Target_Bln3": 3.5, "Target_Bln6": 4.0, "Realisasi": 0.0, "Sumber": "Google Analytics 4", "Link": None},
            {"No": 4, "Pilar": "Konten & Video", "Indikator": "Video Edukasi Lengkap (YouTube)", "Satuan": "Video", "Target_Bln1": 2.0, "Target_Bln3": 12.0, "Target_Bln6": 28.0, "Realisasi": 1.0, "Sumber": "YouTube Studio", "Link": None},
            {"No": 5, "Pilar": "Konten & Video", "Indikator": "Klip Pendek 9:16 (Reels/TikTok/Shorts)", "Satuan": "Klip", "Target_Bln1": 6.0, "Target_Bln3": 36.0, "Target_Bln6": 84.0, "Realisasi": 0.0, "Sumber": "IG, TikTok, YouTube Shorts", "Link": None},
            {"No": 6, "Pilar": "Konten & Video", "Indikator": "Total Views Bulanan Semua Kanal Video", "Satuan": "Views/bln", "Target_Bln1": 5000.0, "Target_Bln3": 40000.0, "Target_Bln6": 150000.0, "Realisasi": 0.0, "Sumber": "Analitik Gabungan Kanal", "Link": None},
            {"No": 7, "Pilar": "Akuisisi Database", "Indikator": "Jumlah Kontak Aktif (Unduh Lead Magnet)", "Satuan": "Kontak", "Target_Bln1": 50.0, "Target_Bln3": 350.0, "Target_Bln6": 1250.0, "Realisasi": 0.0, "Sumber": "Database Email / WA Form", "Link": "lead"},
            {"No": 8, "Pilar": "Akuisisi Database", "Indikator": "Konversi Pengunjung ke Lead Magnet", "Satuan": "%", "Target_Bln1": 5.0, "Target_Bln3": 8.0, "Target_Bln6": 10.0, "Realisasi": 0.0, "Sumber": "Total Leads / Visitor Web", "Link": None},
            {"No": 9, "Pilar": "Monetisasi", "Indikator": "Penjualan Database Excel AHSP (Individu)", "Satuan": "Unit (akum)", "Target_Bln1": 5.0, "Target_Bln3": 40.0, "Target_Bln6": 115.0, "Realisasi": 0.0, "Sumber": "Dashboard Payment Gateway", "Link": "tripwire"},
            {"No": 10, "Pilar": "Monetisasi", "Indikator": "Penjualan Sobat Pengadaan Pro Bundle", "Satuan": "Unit (akum)", "Target_Bln1": 0.0, "Target_Bln3": 10.0, "Target_Bln6": 50.0, "Realisasi": 0.0, "Sumber": "Dashboard Payment Gateway", "Link": "bundle"},
            {"No": 11, "Pilar": "Monetisasi", "Indikator": "Peserta Kelas Praktik (Live + Evergreen)", "Satuan": "Peserta", "Target_Bln1": 0.0, "Target_Bln3": 18.0, "Target_Bln6": 63.0, "Realisasi": 0.0, "Sumber": "LMS / Payment Gateway", "Link": "course"},
            {"No": 12, "Pilar": "Monetisasi", "Indikator": "Pelanggan Aktif Web Dashboard SPSE", "Satuan": "Subscriber", "Target_Bln1": 0.0, "Target_Bln3": 0.0, "Target_Bln6": 35.0, "Realisasi": 0.0, "Sumber": "Sistem Langganan SaaS", "Link": "saas"},
            {"No": 13, "Pilar": "Monetisasi", "Indikator": "Akumulasi Omzet Bruto (Rp)", "Satuan": "Rupiah", "Target_Bln1": 495000.0, "Target_Bln3": 16932000.0, "Target_Bln6": 73947000.0, "Realisasi": 0.0, "Sumber": "Simulasi Monetisasi", "Link": "revenue"},
            {"No": 14, "Pilar": "Efisiensi & Etik", "Indikator": "Waktu Produksi per 1 Paket Konten", "Satuan": "Jam (<=)", "Target_Bln1": 6.0, "Target_Bln3": 4.0, "Target_Bln6": 3.0, "Realisasi": 0.0, "Sumber": "Log Kerja Pribadi", "Link": None},
            {"No": 15, "Pilar": "Efisiensi & Etik", "Indikator": "Kepatuhan Etik ASN & Akurasi Regulasi", "Satuan": "%", "Target_Bln1": 100.0, "Target_Bln3": 100.0, "Target_Bln6": 100.0, "Realisasi": 100.0, "Sumber": "Audit Mandiri", "Link": None},
        ],
        "content_bank": [
            {"No": 1, "Tahap_PBJ": "3. Pemilihan", "Judul": "Alur Lengkap Mini Kompetisi E-Katalog V6: Dari Persiapan s.d. Kontrak", "Hook_3_Klip": "1) Momen gembok otomatis saat 1 penawaran masuk | 2) Menang tapi lupa konfirmasi = sanksi | 3) Batas Rp 200 Juta: PP vs Pokja", "Format_Video": "Gemini Notebook + Revisi FFmpeg", "Lead_Magnet": "Checklist Anti-Gugur Mini Kompetisi V6 (PDF)", "Target_Produk": "Kelas Praktik Mini Kompetisi & HPS", "Status": "Render Video"},
            {"No": 2, "Tahap_PBJ": "2. Persiapan", "Judul": "Panduan Lengkap Cara Hitung AHSP Terbaru (Umum, Cipta Karya & Bina Marga)", "Hook_3_Klip": "1) Beda koefisien lama vs baru | 2) Kesalahan umum salah input indeks upah/bahan | 3) Hitung manual 15 menit vs otomatis 10 detik", "Format_Video": "Remotion / Manim Presisi", "Lead_Magnet": "Sampel 10 Item Database Excel AHSP", "Target_Produk": "Database Excel AHSP Otomatis", "Status": "Ide"},
            {"No": 3, "Tahap_PBJ": "2. Persiapan", "Judul": "Komponen Wajib Biaya SMKK dalam HPS & RAB Konstruksi", "Hook_3_Klip": "1) 9 komponen SMKK yang sering terlewat | 2) Apakah biaya SMKK boleh nol? | 3) Cara cek kewajaran biaya K3 di penawaran", "Format_Video": "Gemini Notebook + Remotion", "Lead_Magnet": "Checklist 9 Komponen SMKK (PDF)", "Target_Produk": "Pro Bundle AHSP + SMKK", "Status": "Ide"},
            {"No": 4, "Tahap_PBJ": "3. Pemilihan", "Judul": "Perbandingan Perlem LKPP Terbaru vs Perlem 12/2021: Apa yang Berubah?", "Hook_3_Klip": "1) 3 perubahan paling krusial di evaluasi tender | 2) Dampak aturan baru bagi Pokja & Kontraktor | 3) Poin yang bikin penawaran gugur instan", "Format_Video": "Gemini Notebook + Slide Overlay", "Lead_Magnet": "Matriks Komparasi Pasal Perlem (PDF)", "Target_Produk": "Kelas Praktik Pemilihan PBJ", "Status": "Ide"},
            {"No": 5, "Tahap_PBJ": "3. Pemilihan", "Judul": "Cara Tepat Membaca Syarat Kualifikasi SBU, KBLI & Kemampuan Dasar (KD)", "Hook_3_Klip": "1) Salah subklasifikasi SBU = langsung gugur | 2) Rumus cepat hitung KD agar tidak salah klaim | 3) Cara cek validitas SBU sebelum upload", "Format_Video": "Remotion / Manim Presisi", "Lead_Magnet": "Kalkulator & Checklist Kualifikasi SBU", "Target_Produk": "Kelas Praktik Pemilihan PBJ", "Status": "Ide"},
            {"No": 6, "Tahap_PBJ": "2. Persiapan", "Judul": "Teknik Menyusun HPS yang Wajar & Aman dari Temuan Audit", "Hook_3_Klip": "1) Sumber referensi harga yang sah menurut aturan | 2) Bedanya HPS vs Pagu Anggaran vs Harga Pasar | 3) Kenapa survei harga tunggal sangat berisiko", "Format_Video": "Gemini Notebook + Screen Rec", "Lead_Magnet": "Template Kertas Kerja Survei Harga", "Target_Produk": "Database Excel AHSP & Kelas HPS", "Status": "Ide"},
            {"No": 7, "Tahap_PBJ": "3. Pemilihan", "Judul": "Evaluasi Kewajaran Harga Penawaran di Bawah 80% HPS: Langkah Klarifikasi", "Hook_3_Klip": "1) Menawar <80% HPS tidak otomatis gugur | 2) Cara kerja klarifikasi harga satuan timpang | 3) Risiko Jaminan Pelaksanaan naik jadi 5% HPS", "Format_Video": "Remotion / Manim Presisi", "Lead_Magnet": "Checklist Klarifikasi Harga Timpang", "Target_Produk": "Kelas Praktik HPS & Evaluasi", "Status": "Ide"},
            {"No": 8, "Tahap_PBJ": "3. Pemilihan", "Judul": "Prosedur Sanggah & Sanggah Banding Tender Konstruksi yang Benar", "Hook_3_Klip": "1) Kapan sanggah pasti ditolak vs diterima | 2) Syarat jaminan sanggah banding 1% HPS | 3) Menghitung tenggat hari kerja agar tak telat", "Format_Video": "Gemini Notebook", "Lead_Magnet": "Template Kerangka Surat Sanggah", "Target_Produk": "Kelas Praktik Pemilihan PBJ", "Status": "Ide"},
            {"No": 9, "Tahap_PBJ": "1. Perencanaan", "Judul": "Kesalahan Fatal Pemaketan Pekerjaan Konstruksi & Penyusunan KAK/RUP", "Hook_3_Klip": "1) Larangan memecah paket untuk hindari tender | 2) Isi wajib KAK agar tidak memicu adendum | 3) Cara membaca peluang paket sejak RUP tayang", "Format_Video": "Gemini Notebook", "Lead_Magnet": "Checklist Review KAK & Pemaketan", "Target_Produk": "Template Kertas Kerja Perencanaan", "Status": "Ide"},
            {"No": 10, "Tahap_PBJ": "4. Kontrak", "Judul": "Panduan Mutual Check (MC-0 / MC-100) & Adendum Kontrak Konstruksi", "Hook_3_Klip": "1) Batas maksimal tambah-kurang nilai kontrak 10% | 2) Beda kontrak Lumsum vs Harga Satuan saat MC-0 | 3) Dokumen wajib agar adendum lolos pemeriksaan", "Format_Video": "Screen Recording + Remotion", "Lead_Magnet": "Checklist Kelengkapan Dokumen Adendum", "Target_Produk": "Kelas Praktik Manajemen Kontrak", "Status": "Ide"},
            {"No": 11, "Tahap_PBJ": "4. Kontrak", "Judul": "Aturan Denda Keterlambatan, Pemberian Kesempatan 50 Hari & Pemutusan Kontrak", "Hook_3_Klip": "1) Denda 1/1000 per hari: dari sisa atau total kontrak? | 2) Syarat PPK boleh memberi perpanjangan 50 hari | 3) Kapan penyedia masuk Daftar Hitam", "Format_Video": "Remotion / Manim Presisi", "Lead_Magnet": "Kalkulator Simulasi Denda (Web)", "Target_Produk": "Kelas Praktik Manajemen Kontrak", "Status": "Ide"},
            {"No": 12, "Tahap_PBJ": "5. Serah Terima & SPSE", "Judul": "Panduan PHO, FHO & Cara Memantau Data Publik Tender SPSE Secara Efisien", "Hook_3_Klip": "1) Perbedaan hak & tanggung jawab saat PHO vs FHO | 2) Cara baca tren pagu & histori paket di SPSE | 3) Menghemat waktu cari paket tender tiap pagi", "Format_Video": "Screen Recording Demo SPSE", "Lead_Magnet": "Akses Trial Dashboard SPSE (7 Hari)", "Target_Produk": "Langganan Web Dashboard SPSE", "Status": "Ide"},
        ],
        "monetization_products": [
            {"Key": "lead", "Produk": "Lead Magnet Gratis (Checklist / Sampel AHSP)", "Harga": 0, "Bln1": 50, "Bln2": 120, "Bln3": 180, "Bln4": 250, "Bln5": 300, "Bln6": 350},
            {"Key": "tripwire", "Produk": "Tripwire: Database Excel AHSP per Bidang", "Harga": 99000, "Bln1": 5, "Bln2": 15, "Bln3": 20, "Bln4": 25, "Bln5": 25, "Bln6": 25},
            {"Key": "bundle", "Produk": "Pro Bundle: Semua Bidang AHSP + SMKK + Update", "Harga": 399000, "Bln1": 0, "Bln2": 4, "Bln3": 6, "Bln4": 10, "Bln5": 14, "Bln6": 16},
            {"Key": "course", "Produk": "Core Offer: Kelas Praktik (Workshop / Evergreen)", "Harga": 499000, "Bln1": 0, "Bln2": 0, "Bln3": 18, "Bln4": 12, "Bln5": 15, "Bln6": 18},
            {"Key": "saas", "Produk": "Recurring SaaS: Web Dashboard SPSE (Bulanan)", "Harga": 149000, "Bln1": 0, "Bln2": 0, "Bln3": 0, "Bln4": 15, "Bln5": 25, "Bln6": 35},
        ],
        "monetization_costs": [
            {"Komponen": "Domain, Hosting & Server Web/SPSE", "Bln1": 250000, "Bln2": 100000, "Bln3": 100000, "Bln4": 250000, "Bln5": 250000, "Bln6": 250000},
            {"Komponen": "Langganan Google AI Pro (Promo Mhs)", "Bln1": 77000, "Bln2": 77000, "Bln3": 77000, "Bln4": 77000, "Bln5": 77000, "Bln6": 77000},
            {"Komponen": "Gemini API / Cloud & Zoom/Tools", "Bln1": 50000, "Bln2": 100000, "Bln3": 250000, "Bln4": 200000, "Bln5": 200000, "Bln6": 250000},
            {"Komponen": "Anggaran Uji Coba Iklan / Promosi", "Bln1": 0, "Bln2": 0, "Bln3": 300000, "Bln4": 500000, "Bln5": 750000, "Bln6": 1000000},
        ],
        "pg_fee_pct": 3.0,
        "compliance": [
            {"Aspek": "Identitas Brand", "Wajib": "Gunakan nama merek independen 'Sobat Pengadaan' sebagai edukator umum.", "Dilarang": "Menonjolkan jabatan, logo instansi, atau mengatasnamakan BP2JK/Kementerian dalam promosi produk.", "Risiko": "Sangat Tinggi", "Patuh": True},
            {"Aspek": "Waktu & Fasilitas", "Wajib": "Produksi konten, coding, dan kelas Live dilakukan murni di luar jam kedinasan menggunakan laptop/internet pribadi.", "Dilarang": "Menggunakan komputer kantor, jam kerja dinas, atau fasilitas negara untuk mengurus produk berbayar.", "Risiko": "Sangat Tinggi", "Patuh": True},
            {"Aspek": "Benturan Kepentingan", "Wajib": "Jual produk netral & terbuka untuk semua (database AHSP publik, kelas regulasi umum, dashboard data publik).", "Dilarang": "Menawarkan jasa konsultasi privat, review dokumen penawaran paket aktif, atau pendampingan pemenangan tender.", "Risiko": "Sangat Tinggi", "Patuh": True},
            {"Aspek": "Sumber Data & Materi", "Wajib": "Gunakan 100% regulasi resmi publik (Perpres, Perlem LKPP, Permen PU) dan contoh kasus fiktif/simulasi.", "Dilarang": "Membocorkan dokumen internal, kertas kerja evaluasi paket aktif, atau data non-publik instansi.", "Risiko": "Sangat Tinggi", "Patuh": True},
            {"Aspek": "Akurasi Teknis (QA)", "Wajib": "Selalu cek ulang satuan nominal (Juta vs Miliar), nomor pasal, & rumus Excel hasil AI sebelum terbit.", "Dilarang": "Mengunggah mentah-mentah output AI (teks/video/Excel) tanpa verifikasi manual.", "Risiko": "Tinggi", "Patuh": True},
        ],
        "tech_stack": [
            {"Area": "Strategi Bisnis & Kurikulum", "Alat_Model": "Gemini 4 Carbon", "Peran": "Menyusun kurikulum kelas, analisis kompetitor, & arsitektur sistem besar (pakai di tahap blueprint saja).", "Prioritas": "Saat Perencanaan"},
            {"Area": "Fondasi Website & UI/UX", "Alat_Model": "Gemini 4 Neon / Claude Sonnet 5.5", "Peran": "Membangun struktur React/Next.js, layout landing page, & merapikan detail desain Tailwind.", "Prioritas": "Tahap Bangun Awal"},
            {"Area": "Revisi Cepat & Copywriting", "Alat_Model": "Gemini 4 Hydrogen", "Peran": "Mengisi teks blog, variasi hook video pendek, caption sosmed, & perbaikan CSS ringan (sangat hemat kuota).", "Prioritas": "Harian / Rutin"},
            {"Area": "Video Konsep 5-8 Menit", "Alat_Model": "Gemini NotebookLM + FFmpeg", "Peran": "Mengubah PPTX regulasi menjadi video narasi YouTube + perbaikan overlay angka/dubbing Indonesia.", "Prioritas": "Konten YouTube"},
            {"Area": "Video Pendek 9:16 & Angka", "Alat_Model": "Remotion / Manim + Gemini API", "Peran": "Membuat klip vertikal brand Sobat Pengadaan tanpa watermark & animasi hitungan presisi AHSP/HPS.", "Prioritas": "Reels/TikTok/Shorts"},
            {"Area": "Produk Excel AHSP", "Alat_Model": "app_ahsp.py (pdfplumber + openpyxl)", "Peran": "Mengekstrak PDF AHSP (Umum, Cipta Karya, Bina Marga, SMKK) menjadi workbook Excel otomatis siap jual.", "Prioritas": "Produk Utama #1"},
            {"Area": "Aplikasi Monitoring SPSE", "Alat_Model": "spse-scraper-react + Gemini API", "Peran": "Aplikasi web pencarian paket SPSE publik + ringkasan syarat kualifikasi AI (model SaaS Fase 4).", "Prioritas": "Produk SaaS Fase 4"},
            {"Area": "Sinkronisasi Antar Laptop", "Alat_Model": "GitHub + file PROGRESS.md", "Peran": "Menjaga kontinuitas kode & konteks chat Antigravity lintas PC secara aman tanpa API key bocor (.env).", "Prioritas": "Setiap Akhir Sesi"},
        ],
    }


# ==============================================================================
# PERSISTENSI DATA LOKAL (JSON — AMAN UNTUK SINKRONISASI GIT)
# ==============================================================================
def load_data() -> dict:
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            # Pastikan kunci utama lengkap
            default = get_default_data()
            for k, v in default.items():
                if k not in data:
                    data[k] = v
            return data
        except Exception:
            pass
    data = get_default_data()
    save_data(data)
    return data


def save_data(data: dict) -> None:
    data["meta"]["last_updated"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def clean_str(val, default: str = "") -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return default
    s = str(val).strip()
    return s if s else default


def clean_float(val, default: float = 0.0) -> float:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return default
    try:
        num = float(val)
        return default if pd.isna(num) else num
    except (TypeError, ValueError):
        return default


def clean_int(val, default: int = 0) -> int:
    return int(round(clean_float(val, float(default))))


def sanitize_records(df: pd.DataFrame, defaults: dict) -> list[dict]:
    records = []
    for idx, row in df.iterrows():
        rec = {}
        for col, default_val in defaults.items():
            raw = row.get(col, default_val)
            if isinstance(default_val, bool):
                rec[col] = bool(raw) if raw is not None and not (isinstance(raw, float) and pd.isna(raw)) else default_val
            elif isinstance(default_val, int):
                rec[col] = clean_int(raw, default_val if col != "No" else idx + 1)
            elif isinstance(default_val, float):
                rec[col] = clean_float(raw, default_val)
            else:
                rec[col] = clean_str(raw, default_val)
        records.append(rec)
    return records


def format_rp(val: float) -> str:
    return f"Rp {val:,.0f}".replace(",", ".")


# ==============================================================================
# KALKULASI FINANSIAL & EKSPOR EXCEL
# ==============================================================================
def compute_financials(data: dict) -> dict:
    months = ["Bln1", "Bln2", "Bln3", "Bln4", "Bln5", "Bln6"]
    month_labels = ["Bln 1", "Bln 2", "Bln 3", "Bln 4", "Bln 5", "Bln 6"]
    df_prod = pd.DataFrame(data["monetization_products"])
    df_cost = pd.DataFrame(data["monetization_costs"])
    pg_rate = float(data.get("pg_fee_pct", 3.0)) / 100.0

    # Revenue per paid product
    rev_rows = []
    for _, row in df_prod.iterrows():
        if row["Harga"] > 0:
            r = {"Key": row["Key"], "Produk": row["Produk"]}
            total = 0.0
            for m, ml in zip(months, month_labels):
                val = float(row["Harga"]) * float(row[m])
                r[ml] = val
                total += val
            r["Total 6 Bln"] = total
            rev_rows.append(r)

    df_rev = pd.DataFrame(rev_rows)
    total_rev_6m = df_rev["Total 6 Bln"].sum() if not df_rev.empty else 0.0
    if not df_rev.empty:
        df_rev["Kontribusi (%)"] = df_rev["Total 6 Bln"].apply(
            lambda x: (x / total_rev_6m * 100.0) if total_rev_6m > 0 else 0.0
        )

    monthly_rev = {ml: df_rev[ml].sum() if not df_rev.empty else 0.0 for ml in month_labels}

    # Costs + Payment Gateway fee
    monthly_fixed_cost = {
        ml: df_cost[m].sum() if not df_cost.empty else 0.0
        for m, ml in zip(months, month_labels)
    }
    monthly_pg_cost = {ml: round(monthly_rev[ml] * pg_rate) for ml in month_labels}
    monthly_total_cost = {ml: monthly_fixed_cost[ml] + monthly_pg_cost[ml] for ml in month_labels}
    monthly_profit = {ml: monthly_rev[ml] - monthly_total_cost[ml] for ml in month_labels}
    monthly_margin = {
        ml: (monthly_profit[ml] / monthly_rev[ml] * 100.0) if monthly_rev[ml] > 0 else 0.0
        for ml in month_labels
    }

    total_cost_6m = sum(monthly_total_cost.values())
    total_profit_6m = total_rev_6m - total_cost_6m
    margin_6m = (total_profit_6m / total_rev_6m * 100.0) if total_rev_6m > 0 else 0.0

    df_summary = pd.DataFrame(
        {
            "Bulan": month_labels,
            "Omzet Bruto": [monthly_rev[ml] for ml in month_labels],
            "Biaya Tetap & Ops": [monthly_fixed_cost[ml] for ml in month_labels],
            "Biaya Payment Gateway": [monthly_pg_cost[ml] for ml in month_labels],
            "Total Biaya": [monthly_total_cost[ml] for ml in month_labels],
            "Laba Bersih": [monthly_profit[ml] for ml in month_labels],
            "Margin (%)": [monthly_margin[ml] for ml in month_labels],
        }
    )

    return {
        "df_prod": df_prod,
        "df_rev": df_rev,
        "df_summary": df_summary,
        "total_rev_6m": total_rev_6m,
        "total_cost_6m": total_cost_6m,
        "total_profit_6m": total_profit_6m,
        "margin_6m": margin_6m,
        "monthly_rev": monthly_rev,
    }


@st.cache_data(show_spinner=False)
def build_excel_export_cached(data_json: str) -> bytes:
    parsed = json.loads(data_json)
    fin = compute_financials(parsed)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pd.DataFrame(parsed["checklist"]).to_excel(writer, sheet_name="Checklist_Eksekusi", index=False)
        pd.DataFrame(parsed["milestones"]).to_excel(writer, sheet_name="Roadmap_Milestone", index=False)
        pd.DataFrame(parsed["kpi"]).drop(columns=["Link"], errors="ignore").to_excel(
            writer, sheet_name="KPI_Indikator", index=False
        )
        pd.DataFrame(parsed["content_bank"]).to_excel(writer, sheet_name="Bank_Konten_PBJ", index=False)
        fin["df_summary"].to_excel(writer, sheet_name="Ringkasan_Finansial", index=False)
        pd.DataFrame(parsed["compliance"]).to_excel(writer, sheet_name="Kepatuhan_Etik", index=False)
        pd.DataFrame(parsed["tech_stack"]).to_excel(writer, sheet_name="Tech_Stack", index=False)
    return output.getvalue()


def sync_kpi_targets(data: dict, fin: dict) -> pd.DataFrame:
    df_kpi = pd.DataFrame(data["kpi"]).copy()
    prod_map = {r["Key"]: r for r in data["monetization_products"]}
    m_rev = fin["monthly_rev"]

    for idx, row in df_kpi.iterrows():
        link = row.get("Link")
        if link in prod_map:
            p = prod_map[link]
            if link == "saas":
                df_kpi.at[idx, "Target_Bln1"] = float(p["Bln1"])
                df_kpi.at[idx, "Target_Bln3"] = float(p["Bln3"])
                df_kpi.at[idx, "Target_Bln6"] = float(p["Bln6"])
            else:
                df_kpi.at[idx, "Target_Bln1"] = float(p["Bln1"])
                df_kpi.at[idx, "Target_Bln3"] = float(p["Bln1"] + p["Bln2"] + p["Bln3"])
                df_kpi.at[idx, "Target_Bln6"] = float(
                    p["Bln1"] + p["Bln2"] + p["Bln3"] + p["Bln4"] + p["Bln5"] + p["Bln6"]
                )
        elif link == "revenue":
            df_kpi.at[idx, "Target_Bln1"] = float(m_rev["Bln 1"])
            df_kpi.at[idx, "Target_Bln3"] = float(m_rev["Bln 1"] + m_rev["Bln 2"] + m_rev["Bln 3"])
            df_kpi.at[idx, "Target_Bln6"] = float(fin["total_rev_6m"])

    # Hitung % Capaian vs Bln 3 (atau Bln 6 jika target Bln 3 = 0) & Status Evaluasi
    pcts = []
    statuses = []
    for _, row in df_kpi.iterrows():
        real = float(row["Realisasi"])
        t3 = float(row["Target_Bln3"])
        t6 = float(row["Target_Bln6"])
        is_lower_better = row["Satuan"] == "Jam (<=)"

        if real == 0:
            pct = 0.0
            status = "Belum Diisi"
        else:
            if is_lower_better:
                pct = 100.0 if real <= t3 else (t3 / real * 100.0)
            else:
                denom = t3 if t3 > 0 else t6
                pct = (real / denom * 100.0) if denom > 0 else 0.0

            if pct >= 100.0:
                status = "Tercapai"
            elif pct >= 70.0:
                status = "On Track"
            else:
                status = "Perlu Perbaikan"
        pcts.append(round(pct, 1))
        statuses.append(status)

    df_kpi["Capaian (%)"] = pcts
    df_kpi["Status Evaluasi"] = statuses
    return df_kpi


# ==============================================================================
# INISIALISASI STATE
# ==============================================================================
if "roadmap_data" not in st.session_state:
    st.session_state.roadmap_data = load_data()

data = st.session_state.roadmap_data
fin = compute_financials(data)
df_chk = pd.DataFrame(data["checklist"])

total_tasks = len(df_chk)
done_tasks = int((df_chk["Status"] == "Selesai").sum()) if total_tasks else 0
inprog_tasks = int((df_chk["Status"] == "Sedang Berjalan").sum()) if total_tasks else 0
progress_pct = (done_tasks / total_tasks) if total_tasks else 0.0


# ==============================================================================
# SIDEBAR NAVIGASI & KENDALI CEPAT
# ==============================================================================
with st.sidebar:
    st.markdown("### 🏛️ SOBAT PENGADAAN")
    st.caption("Memahami Aturan, Memudahkan Pengadaan")
    st.divider()

    menu = st.radio(
        "Navigasi Modul",
        [
            "📊 Dashboard Eksekutif",
            "🗺️ Roadmap & Milestone",
            "✅ Checklist Eksekusi",
            "🎯 KPI & Indikator",
            "🎬 Bank Konten PBJ",
            "💰 Simulasi Monetisasi",
            "🛡️ Kepatuhan & Tech Stack",
        ],
        label_visibility="collapsed",
    )

    st.divider()
    st.markdown(f"**Progres Keseluruhan: {progress_pct * 100:.1f}%**")
    st.progress(progress_pct)
    st.caption(f"Selesai: {done_tasks}/{total_tasks} tugas | Berjalan: {inprog_tasks}")
    st.caption(f"Tersimpan di `{os.path.basename(DATA_FILE)}`")
    st.caption(f"Update terakhir: {data['meta'].get('last_updated', '-')}")

    st.divider()
    data_json_str = json.dumps(data, ensure_ascii=False, indent=2)
    if HAS_OPENPYXL:
        excel_bytes = build_excel_export_cached(data_json_str)
        st.download_button(
            label="📥 Ekspor Snapshot ke Excel (.xlsx)",
            data=excel_bytes,
            file_name=f"Sobat_Pengadaan_Roadmap_{date.today().isoformat()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
    json_bytes = data_json_str.encode("utf-8")
    st.download_button(
        label="💾 Backup Data Mentah (.json)",
        data=json_bytes,
        file_name=f"backup_roadmap_{date.today().isoformat()}.json",
        mime="application/json",
        width="stretch",
    )

    with st.expander("⚙️ Pulihkan / Reset Data"):
        uploaded_backup = st.file_uploader(
            "Pulihkan dari file backup (.json)",
            type=["json"],
            key="restore_json_uploader",
        )
        if uploaded_backup is not None:
            if st.button("📂 Muat Backup JSON", width="stretch"):
                try:
                    restored = json.loads(uploaded_backup.getvalue().decode("utf-8"))
                    required_keys = {"checklist", "milestones", "kpi", "content_bank", "monetization_products", "monetization_costs"}
                    if not isinstance(restored, dict) or not required_keys.issubset(restored.keys()):
                        st.error("Format JSON tidak sesuai struktur data Sobat Pengadaan.")
                    else:
                        default = get_default_data()
                        for k, v in default.items():
                            if k not in restored:
                                restored[k] = v
                        st.session_state.roadmap_data = restored
                        save_data(st.session_state.roadmap_data)
                        st.toast("Backup JSON berhasil dipulihkan!", icon="📂")
                        st.rerun()
                except Exception as exc:
                    st.error(f"Gagal membaca file JSON: {exc}")

        st.divider()
        confirm_reset = st.checkbox("Saya yakin ingin reset ke data awal")
        if st.button("Reset ke Default", disabled=not confirm_reset, width="stretch"):
            st.session_state.roadmap_data = get_default_data()
            save_data(st.session_state.roadmap_data)
            st.toast("Data berhasil di-reset ke bawaan awal!", icon="🔄")
            st.rerun()


# ==============================================================================
# HELPER BANNER
# ==============================================================================
def render_banner(title: str, subtitle: str):
    st.markdown(
        f"""
        <div class="brand-banner">
            <h2>{title}</h2>
            <p>{subtitle}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ==============================================================================
# MODUL 1: DASHBOARD EKSEKUTIF
# ==============================================================================
if menu == "📊 Dashboard Eksekutif":
    render_banner(
        "Dashboard Eksekusi Roadmap 6 Bulan — Sobat Pengadaan",
        "Pantau progres checklist, target milestone, fokus aksi minggu ini, dan proyeksi profit secara real-time.",
    )

    # Baris Kartu KPI Utama
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Total Tugas", f"{total_tasks}", f"{inprog_tasks} berjalan")
    c2.metric("Tugas Selesai", f"{done_tasks}", f"{progress_pct * 100:.1f}%")
    c3.metric("Target Omzet 6 Bln", format_rp(fin["total_rev_6m"]))
    c4.metric("Target Laba Bersih", format_rp(fin["total_profit_6m"]), f"Margin {fin['margin_6m']:.1f}%")
    patuh_count = sum(1 for r in data["compliance"] if r.get("Patuh", False))
    c5.metric("Audit Etik ASN", f"{patuh_count}/{len(data['compliance'])}", "Wajib 100%")

    st.markdown('<div class="section-title">1. Progres Eksekusi per Fase</div>', unsafe_allow_html=True)
    phase_order = [
        ("Fase 1: Fondasi", "Hari 1–30 (Des–Jan)"),
        ("Fase 2: Mesin Konten", "Hari 31–60 (Jan–Feb)"),
        ("Fase 3: Validasi Kelas", "Hari 61–90 (Feb–Mar)"),
        ("Fase 4: Skala & SaaS", "Bulan 4–6 (Apr–Jun)"),
    ]
    phase_rows = []
    for p_name, p_period in phase_order:
        sub = df_chk[df_chk["Fase"] == p_name]
        tot = len(sub)
        sel = int((sub["Status"] == "Selesai").sum())
        ber = int((sub["Status"] == "Sedang Berjalan").sum())
        blm = int((sub["Status"] == "Belum Mulai").sum())
        pct = (sel / tot * 100.0) if tot else 0.0
        phase_rows.append(
            {
                "Fase Eksekusi": p_name,
                "Periode": p_period,
                "Total": tot,
                "Selesai": sel,
                "Berjalan": ber,
                "Belum Mulai": blm,
                "Progres (%)": round(pct, 1),
            }
        )

    df_phase = pd.DataFrame(phase_rows)
    st.dataframe(
        df_phase,
        width="stretch",
        hide_index=True,
        alt="Ringkasan progres penyelesaian tugas untuk keempat fase roadmap",
        column_config={
            "Progres (%)": st.column_config.ProgressColumn(
                "Progres (%)", min_value=0, max_value=100, format="%.1f%%"
            )
        },
    )

    # 2 Grafik Berdampingan
    col_g1, col_g2 = st.columns(2)
    with col_g1:
        st.markdown('<div class="section-title">2. Proyeksi Omzet vs Laba Bersih Bulanan</div>', unsafe_allow_html=True)
        if HAS_PLOTLY:
            fig1 = go.Figure()
            fig1.add_trace(
                go.Bar(
                    x=fin["df_summary"]["Bulan"],
                    y=fin["df_summary"]["Omzet Bruto"],
                    name="Omzet Bruto",
                    marker_color=NAVY,
                )
            )
            fig1.add_trace(
                go.Bar(
                    x=fin["df_summary"]["Bulan"],
                    y=fin["df_summary"]["Laba Bersih"],
                    name="Laba Bersih",
                    marker_color=TEAL,
                )
            )
            fig1.update_layout(
                barmode="group",
                height=340,
                margin=dict(l=10, r=10, t=20, b=10),
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
                plot_bgcolor="#FFFFFF",
                paper_bgcolor="#FFFFFF",
            )
            st.plotly_chart(
                fig1,
                width="stretch",
                alt="Perbandingan proyeksi omzet bruto dan laba bersih dari Bulan 1 hingga Bulan 6",
            )
        else:
            st.bar_chart(
                fin["df_summary"].set_index("Bulan")[["Omzet Bruto", "Laba Bersih"]],
                alt="Perbandingan proyeksi omzet bruto dan laba bersih bulanan",
            )

    with col_g2:
        st.markdown('<div class="section-title">3. Kontribusi Omzet 6 Bulan per Produk</div>', unsafe_allow_html=True)
        if HAS_PLOTLY and not fin["df_rev"].empty:
            fig2 = px.bar(
                fin["df_rev"].sort_values("Total 6 Bln", ascending=True),
                x="Total 6 Bln",
                y="Produk",
                orientation="h",
                text_auto=".2s",
                color_discrete_sequence=[GOLD],
            )
            fig2.update_layout(
                height=340,
                margin=dict(l=10, r=10, t=20, b=10),
                yaxis_title="",
                xaxis_title="Total Omzet (Rp)",
                plot_bgcolor="#FFFFFF",
                paper_bgcolor="#FFFFFF",
            )
            st.plotly_chart(
                fig2,
                width="stretch",
                alt="Total kontribusi omzet 6 bulan dari masing-masing lini produk berbayar",
            )
        elif not fin["df_rev"].empty:
            st.bar_chart(
                fin["df_rev"].set_index("Produk")["Total 6 Bln"],
                alt="Total kontribusi omzet 6 bulan per lini produk",
            )

    # Fokus Aksi Berikutnya
    st.markdown('<div class="section-title">4. Fokus Aksi Prioritas Tinggi (Belum Selesai)</div>', unsafe_allow_html=True)
    next_up = df_chk[(df_chk["Status"] != "Selesai") & (df_chk["Prioritas"] == "Tinggi")].head(6)
    st.dataframe(
        next_up[["ID", "Fase", "Minggu", "Kategori", "Aktivitas", "Status", "Target"]],
        width="stretch",
        hide_index=True,
        alt="Daftar hingga 6 tugas prioritas tinggi yang belum selesai",
    )


# ==============================================================================
# MODUL 2: ROADMAP & MILESTONE (GANTT + EDITOR)
# ==============================================================================
elif menu == "🗺️ Roadmap & Milestone":
    render_banner(
        "Master Roadmap & Milestone 6 Bulan (Des 2026 – Jun 2027)",
        "Visualisasi linimasa Gantt dan pengelolaan 14 milestone utama beserta Definition of Done (kriteria selesai).",
    )

    df_ms = pd.DataFrame(data["milestones"])
    fase_list = ["Semua Fase"] + [f for f in df_ms["Fase"].dropna().astype(str).unique() if f]
    pilih_fase = st.selectbox("Filter Fase", fase_list)

    df_ms_view = df_ms if pilih_fase == "Semua Fase" else df_ms[df_ms["Fase"] == pilih_fase]

    if HAS_PLOTLY and not df_ms_view.empty:
        df_gantt = df_ms_view.copy()
        df_gantt["_start"] = pd.to_datetime(df_gantt["Mulai"], errors="coerce")
        df_gantt["_end"] = pd.to_datetime(df_gantt["Target"], errors="coerce")
        invalid_count = int((df_gantt["_start"].isna() | df_gantt["_end"].isna()).sum())
        df_gantt = df_gantt.dropna(subset=["_start", "_end"])
        if invalid_count:
            st.warning(
                f"{invalid_count} milestone dilewati dari grafik Gantt karena tanggal Mulai/Target belum berformat YYYY-MM-DD."
            )
        if not df_gantt.empty:
            fig_gantt = px.timeline(
                df_gantt,
                x_start="_start",
                x_end="_end",
                y="Milestone",
                color="Fase",
                hover_data=["Deliverable", "Status"],
                color_discrete_map={
                    "Fase 1: Fondasi": NAVY,
                    "Fase 2: Mesin Konten": TEAL,
                    "Fase 3: Validasi Kelas": GOLD,
                    "Fase 4: Skala & SaaS": "#2B6CB0",
                },
            )
            fig_gantt.update_yaxes(autorange="reversed")
            fig_gantt.update_layout(
                height=420,
                margin=dict(l=10, r=10, t=20, b=10),
                plot_bgcolor="#FFFFFF",
                paper_bgcolor="#FFFFFF",
                xaxis_title="Linimasa Pelaksanaan",
                yaxis_title="",
            )
            st.plotly_chart(
                fig_gantt,
                width="stretch",
                alt="Linimasa Gantt pelaksanaan milestone Sobat Pengadaan selama 6 bulan",
            )

    st.markdown('<div class="section-title">Daftar & Edit Status Milestone</div>', unsafe_allow_html=True)
    edited_ms = st.data_editor(
        df_ms,
        width="stretch",
        hide_index=True,
        num_rows="dynamic",
        alt="Tabel interaktif daftar dan status milestone roadmap",
        column_config={
            "No": st.column_config.NumberColumn("No", width="small"),
            "Fase": st.column_config.SelectboxColumn(
                "Fase",
                options=["Fase 1: Fondasi", "Fase 2: Mesin Konten", "Fase 3: Validasi Kelas", "Fase 4: Skala & SaaS"],
            ),
            "Status": st.column_config.SelectboxColumn(
                "Status",
                options=["Belum Mulai", "Sedang Berjalan", "Selesai", "Tertunda"],
                required=True,
            ),
            "Mulai": st.column_config.TextColumn("Mulai (YYYY-MM-DD)", width="small"),
            "Target": st.column_config.TextColumn("Target (YYYY-MM-DD)", width="small"),
        },
        key="editor_milestone",
    )
    if st.button("💾 Simpan Perubahan Milestone", type="primary"):
        ms_defaults = {
            "No": 0,
            "Fase": "Fase 1: Fondasi",
            "Milestone": "Milestone Baru",
            "Deliverable": "",
            "DoD": "",
            "Mulai": date.today().isoformat(),
            "Target": date.today().isoformat(),
            "Status": "Belum Mulai",
        }
        st.session_state.roadmap_data["milestones"] = sanitize_records(
            edited_ms.reset_index(drop=True), ms_defaults
        )
        save_data(st.session_state.roadmap_data)
        st.toast("Milestone berhasil disimpan!", icon="✅")
        st.rerun()


# ==============================================================================
# MODUL 3: CHECKLIST EKSEKUSI (48 TUGAS INTERAKTIF)
# ==============================================================================
elif menu == "✅ Checklist Eksekusi":
    render_banner(
        "Checklist Eksekusi Harian & Mingguan (48 Tugas)",
        "Filter tugas berdasarkan fase, kategori, atau prioritas. Ubah status langsung di tabel lalu klik Simpan.",
    )

    f1, f2, f3, f4 = st.columns([2, 2, 1.5, 2.5])
    sel_fase = f1.multiselect("Fase", options=sorted(df_chk["Fase"].dropna().astype(str).unique()), default=[])
    sel_kat = f2.multiselect("Kategori", options=sorted(df_chk["Kategori"].dropna().astype(str).unique()), default=[])
    sel_stat = f3.multiselect(
        "Status", options=["Belum Mulai", "Sedang Berjalan", "Selesai", "Tertunda"], default=[]
    )
    search_q = f4.text_input("Cari Tugas / Alat", placeholder="Ketik kata kunci (misal: AHSP, Remotion)...")

    mask = pd.Series([True] * len(df_chk))
    if sel_fase:
        mask &= df_chk["Fase"].isin(sel_fase)
    if sel_kat:
        mask &= df_chk["Kategori"].isin(sel_kat)
    if sel_stat:
        mask &= df_chk["Status"].isin(sel_stat)
    if search_q.strip():
        q = search_q.strip().lower()
        mask &= (
            df_chk["Aktivitas"].str.lower().str.contains(q, na=False)
            | df_chk["Alat"].str.lower().str.contains(q, na=False)
            | df_chk["ID"].str.lower().str.contains(q, na=False)
        )

    df_filtered = df_chk[mask].copy()
    is_filtered = len(df_filtered) != len(df_chk)

    st.caption(f"Menampilkan **{len(df_filtered)}** dari **{len(df_chk)}** tugas. "
               + ("*(Nonaktifkan filter jika ingin menambah baris tugas baru)*" if is_filtered else "*(Anda dapat menambah baris tugas baru di bagian bawah tabel)*"))

    edited_chk = st.data_editor(
        df_filtered,
        width="stretch",
        hide_index=True,
        height=520,
        num_rows="fixed" if is_filtered else "dynamic",
        alt="Tabel interaktif checklist eksekusi harian dan mingguan Sobat Pengadaan",
        column_config={
            "ID": st.column_config.TextColumn("ID", width="small"),
            "Fase": st.column_config.SelectboxColumn(
                "Fase",
                options=["Fase 1: Fondasi", "Fase 2: Mesin Konten", "Fase 3: Validasi Kelas", "Fase 4: Skala & SaaS"],
            ),
            "Minggu": st.column_config.TextColumn("Minggu", width="small"),
            "Kategori": st.column_config.SelectboxColumn(
                "Kategori",
                options=["Website", "Video & Konten", "Produk Digital", "Marketing/Funnel", "Teknis/Automasi", "Kepatuhan/Etik"],
            ),
            "Aktivitas": st.column_config.TextColumn("Aktivitas / Tugas Konkret", width="large"),
            "Status": st.column_config.SelectboxColumn(
                "Status",
                options=["Belum Mulai", "Sedang Berjalan", "Selesai", "Tertunda"],
                required=True,
            ),
            "Prioritas": st.column_config.SelectboxColumn(
                "Prioritas",
                options=["Tinggi", "Sedang", "Rendah"],
                required=True,
            ),
            "Target": st.column_config.TextColumn("Target", width="small"),
        },
        key="editor_checklist",
    )

    if st.button("💾 Simpan Perubahan Checklist", type="primary"):
        chk_defaults = {
            "ID": "NEW",
            "Fase": "Fase 1: Fondasi",
            "Minggu": "Minggu 1",
            "Kategori": "Website",
            "Aktivitas": "",
            "Alat": "",
            "Status": "Belum Mulai",
            "Prioritas": "Sedang",
            "Target": date.today().isoformat(),
            "Catatan": "",
        }
        if is_filtered:
            # Gabungkan pembaruan baris terfilter kembali ke dataframe utama (termasuk teks yang dikosongkan)
            df_full = df_chk.copy()
            df_full.loc[edited_chk.index] = edited_chk.fillna("")
            st.session_state.roadmap_data["checklist"] = sanitize_records(
                df_full.reset_index(drop=True), chk_defaults
            )
        else:
            st.session_state.roadmap_data["checklist"] = sanitize_records(
                edited_chk.reset_index(drop=True), chk_defaults
            )
        save_data(st.session_state.roadmap_data)
        st.toast("Checklist berhasil diperbarui & tersimpan!", icon="✅")
        st.rerun()


# ==============================================================================
# MODUL 4: KPI & INDIKATOR PENCAPAIAN
# ==============================================================================
elif menu == "🎯 KPI & Indikator":
    render_banner(
        "Indikator Pencapaian (KPI) Terintegrasi",
        "Target monetisasi & kontak otomatis sinkron dari Simulasi Monetisasi. Isi kolom 'Realisasi' setiap akhir bulan.",
    )

    df_kpi_calc = sync_kpi_targets(data, fin)
    df_kpi_calc["Mode Target"] = df_kpi_calc["Link"].apply(
        lambda x: "Auto (Monetisasi)" if pd.notna(x) and x else "Manual"
    )

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Indikator", len(df_kpi_calc))
    k2.metric("Tercapai (>=100%)", int((df_kpi_calc["Status Evaluasi"] == "Tercapai").sum()))
    k3.metric("On Track (70-99%)", int((df_kpi_calc["Status Evaluasi"] == "On Track").sum()))
    k4.metric("Perlu Perbaikan", int((df_kpi_calc["Status Evaluasi"] == "Perlu Perbaikan").sum()))

    st.caption(
        "Baris bertanda **Auto (Monetisasi)** targetnya disinkronkan otomatis dari tab *Simulasi Monetisasi* (ubah asumsi di sana untuk mengganti targetnya)."
    )

    display_cols = [
        "No", "Pilar", "Indikator", "Satuan", "Mode Target", "Target_Bln1", "Target_Bln3",
        "Target_Bln6", "Realisasi", "Capaian (%)", "Status Evaluasi", "Sumber"
    ]
    edited_kpi = st.data_editor(
        df_kpi_calc[display_cols],
        width="stretch",
        hide_index=True,
        height=540,
        alt="Tabel interaktif indikator pencapaian KPI dan input realisasi bulanan",
        disabled=["No", "Pilar", "Indikator", "Satuan", "Mode Target", "Capaian (%)", "Status Evaluasi", "Sumber"],
        column_config={
            "No": st.column_config.NumberColumn("No", width="small"),
            "Mode Target": st.column_config.TextColumn("Mode Target", width="small"),
            "Target_Bln1": st.column_config.NumberColumn("Target Bln 1", format="%.1f"),
            "Target_Bln3": st.column_config.NumberColumn("Target Bln 3", format="%.1f"),
            "Target_Bln6": st.column_config.NumberColumn("Target Bln 6", format="%.1f"),
            "Realisasi": st.column_config.NumberColumn("Realisasi (Input)", format="%.1f"),
            "Capaian (%)": st.column_config.ProgressColumn("Capaian vs Bln 3", min_value=0, max_value=100, format="%.1f%%"),
        },
        key="editor_kpi",
    )

    if st.button("💾 Simpan Realisasi KPI", type="primary"):
        edited_by_no = {
            clean_int(row["No"], -1): row for _, row in edited_kpi.iterrows()
        }
        updated_records = []
        for orig in data["kpi"]:
            rec = orig.copy()
            edited_row = edited_by_no.get(clean_int(orig.get("No"), -1))
            if edited_row is not None:
                rec["Realisasi"] = clean_float(edited_row["Realisasi"], 0.0)
                if rec.get("Link") is None:
                    rec["Target_Bln1"] = clean_float(edited_row["Target_Bln1"], rec.get("Target_Bln1", 0.0))
                    rec["Target_Bln3"] = clean_float(edited_row["Target_Bln3"], rec.get("Target_Bln3", 0.0))
                    rec["Target_Bln6"] = clean_float(edited_row["Target_Bln6"], rec.get("Target_Bln6", 0.0))
            updated_records.append(rec)
        st.session_state.roadmap_data["kpi"] = updated_records
        save_data(st.session_state.roadmap_data)
        st.toast("Data KPI berhasil disimpan!", icon="🎯")
        st.rerun()


# ==============================================================================
# MODUL 5: BANK KONTEN BERBASIS 5 ALUR PBJ
# ==============================================================================
elif menu == "🎬 Bank Konten PBJ":
    render_banner(
        "Bank Konten Editorial — 5 Tahap Alur PBJ Netral",
        "Strategi 1 Riset = 1 Artikel SEO Tuntas + 1 Video YouTube + 3 Klip Pendek (Reels/TikTok/Shorts).",
    )

    df_cont = pd.DataFrame(data["content_bank"])

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Ide Konten", int((df_cont["Status"] == "Ide").sum()))
    m2.metric("Riset / Artikel", int((df_cont["Status"] == "Riset/Artikel").sum()))
    m3.metric("Render Video", int((df_cont["Status"] == "Render Video").sum()))
    m4.metric("Sudah Terbit", int((df_cont["Status"] == "Terbit").sum()))

    fc1, fc2 = st.columns(2)
    tahap_filter = fc1.multiselect(
        "Filter Tahap Alur PBJ", options=sorted(df_cont["Tahap_PBJ"].dropna().astype(str).unique())
    )
    status_filter = fc2.multiselect("Filter Status Produksi", options=["Ide", "Riset/Artikel", "Render Video", "Terbit"])

    mask_c = pd.Series([True] * len(df_cont))
    if tahap_filter:
        mask_c &= df_cont["Tahap_PBJ"].isin(tahap_filter)
    if status_filter:
        mask_c &= df_cont["Status"].isin(status_filter)

    df_cont_view = df_cont[mask_c].copy()
    is_c_filtered = len(df_cont_view) != len(df_cont)

    edited_cont = st.data_editor(
        df_cont_view,
        width="stretch",
        hide_index=True,
        height=500,
        num_rows="fixed" if is_c_filtered else "dynamic",
        alt="Tabel interaktif bank konten editorial berdasarkan 5 tahap alur PBJ",
        column_config={
            "No": st.column_config.NumberColumn("No", width="small"),
            "Tahap_PBJ": st.column_config.SelectboxColumn(
                "Tahap Alur PBJ",
                options=["1. Perencanaan", "2. Persiapan", "3. Pemilihan", "4. Kontrak", "5. Serah Terima & SPSE"],
            ),
            "Judul": st.column_config.TextColumn("Judul Artikel SEO & Video YouTube", width="large"),
            "Hook_3_Klip": st.column_config.TextColumn("3 Ide Hook Klip Pendek (45-60 dtk)", width="large"),
            "Status": st.column_config.SelectboxColumn(
                "Status",
                options=["Ide", "Riset/Artikel", "Render Video", "Terbit"],
                required=True,
            ),
        },
        key="editor_konten",
    )

    if st.button("💾 Simpan Bank Konten", type="primary"):
        cont_defaults = {
            "No": 0,
            "Tahap_PBJ": "1. Perencanaan",
            "Judul": "",
            "Hook_3_Klip": "",
            "Format_Video": "",
            "Lead_Magnet": "",
            "Target_Produk": "",
            "Status": "Ide",
        }
        if is_c_filtered:
            df_full_c = df_cont.copy()
            df_full_c.loc[edited_cont.index] = edited_cont.fillna("")
            st.session_state.roadmap_data["content_bank"] = sanitize_records(
                df_full_c.reset_index(drop=True), cont_defaults
            )
        else:
            st.session_state.roadmap_data["content_bank"] = sanitize_records(
                edited_cont.reset_index(drop=True), cont_defaults
            )
        save_data(st.session_state.roadmap_data)
        st.toast("Bank Konten berhasil disimpan!", icon="🎬")
        st.rerun()


# ==============================================================================
# MODUL 6: SIMULASI MONETISASI & PROFIT
# ==============================================================================
elif menu == "💰 Simulasi Monetisasi":
    render_banner(
        "Simulasi Tangga Nilai (Value Ladder) & Proyeksi Profit 6 Bulan",
        "Ubah harga satuan, volume penjualan bulanan, atau biaya operasional untuk menguji skenario profit secara instan.",
    )

    s1, s2, s3, s4 = st.columns(4)
    s1.metric("Total Omzet 6 Bln", format_rp(fin["total_rev_6m"]))
    s2.metric("Total Biaya 6 Bln", format_rp(fin["total_cost_6m"]))
    s3.metric("Laba Bersih 6 Bln", format_rp(fin["total_profit_6m"]))
    s4.metric("Margin Laba Bersih", f"{fin['margin_6m']:.1f}%")

    tab_input, tab_laporan = st.tabs(["⚙️ Ubah Asumsi Harga, Volume & Biaya", "📈 Laporan & Grafik Proyeksi"])

    with tab_input:
        st.markdown('<div class="section-title">A. Asumsi Harga Satuan & Volume Penjualan (Unit / Pelanggan)</div>', unsafe_allow_html=True)
        df_prod_edit = pd.DataFrame(data["monetization_products"])
        edited_prod = st.data_editor(
            df_prod_edit,
            width="stretch",
            hide_index=True,
            disabled=["Key"],
            alt="Tabel asumsi harga satuan dan volume penjualan bulanan per lini produk",
            column_config={
                "Key": st.column_config.TextColumn("Kode", width="small"),
                "Produk": st.column_config.TextColumn("Lini Produk", width="large"),
                "Harga": st.column_config.NumberColumn("Harga Satuan (Rp)", min_value=0, step=10000, format="Rp %d"),
                "Bln1": st.column_config.NumberColumn("Bln 1", min_value=0, step=1),
                "Bln2": st.column_config.NumberColumn("Bln 2", min_value=0, step=1),
                "Bln3": st.column_config.NumberColumn("Bln 3", min_value=0, step=1),
                "Bln4": st.column_config.NumberColumn("Bln 4", min_value=0, step=1),
                "Bln5": st.column_config.NumberColumn("Bln 5", min_value=0, step=1),
                "Bln6": st.column_config.NumberColumn("Bln 6", min_value=0, step=1),
            },
            key="editor_prod",
        )

        st.markdown('<div class="section-title">B. Estimasi Biaya Operasional Bulanan (Rp)</div>', unsafe_allow_html=True)
        pg_fee = st.slider(
            "Persentase Biaya Payment Gateway & Admin (%)",
            min_value=0.0,
            max_value=10.0,
            value=float(data.get("pg_fee_pct", 3.0)),
            step=0.5,
        )
        df_cost_edit = pd.DataFrame(data["monetization_costs"])
        edited_cost = st.data_editor(
            df_cost_edit,
            width="stretch",
            hide_index=True,
            num_rows="dynamic",
            alt="Tabel estimasi komponen biaya operasional bulanan",
            column_config={
                "Komponen": st.column_config.TextColumn("Komponen Biaya", width="large"),
                "Bln1": st.column_config.NumberColumn("Bln 1 (Rp)", min_value=0, step=25000, format="Rp %d"),
                "Bln2": st.column_config.NumberColumn("Bln 2 (Rp)", min_value=0, step=25000, format="Rp %d"),
                "Bln3": st.column_config.NumberColumn("Bln 3 (Rp)", min_value=0, step=25000, format="Rp %d"),
                "Bln4": st.column_config.NumberColumn("Bln 4 (Rp)", min_value=0, step=25000, format="Rp %d"),
                "Bln5": st.column_config.NumberColumn("Bln 5 (Rp)", min_value=0, step=25000, format="Rp %d"),
                "Bln6": st.column_config.NumberColumn("Bln 6 (Rp)", min_value=0, step=25000, format="Rp %d"),
            },
            key="editor_cost",
        )

        if st.button("💾 Simpan & Hitung Ulang Simulasi", type="primary"):
            prod_defaults = {
                "Key": "",
                "Produk": "",
                "Harga": 0,
                "Bln1": 0,
                "Bln2": 0,
                "Bln3": 0,
                "Bln4": 0,
                "Bln5": 0,
                "Bln6": 0,
            }
            cost_defaults = {
                "Komponen": "Biaya Baru",
                "Bln1": 0,
                "Bln2": 0,
                "Bln3": 0,
                "Bln4": 0,
                "Bln5": 0,
                "Bln6": 0,
            }
            st.session_state.roadmap_data["monetization_products"] = sanitize_records(
                edited_prod.reset_index(drop=True), prod_defaults
            )
            st.session_state.roadmap_data["monetization_costs"] = sanitize_records(
                edited_cost.reset_index(drop=True), cost_defaults
            )
            st.session_state.roadmap_data["pg_fee_pct"] = pg_fee
            save_data(st.session_state.roadmap_data)
            st.toast("Simulasi finansial diperbarui & disinkronkan ke KPI!", icon="💰")
            st.rerun()

    with tab_laporan:
        st.markdown('<div class="section-title">Rincian Omzet per Produk (Rupiah)</div>', unsafe_allow_html=True)
        if not fin["df_rev"].empty:
            df_rev_disp = fin["df_rev"].drop(columns=["Key"], errors="ignore").copy()
            st.dataframe(
                df_rev_disp,
                width="stretch",
                hide_index=True,
                alt="Rincian proyeksi omzet bulanan dan kontribusi 6 bulan per produk",
                column_config={
                    col: st.column_config.NumberColumn(col, format="Rp %,.0f")
                    for col in ["Bln 1", "Bln 2", "Bln 3", "Bln 4", "Bln 5", "Bln 6", "Total 6 Bln"]
                }
                | {"Kontribusi (%)": st.column_config.NumberColumn("Kontribusi (%)", format="%.1f%%")},
            )

        st.markdown('<div class="section-title">Ringkasan Arus Kas & Laba Bersih Bulanan</div>', unsafe_allow_html=True)
        st.dataframe(
            fin["df_summary"],
            width="stretch",
            hide_index=True,
            alt="Ringkasan omzet bruto, biaya operasional, biaya payment gateway, dan laba bersih bulanan",
            column_config={
                col: st.column_config.NumberColumn(col, format="Rp %,.0f")
                for col in ["Omzet Bruto", "Biaya Tetap & Ops", "Biaya Payment Gateway", "Total Biaya", "Laba Bersih"]
            }
            | {"Margin (%)": st.column_config.NumberColumn("Margin (%)", format="%.1f%%")},
        )


# ==============================================================================
# MODUL 7: KEPATUHAN ETIK ASN & TECH STACK
# ==============================================================================
elif menu == "🛡️ Kepatuhan & Tech Stack":
    render_banner(
        "Panduan Kepatuhan Etik ASN (BP2JK) & Pemetaan Tech Stack AI",
        "Batasan operasional wajib agar karier aman dari benturan kepentingan, serta strategi efisien penggunaan model AI.",
    )

    tab_etik, tab_tech = st.tabs(["🛡️ Audit Mandiri Kepatuhan Etik ASN", "💻 Pemetaan Tech Stack & Model AI"])

    with tab_etik:
        st.info(
            "Pastikan seluruh 5 pilar kepatuhan di bawah ini selalu berstatus **Patuh** sebelum memublikasikan produk digital atau membuka kelas berbayar."
        )
        df_comp = pd.DataFrame(data["compliance"])
        edited_comp = st.data_editor(
            df_comp,
            width="stretch",
            hide_index=True,
            disabled=["Aspek", "Wajib", "Dilarang", "Risiko"],
            alt="Tabel audit mandiri 5 pilar kepatuhan etik ASN Sobat Pengadaan",
            column_config={
                "Patuh": st.column_config.CheckboxColumn("Status Patuh", default=True),
                "Wajib": st.column_config.TextColumn("Yang WAJIB Dilakukan (Do's)", width="large"),
                "Dilarang": st.column_config.TextColumn("Yang DILARANG Dilakukan (Don'ts)", width="large"),
            },
            key="editor_comp",
        )
        if st.button("💾 Simpan Status Audit Etik", type="primary"):
            st.session_state.roadmap_data["compliance"] = edited_comp.to_dict(orient="records")
            save_data(st.session_state.roadmap_data)
            st.toast("Status audit kepatuhan etik tersimpan!", icon="🛡️")
            st.rerun()

    with tab_tech:
        df_tech = pd.DataFrame(data["tech_stack"])
        st.dataframe(
            df_tech,
            width="stretch",
            hide_index=True,
            alt="Pemetaan area kerja, alat, dan model AI yang digunakan Sobat Pengadaan",
            column_config={
                "Area": st.column_config.TextColumn("Area Kerja", width="medium"),
                "Alat_Model": st.column_config.TextColumn("Alat / Model Optimal", width="medium"),
                "Peran": st.column_config.TextColumn("Peran Spesifik di Sobat Pengadaan", width="large"),
                "Prioritas": st.column_config.TextColumn("Kapan Dipakai", width="small"),
            },
        )
