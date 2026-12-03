# 06 · Arsitektur Google Apps Script — Otomasi Data Telematika Multi-Bulan

Cocok banget untuk kasus Anda (**banyak file `.xlsx` per bulan** seperti `2025-12.xlsx`, `2026-01.xlsx`, `2026-02.xlsx`, dst.) dan **100% berjalan di cloud Google** sehingga **laptop tidak panas sama sekali**.

---

## 1. Alur Kerja Otomatis (End-to-End Pipeline)
1. **Google Drive Folder (`01_Raw_Telematics_Monthly`):**
   - Anda cukup upload file Excel bulanan (`2026-01.xlsx`, `2026-02.xlsx`, dst.) ke folder ini.
2. **Google Apps Script (`Code.gs` di Google Sheets Master):**
   - Membaca semua file `.xlsx` di folder Drive tersebut (melewati file yang sudah pernah diproses).
   - Mengonversi `.xlsx` sementara ke Google Sheets via **Drive API**, lalu otomatis menghapus file konversi sementara setelah selesai.
   - Membaca sheet `Posisi Aktual`, `jarak tempuh`, `Trip Monitoring`, `Parkir 1 Jam` s.d. `Parkir diatas 5 Jam`, dan `Unit latest data`.
   - Membersihkan anomali (`Driver == "-----"`, `Odometer == 0`, `\n` di lokasi, GPS usang) & menormalkan durasi `"X days, HH:MM:SS"` → jam desimal.
   - Melakukan **anonimisasi konsisten** (`UNIT-01..N` dan `DRV-01..N` disimpan di tab `Mapping_Anonim_Private` yang disembunyikan/diprotect).
   - Menambahkan kolom **`Periode`** (diambil dari nama file, mis. `2026-01`) dan menggabungkan ke 4 tab utama:
     - `Master_Monthly_KPI` (rekap KPI per bulan untuk tren MoM / *Month-over-Month*)
     - `Master_Units` (posisi, mileage, status, dan flag anomali per unit per bulan)
     - `Master_Dwell_Time` (rekap 5 bucket parkir per bulan)
     - `Data_Quality_Audit_Log` (daftar anomali per bulan untuk tim lapangan)
3. **Visualisasi & Pelaporan:**
   - **Looker Studio (Gratis):** Hubungkan langsung ke `Master_Monthly_KPI`, `Master_Units`, dan `Master_Dwell_Time` → dapat link dashboard live interaktif dengan filter **Bulan/Periode** & **Koridor** untuk ditaruh di portofolio!
   - **Auto-Report Email/PDF (Opsional):** Trigger bulanan Apps Script mengirim ringkasan KPI ke email dalam format PDF.

---

## 2. Cara Setup Cepat di Google Sheets (5 Menit)
1. Buka Google Drive → buat folder bernama `Raw_Telematics_Monthly`, lalu salin **Folder ID**-nya (bagian akhir URL folder).
2. Buat **Google Sheet baru** bernama `TransJakarta_Ops_Fleet_Master`.
3. Klik menu **`Extensions` → `Apps Script`**.
4. Di panel kiri Apps Script, klik **`Services (+)`** → pilih **`Drive API`** → klik **`Add`** (wajib agar bisa konversi `.xlsx` ke Google Sheets otomatis).
5. Salin seluruh isi file `06_APPS_SCRIPT_CODE_GS.txt` ke editor `Code.gs`, ganti `RAW_FOLDER_ID` dengan Folder ID Anda, lalu klik **Save**.
6. Refresh Google Sheet Anda → akan muncul menu baru **`Fleet Ops BI`** → klik **`1. Jalankan ETL Semua File Baru`**.

---

## 3. Prompt OpenBot untuk Mengembangkan Apps Script Ini
Jika ingin menyuruh `opencode` atau `gemini` CLI menambahkan fitur lanjutan ke `Code.gs`:

```text
Saya menggunakan Google Apps Script (V8) dengan struktur Code.gs di
docs/openbot-transjakarta-kit/06_APPS_SCRIPT_CODE_GS.txt untuk mengolah banyak
file .xlsx bulanan dari Google Drive.
Tambahkan fitur:
1. Sheet `Master_Top_Routes` yang menghitung frekuensi rute (`Trip Dari -> Trip Tujuan`)
   per bulan dari sheet `Trip Monitoring`.
2. Fungsi `kirimLaporanPdfBulanan()` yang mengekspor tab `Master_Monthly_KPI`
   menjadi PDF dan mengirimkannya via `MailApp.sendEmail()`.
Pastikan tetap menjaga anonimisasi UNIT-XX/DRV-XX dan efisiensi kuota eksekusi
Apps Script (maks 6 menit per run).
```
