# Planview Portfolios — Bulk Request Uploader (v1.1.0)

Alat otomasi berbasis Python dan **Playwright** untuk membuat *General Request* beserta pengisian *IT Request Detail Attributes* secara massal (bulk) di **Planview Portfolios** (`pmtoolsdev.pertamina.com`) menggunakan file Microsoft Excel sebagai sumber data.

## Fitur & Mekanisme Kerja
* **Automasi Browser Asli:** Menggunakan Chromium via Playwright untuk menangani sesi login manual, `xsrfToken`, dan event JavaScript ASP.NET Planview (`PVCfg_MarkChange`) secara alami.
* **Validasi Pre-Flight & Alias Kode:** Memeriksa keabsahan data Excel sebelum membuka browser agar tidak tercipta *Request* kosong, serta otomatis menoleransi variasi kode (mis. `WBS25$MEDIUM` $\rightarrow$ `WBS25$MED`) maupun teks label (`High`, `Medium`, `Low`).
* **Kalkulasi Skor & Verifikasi Simpan Otomatis:** Memicu event `change` dan `blur` pada seluruh dropdown penilaian (*Priority*, *Urgency*, *Value Creation*, *Ease of Implementation*) sehingga *Request Score* dan *Request Rating* terhitung otomatis dan diverifikasi tersimpan setelah tombol `Save` ditekan.
* **Dukungan Kontrol DataPicker:** Mengisi komponen pencarian Planview (`IT PMO`, `Request Reviewer`, `Business Functions`) melalui kotak input UI (`_selectBox`).
* **Ketahanan Batch & Diagnostik:** Menyimpan hasil ke `hasil_bulk_upload_request.xlsx` secara inkremental per baris, me-refresh tab tiap 50 baris untuk menjaga stabilitas memori, mendeteksi *session expired*, serta menyimpan *screenshot* error di folder terstruktur `logs/<timestamp>/`.

## Prasyarat Sistem
* **Python 3.10+**
* Koneksi jaringan/VPN internal yang dapat mengakses `https://pmtoolsdev.pertamina.com`
* Akun pengguna Planview dengan hak akses pembuatan *General Request*

## Instalasi
1. Clone repository ini ke direktori lokal Anda.
2. *(Opsional)* Buat dan aktifkan *virtual environment*:
   - `python -m venv .venv`
   - `.venv\Scripts\Activate.ps1`
3. Install library Python yang dibutuhkan:
   - `pip install -r requirements.txt`
4. Install browser Chromium untuk Playwright:
   - `python -m playwright install chromium`

## Struktur Repository
- `bulk_upload_playwright.py` — Script utama otomasi bulk upload
- `data_request_bulk.xlsx` — File Excel input berisi daftar Request yang akan dibuat
- `hasil_bulk_upload_request.xlsx` — File Excel output berisi status, durasi, & Request ID hasil upload
- `logs/<timestamp>/` — Folder otomatis berisi screenshot error (`error_row_<n>.png`) jika terjadi kegagalan
- `requirements.txt` — Daftar dependency Python
- `CHANGELOG.md` — Catatan perubahan dan riwayat versi
- `README.md` — Dokumentasi penggunaan

## Format Kolom Excel (`data_request_bulk.xlsx`)
Script membaca sheet bernama **`Data_Request`** (atau sheet pertama apabila file hanya memiliki satu sheet). Jangan mengubah nama header pada baris pertama.

| Nama Kolom | Status | Keterangan | Contoh Isian |
| :--- | :--- | :--- | :--- |
| `Request_Title` | **Wajib** | Judul Request (diisi pada form awal & Detail Attributes) | `Enhancement Portal Vendor` |
| `Request_Type_Code` | **Wajib** | Kode tipe Request pada dropdown awal | `2419` *(IT Project)* |
| `Description` | Opsional | Deskripsi singkat Request | `Penambahan fitur export laporan` |
| `External_Request_ID` | Opsional | Nomor referensi tiket dari sistem eksternal *(teks bebas)* | `EXT-2026-101` |
| `IT_PMO` | Opsional | User ID / nama IT PMO *(DataPicker)* | `wdjayanti` |
| `Request_Reviewer` | Opsional | User ID / nama Request Reviewer *(DataPicker)* | `wdjayanti` |
| `Business_Function_Code` | Opsional | Nama / kode Business Function *(DataPicker)* | *(kosongkan jika tidak diisi)* |
| `PIC_Manager` | Opsional | Nama PIC Manager | `Budi Santoso` |
| `PIC_Staff` | Opsional | Nama PIC Staff | `Andi Wijaya` |
| `Priority_Code` | Opsional | Nilai atau label dropdown *Priority* | `High` atau `WBS25$HIGH` |
| `Urgency_Code` | Opsional | Nilai atau label dropdown *Urgency* | `Medium` atau `2477` |
| `Value_Creation_Code` | Opsional | Nilai atau label dropdown *Value Creation* | `Low` atau `2481` |
| `Ease_Implementation_Code` | Opsional | Nilai atau label dropdown *Ease of Implementation* | `High` atau `2482` |
| `Size_Code` | Opsional | Nilai atau label dropdown *Size* | *(kosongkan jika tidak dipilih)* |
| `Estimated_Users` | Opsional | Estimasi jumlah pengguna *(angka)* | `150` |
| `Pain_Impact` | Opsional | Penjelasan *Pain / Impact* | `Proses manual memakan waktu` |
| `Business_Process` | Opsional | Proses bisnis terkait | `Finance & Accounting` |
| `Notes` | Opsional | Catatan tambahan | `Batch upload Q4 2026` |

## Cara Penggunaan
1. **Siapkan Data Input:** Isi data pada sheet `Data_Request` di `data_request_bulk.xlsx`, lalu tutup file Excel-nya.
2. **Jalankan Script:** `python bulk_upload_playwright.py`
3. **Login Manual:** Masukkan kredensial Planview pada jendela browser Chromium yang terbuka (`.../planview/login/body.aspx?manual=y`) dan klik **Sign In**.
4. **Mulai Bulk Upload:** Setelah masuk ke halaman utama Planview, kembali ke terminal dan tekan **ENTER**.
5. **Cek Hasil:** Buka `hasil_bulk_upload_request.xlsx` untuk melihat `Request_ID`, `Detail_URL`, `Duration_Sec`, dan `Status` tiap baris.

## Riwayat Perubahan
Lihat detail lengkap setiap rilis versi pada file [CHANGELOG.md](CHANGELOG.md).
