# Changelog

## [1.5.3] - 2026-12-03
### Added
- Otomatisasi penuh pemilihan `DataPickerPlus` (`IT_PMO`, `Request_Reviewer`, dan `Business_Function_Code`) melalui jendela popup resmi `DataPicker.aspx`.
- Strategi pemilihan cepat 3 lapis: pengecekan instan pada tab **Bookmarks** (`ChangeTab(2)`), lompatan abjad menggunakan fungsi resmi Planview `SetStartText()` disertai auto-pagination (`Next >`) di tab **Directory** (`ChangeTab(0)`), serta fitur **auto-bookmark** untuk mempercepat baris-baris berikutnya.
- Opsi konfigurasi `DEV_FALLBACK_PMO` untuk mendukung pengujian data PROD pada environment DEV.

### Fixed
- Mengatasi kegagalan pengikatan hidden input (`#PVCfg_LR_2680` & `#PVCfg_LR_2679`) yang sebelumnya menggunakan pencarian inline dengan menggantinya ke dialog resmi `DataPicker.aspx` + konfirmasi `#OK`.
- Memperbaiki *false-negative* pada `verify_saved_attributes()` pasca-`Save` ketika Planview menutup layar edit (`back=close`) atau beralih ke tampilan *Read-Only Request View*.

Seluruh perubahan penting pada project **Planview Portfolios — Bulk Request Uploader** didokumentasikan pada file ini mengikuti standar [Semantic Versioning](https://semver.org/).

---

## [1.1.0] - 2026-12-03
### Fixed & Improved
1. **Optimalisasi Page Load (`networkidle` $\rightarrow$ `load`):**
   - **Alasan:** Halaman *Legacy Configured Screen* Planview menjalankan skrip *background polling* dan kontrol *DataPicker* yang mempertahankan koneksi jaringan tetap terbuka sehingga memicu *false timeout* 30 detik meskipun halaman sebenarnya sudah selesai dimuat.
   - **Fungsi:** Mengganti strategi tunggu ke `wait_until="load"` yang dikombinasikan dengan `wait_for_selector(...)` eksplisit untuk menghilangkan kegagalan *timeout* palsu dan mempercepat waktu eksekusi per baris.
2. **Pemicu Event JavaScript (`onchange` & `blur`) & Tombol `Save` Utama:**
   - **Alasan:** Pengisian dropdown terprogram tanpa memicu event `change` dan klik pada tombol `Save` yang tidak akurat menyebabkan atribut (*Priority*, *Urgency*, *Value Creation*, *Ease of Implementation*) serta perhitungan otomatis *Request Score* & *Request Rating* tidak tersimpan ke database.
   - **Fungsi:** Memicu `dispatch_event("change")` dan `dispatch_event("blur")` agar fungsi internal `PVCfg_MarkChange` Planview berjalan, sekaligus mengarahkan klik secara presisi ke tombol `Save` utama form.
3. **Verifikasi Pasca-Simpan (`verify_saved_attributes`):**
   - **Alasan:** Mencegah status `SUCCESS` palsu apabila server menolak atau me-reset isian form setelah *postback*.
   - **Fungsi:** Memeriksa ulang nilai field utama di layar setelah `Save` selesai dieksekusi.
4. **Validasi Pre-Flight Excel & Kamus Alias (`VALUE_ALIASES`):**
   - **Alasan:** Kesalahan penulisan kode dropdown pada Excel (misalnya `WBS25$MEDIUM` yang seharusnya `WBS25$MED`) baru terdeteksi di Step 2 setelah Request kosong terlanjur dibuat di Step 1.
   - **Fungsi:** Memvalidasi isi Excel sebelum browser dibuka serta memetakan alias umum secara otomatis ke kode resmi Planview.

---

## [1.0.0] - 2026-12-03
### Added
- Rilis awal skrip otomasi pembuatan *General Request* dan pengisian *IT Request Detail Attributes* secara massal menggunakan Python dan Playwright Chromium.
- Dukungan pemetaan dropdown fleksibel berdasarkan kode internal maupun teks label UI.
- Dukungan pengisian komponen *DataPicker* Planview (`IT PMO`, `Request Reviewer`, `Business Functions`) melalui `_selectBox`.
- Penyimpanan progres secara inkremental per baris ke `hasil_bulk_upload_request.xlsx` disertai metrik durasi (`Duration_Sec`).
- Manajemen memori browser (*page recycle* tiap 50 baris), deteksi otomatis *session expired*, serta penyimpanan tangkapan layar error per sesi di folder `logs/<timestamp>/`.

---

## [1.2.0] - 2026-12-03
### Fixed & Improved
1. **Perbaikan Pengikatan Kontrol DataPicker (IT PMO & Request Reviewer):**
   - **Alasan:** Pengetikan instan (ill) pada kotak _selectBox tidak selalu memicu popup pencarian user Planview sehingga nilai tersembunyi (PVCfg_LR_2680 & PVCfg_LR_2679) kosong saat disimpan.
   - **Fungsi:** Menggunakan pengetikan bertahap (press_sequentially), pencocokan dinamis item hasil pencarian di DOM, serta verifikasi pasca-simpan agar data *IT PMO* dan *Request Reviewer* dipastikan tersimpan.
2. **Eksekusi Langsung Handler el.onchange() Planview:**
   - **Alasan:** Kalkulasi otomatis *Request Score* dan *Request Rating* membutuhkan pemanggilan handler onchange bawaan Planview (eval() & PVCfg_MarkChange) secara eksplisit.
   - **Fungsi:** Memanggil el.onchange() langsung setelah opsi dropdown dipilih sehingga *Request Score* dan *Request Rating* otomatis terhitung saat form disimpan.
