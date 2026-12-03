from datetime import datetime
from pathlib import Path
import time
import pandas as pd
from playwright.sync_api import sync_playwright

__version__ = "1.2.0"

BASE_URL = "https://pmtoolsdev.pertamina.com/planview"
LOGIN_URL = f"{BASE_URL}/login/body.aspx?manual=y"
ADD_REQUEST_URL = f"{BASE_URL}/GeneralRequest/EditGeneralRequest.aspx?action=ADD&back=close&popup=1"

EXCEL_INPUT = "data_request_bulk.xlsx"
EXCEL_OUTPUT = "hasil_bulk_upload_request.xlsx"
RECYCLE_PAGE_EVERY = 50  # Buka tab baru tiap 50 baris untuk mencegah memory leak browser

# Kamus alias untuk menoleransi variasi penulisan kode internal Planview
VALUE_ALIASES = {
    "wbs25$medium": "WBS25$MED",
}

# Daftar nilai/kode valid yang diketahui untuk validasi pre-flight sebelum membuka browser
KNOWN_VALID_OPTIONS = {
    "Priority_Code": {"wbs25$high", "wbs25$med", "wbs25$low", "high", "medium", "low"},
}


def load_excel_data(filepath: str) -> pd.DataFrame:
    """Membaca sheet 'Data_Request' jika ada, atau sheet pertama jika hanya 1 sheet."""
    if not Path(filepath).exists():
        raise FileNotFoundError(f"File '{filepath}' tidak ditemukan di folder ini.")

    excel_file = pd.ExcelFile(filepath)
    target_sheet = "Data_Request" if "Data_Request" in excel_file.sheet_names else excel_file.sheet_names[0]
    df = pd.read_excel(excel_file, sheet_name=target_sheet, dtype=str).fillna("")
    df = df[df["Request_Title"].str.strip() != ""].reset_index(drop=True)
    return df


def validate_excel_preflight(df: pd.DataFrame):
    """Validasi awal isi Excel sebelum menyentuh Planview agar tidak tercipta Request kosong."""
    errors = []
    for idx, row in df.iterrows():
        row_num = idx + 1
        for col, valid_set in KNOWN_VALID_OPTIONS.items():
            if col not in df.columns:
                continue
            raw_val = row[col].strip()
            if not raw_val:
                continue
            normalized = VALUE_ALIASES.get(raw_val.lower(), raw_val).lower()
            if normalized not in valid_set:
                errors.append(f"Baris {row_num} ({col}): nilai '{raw_val}' tidak valid.")

    if errors:
        detail = "\n  - ".join(errors)
        raise ValueError(f"Validasi Pre-Flight Excel gagal sebelum upload dimulai:\n  - {detail}")


def save_results_incremental(results: list, filepath: str):
    """Menyimpan progres hasil upload ke Excel setiap selesai 1 baris."""
    try:
        pd.DataFrame(results).to_excel(filepath, index=False)
    except PermissionError:
        backup_name = f"hasil_bulk_backup_{datetime.now().strftime('%H%M%S')}.xlsx"
        pd.DataFrame(results).to_excel(backup_name, index=False)
        print(f"   [PERINGATAN] '{filepath}' sedang dibuka. Progres disimpan ke '{backup_name}'.")


def ensure_active_session(page):
    """Mendeteksi jika sesi login habis / terlempar ke halaman login, lalu pause untuk login ulang."""
    current = page.url.lower()
    if "login/" in current or "hastimedout.aspx" in current:
        print("\n   [PERINGATAN] Sesi Planview terdeteksi habis (Session Expired)!")
        if "login/body.aspx" not in current:
            page.goto(LOGIN_URL, wait_until="load")
        input("   >>> Silakan login ulang di browser Chromium, lalu tekan ENTER di terminal untuk melanjutkan... ")


def check_planview_validation_error(page):
    """Mengecek apakah muncul pesan error validasi di halaman Planview setelah klik Save."""
    error_text = page.evaluate(
        """() => {
            const selectors = ['.pvError', '.errorMsg', '.validation-summary-errors', '#lblError', 'span[id*="Error"]'];
            for (const sel of selectors) {
                const el = document.querySelector(sel);
                if (el && el.offsetParent !== null && el.innerText.trim().length > 0) {
                    return el.innerText.trim();
                }
            }
            return null;
        }"""
    )
    if error_text:
        raise ValueError(f"Validasi Planview menolak penyimpanan: {error_text}")


def set_datapicker_field(page, hidden_name: str, value: str):
    """Mengisi kontrol DataPicker Planview lewat _selectBox, menunggu hasil pencarian, dan mengklik item."""
    value = value.strip()
    if not value:
        return

    select_box = page.locator(f"#{hidden_name}_selectBox")
    if select_box.count() == 0 or not select_box.is_visible():
        return

    # Bersihkan & ketik bertahap agar event onkeyup/oninput Planview DataPicker terpanggil alami
    select_box.click()
    select_box.fill("")
    select_box.press_sequentially(value, delay=35)
    page.wait_for_timeout(1200)

    # Cari item hasil pencarian yang muncul di layar yang mengandung nama target (case-insensitive)
    clicked = page.evaluate(
        """({ targetText, boxId }) => {
            const q = targetText.toLowerCase();
            // Cari kandidat item hasil autocomplete/DataPicker yang terlihat di layar
            const candidates = Array.from(document.querySelectorAll(
                '.ui-autocomplete li, .pvDataPickerMenu li, .pvDataPickerMenu tr, ' +
                '[id*="DataPicker"] tr, [id*="autoComplete"] div, [id*="AutoComplete"] div, ' +
                'div[style*="z-index"] tr, div[style*="z-index"] li, div[style*="z-index"] a'
            ));

            for (const el of candidates) {
                if (el.id === boxId || el.contains(document.getElementById(boxId))) continue;
                if (el.offsetParent === null) continue;
                const txt = (el.innerText || '').trim().toLowerCase();
                if (txt.includes(q) && txt.length < 200) {
                    el.click();
                    return true;
                }
            }
            return false;
        }""",
        {"targetText": value, "boxId": f"{hidden_name}_selectBox"},
    )

    if not clicked:
        # Fallback: tekan panah bawah + Enter untuk memilih sugesti pertama pada autocomplete standar
        select_box.press("ArrowDown")
        page.wait_for_timeout(200)
        select_box.press("Enter")
        page.wait_for_timeout(300)
        select_box.press("Tab")

    page.wait_for_timeout(500)


def safe_fill(page, selector: str, value: str):
    """Mengisi input/textarea hanya jika nilai di Excel tidak kosong dan elemen tersedia."""
    value = value.strip()
    if not value:
        return
    loc = page.locator(selector).first
    if loc.count() > 0 and loc.is_visible():
        loc.fill(value)
        loc.evaluate(
            """el => {
                if (typeof el.onchange === 'function') el.onchange();
                if (typeof el.onblur === 'function') el.onblur();
            }"""
        )


def safe_select(page, selector: str, value: str):
    """Memilih opsi dropdown + memanggil el.onchange() asli Planview agar Request Score terhitung."""
    value = value.strip()
    if not value:
        return
    value = VALUE_ALIASES.get(value.lower(), value)

    loc = page.locator(selector).first
    if loc.count() == 0 or not loc.is_visible():
        return

    matched_value = loc.evaluate(
        """(selectEl, target) => {
            const t = target.toLowerCase();
            for (const opt of selectEl.options) {
                if (opt.value.toLowerCase() === t || opt.text.trim().toLowerCase() === t) {
                    return opt.value;
                }
            }
            return null;
        }""",
        value,
    )

    if matched_value is not None:
        loc.select_option(value=matched_value)
        # Eksekusi fungsi onchange bawaan Planview (eval() & PVCfg_MarkChange) secara eksplisit
        loc.evaluate(
            """el => {
                el.dispatchEvent(new Event('change', { bubbles: true }));
                if (typeof el.onchange === 'function') {
                    el.onchange();
                }
                el.dispatchEvent(new Event('blur', { bubbles: true }));
            }"""
        )
        page.wait_for_timeout(350)
    else:
        available = loc.evaluate("el => Array.from(el.options).map(o => `${o.text.trim()} (${o.value})`)")
        raise ValueError(f"Opsi '{value}' tidak ada di {selector}. Pilihan tersedia: {available}")


def click_planview_save(page):
    """Mencari dan mengklik tombol Save asli pada LegacyConfiguredScreen Planview."""
    save_selectors = [
        "input[title='Save']",
        "img[title='Save']",
        "a[title='Save']",
        "button[title='Save']",
        "input[value='Save']",
        "button:has-text('Save')",
        "#btnSave",
        "[id*='Save'][onclick]",
        "a[onclick*='Save']",
        "input[onclick*='Save']",
    ]

    for sel in save_selectors:
        loc = page.locator(sel).first
        if loc.count() > 0 and loc.is_visible():
            loc.click()
            page.wait_for_load_state("load")
            page.wait_for_timeout(1200)
            return

    saved_via_js = page.evaluate(
        """() => {
            if (typeof PVCfg_Save === 'function') { PVCfg_Save(); return true; }
            if (typeof Save === 'function') { Save(); return true; }
            return false;
        }"""
    )
    if saved_via_js:
        page.wait_for_load_state("load")
        page.wait_for_timeout(1200)
    else:
        raise RuntimeError("Tombol Save utama pada halaman Detail Attributes tidak ditemukan.")


def verify_saved_attributes(page, row: pd.Series):
    """Memastikan dropdown utama & DataPicker (IT PMO / Reviewer) benar-benar tersimpan setelah Save."""
    dropdown_checks = [
        ("Priority_Code", "select[name='PVCfg_S_Wbs25']"),
        ("Urgency_Code", "select[name='PVCfg_S_WR31']"),
        ("Value_Creation_Code", "select[name='PVCfg_S_WR32']"),
        ("Ease_Implementation_Code", "select[name='PVCfg_S_WR33']"),
    ]
    for col, sel in dropdown_checks:
        expected = row.get(col, "").strip()
        if not expected:
            continue
        loc = page.locator(sel).first
        if loc.count() > 0 and loc.is_visible():
            current_val = loc.input_value().strip()
            if not current_val:
                raise RuntimeError(
                    f"Data tidak tersimpan setelah Save! Field '{col}' ({sel}) kembali kosong."
                )

    datapicker_checks = [
        ("IT_PMO", "PVCfg_LR_2680"),
        ("Request_Reviewer", "PVCfg_LR_2679"),
    ]
    for col, hidden_name in datapicker_checks:
        expected = row.get(col, "").strip()
        if not expected:
            continue
        hidden_input = page.locator(f"input[name='{hidden_name}']").first
        select_box = page.locator(f"#{hidden_name}_selectBox").first
        hidden_val = hidden_input.input_value().strip() if hidden_input.count() > 0 else ""
        box_val = select_box.input_value().strip() if select_box.count() > 0 else ""
        if not hidden_val and not box_val:
            raise RuntimeError(
                f"DataPicker '{col}' ({hidden_name}) tidak tersimpan setelah Save! Nilai '{expected}' gagal terpilih dari pencarian."
            )


def run_bulk_playwright():
    print(f"Planview Portfolios — Bulk Request Uploader v{__version__}")
    df = load_excel_data(EXCEL_INPUT)
    validate_excel_preflight(df)

    total_rows = len(df)
    print(f"Total {total_rows} baris valid ditemukan di '{EXCEL_INPUT}' (Pre-Flight Check: OK).")
    results = []

    run_timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    error_dir = Path("logs") / run_timestamp
    batch_start_time = time.perf_counter()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=100)
        context = browser.new_context()
        page = context.new_page()

        print("Membuka halaman login manual Planview...")
        page.goto(LOGIN_URL, wait_until="load")

        input("\n>>> Silakan login di browser Chromium, lalu setelah masuk ke halaman utama Planview tekan ENTER di terminal ini... ")

        for idx, row in df.iterrows():
            if idx > 0 and idx % RECYCLE_PAGE_EVERY == 0:
                print(f"\n   [INFO] Me-refresh tab browser pada baris ke-{idx + 1} untuk menjaga performa memori...")
                page.close()
                page = context.new_page()

            req_title = row["Request_Title"].strip()
            row_start_time = time.perf_counter()
            print(f"\n[{idx + 1}/{total_rows}] Memproses: {req_title} ...")

            try:
                # --------------------------------------------------
                # STEP 1: Halaman Create General Request
                # --------------------------------------------------
                page.goto(ADD_REQUEST_URL, wait_until="load")
                ensure_active_session(page)

                if "EditGeneralRequest.aspx" not in page.url:
                    page.goto(ADD_REQUEST_URL, wait_until="load")

                page.wait_for_selector("input[name='name']", timeout=15000)
                auto_req_id = page.locator("input[name='id']").input_value()
                page.locator("input[name='name']").fill(req_title)
                safe_fill(page, "textarea[name='desc']", row.get("Description", ""))

                req_type = row.get("Request_Type_Code", "2419").strip() or "2419"
                safe_select(page, "select[name='type']", req_type)
                page.wait_for_timeout(600)

                page.locator("#btnContinue").click()
                page.wait_for_load_state("load")

                # --------------------------------------------------
                # STEP 2: Halaman IT Request Detail Attributes
                # --------------------------------------------------
                page.wait_for_selector("input[name='PVCfg_F_pert_req_title']", timeout=15000)
                current_url = page.url

                safe_fill(page, "input[name='PVCfg_F_pert_req_title']", req_title)
                safe_fill(page, "input[name='PVCfg_F_pert_ext_reqid']", row.get("External_Request_ID", ""))

                # Field DataPicker (IT PMO, Request Reviewer, Business Functions)
                set_datapicker_field(page, "PVCfg_LR_2680", row.get("IT_PMO", ""))
                set_datapicker_field(page, "PVCfg_LR_2679", row.get("Request_Reviewer", ""))
                set_datapicker_field(page, "PVCfg_S_WR34", row.get("Business_Function_Code", ""))

                # Field Teks & Dropdown Standar
                safe_fill(page, "input[name='PVCfg_F_pert_pic_mgr']", row.get("PIC_Manager", ""))
                safe_fill(page, "input[name='PVCfg_F_pert_pic_staff']", row.get("PIC_Staff", ""))

                safe_select(page, "select[name='PVCfg_S_Wbs25']", row.get("Priority_Code", ""))
                safe_select(page, "select[name='PVCfg_S_WR31']", row.get("Urgency_Code", ""))
                safe_select(page, "select[name='PVCfg_S_WR32']", row.get("Value_Creation_Code", ""))
                safe_select(page, "select[name='PVCfg_S_WR33']", row.get("Ease_Implementation_Code", ""))
                safe_select(page, "select[name='PVCfg_S_WR30']", row.get("Size_Code", ""))

                safe_fill(page, "input[name='PVCfg_F_pert_estimated_users']", row.get("Estimated_Users", ""))
                safe_fill(page, "textarea[name='PVCfg_F_pert_pain_impact_exp']", row.get("Pain_Impact", ""))
                safe_fill(page, "textarea[name='PVCfg_F_pert_bus_proc_rltd']", row.get("Business_Process", ""))
                safe_fill(page, "textarea[name='PVCfg_F_req_notes']", row.get("Notes", ""))

                # Simpan Form Detail Attributes & Verifikasi Data Tersimpan
                click_planview_save(page)
                check_planview_validation_error(page)
                verify_saved_attributes(page, row)

                duration_sec = round(time.perf_counter() - row_start_time, 2)
                print(f"   -> SUKSES ({duration_sec}s) | Request ID: {auto_req_id} | URL: {current_url}")
                results.append({
                    "Row": idx + 1,
                    "Request_Title": req_title,
                    "Request_ID": auto_req_id,
                    "Detail_URL": current_url,
                    "Duration_Sec": duration_sec,
                    "Status": "SUCCESS",
                })

            except Exception as err:
                duration_sec = round(time.perf_counter() - row_start_time, 2)
                error_dir.mkdir(parents=True, exist_ok=True)
                err_img = error_dir / f"error_row_{idx + 1}.png"
                page.screenshot(path=str(err_img))
                print(f"   -> GAGAL ({duration_sec}s): {err} (Screenshot: {err_img})")
                results.append({
                    "Row": idx + 1,
                    "Request_Title": req_title,
                    "Request_ID": "",
                    "Detail_URL": page.url,
                    "Duration_Sec": duration_sec,
                    "Status": f"FAILED: {err}",
                })

            save_results_incremental(results, EXCEL_OUTPUT)

        browser.close()

    # Ringkasan Benchmark & Statistik Test
    total_duration = round(time.perf_counter() - batch_start_time, 2)
    success_count = sum(1 for r in results if r["Status"] == "SUCCESS")
    failed_count = total_rows - success_count
    avg_sec = round(total_duration / total_rows, 2) if total_rows > 0 else 0
    est_per_hour = int(3600 / avg_sec) if avg_sec > 0 else 0

    print("\n" + "=" * 60)
    print("RINGKASAN BULK UPLOAD & BENCHMARK")
    print(f"Total Diproses : {total_rows} baris (Sukses: {success_count} | Gagal: {failed_count})")
    print(f"Total Waktu    : {total_duration} detik")
    print(f"Rata-rata/Baris: {avg_sec} detik (~{est_per_hour} request/jam)")
    print(f"Laporan Hasil  : '{EXCEL_OUTPUT}'")
    print("=" * 60)


if __name__ == "__main__":
    run_bulk_playwright()