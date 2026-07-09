import os
import time
import logging
import subprocess  # <--- Ditambahkan untuk menyembunyikan CMD
import re          # <--- Ditambahkan untuk regex validator METAR
from datetime import datetime, timezone
from PySide6.QtCore import QThread, Signal

try:
    import win32com.client
    from selenium import webdriver
    from selenium.webdriver.common.by import By
    from selenium.webdriver.chrome.service import Service
except ImportError:
    pass

from core.excel_reader import get_active_observation, ExcelReadError
from core.metar_builder import build_metar
# Import fungsi database helper beserta init_db
from database.db_manager import save_metar_version, mark_metar_as_uploaded, init_db

# ==========================================================
# FUNCTIONS: VALIDATOR METAR
# ==========================================================
def validate_metar_text(metar_text: str) -> tuple[bool, str]:
    """
    Memvalidasi format sandi METAR sebelum diupload.
    Mengembalikan tuple: (is_valid: bool, alasan_error: str)
    """
    if not metar_text or not metar_text.strip():
        return False, "Sandi METAR kosong / tidak terisi"

    text = metar_text.strip()

    # 1. DETEKSI KARAKTER PLACEHOLDER CORETAN (seperti //, ///, ////, atau \\)
    if "//" in text or "\\\\" in text:
        return False, "Mengandung karakter coretan/placeholder kosong ('//')"
    
    # 2. DETEKSI NIL (Data Kosong Total dari stasiun otomatis)
    if "NIL" in text.upper():
        return False, "Sandi mendeteksi indikasi data kosong ('NIL')"

    # 3. DETEKSI SPASI GANDA
    if "  " in text:
        return False, "Ditemukan spasi ganda (ada parameter kolom Excel yang kosong/terlewati)"

    # 4. VALIDATION JUMLAH PARAMETER MINIMUM
    parts = text.split()
    if len(parts) < 5:
        return False, f"Jumlah parameter terlalu sedikit (hanya terdeteksi {len(parts)} kata)"

    # 5. VALIDASI PARAMETER INTI (MUST-HAVE)
    # A. Cek Parameter Angin (Wajib diakhiri 'KT' atau mengandung 'VRB')
    has_wind = any("KT" in p or "VRB" in p for p in parts)
    if not has_wind:
        return False, "Parameter Angin (KT/VRB) tidak valid atau tidak ditemukan"

    # B. Cek Parameter Temperatur & Dew Point
    has_temp_dew = any(re.search(r'(M?\d{2})/(M?\d{2})', p) for p in parts)
    if not has_temp_dew:
        return False, "Parameter Temperatur/Dew Point (format xx/xx) tidak valid atau kosong"

    # C. Cek Parameter Tekanan Udara QNH
    has_qnh = any(re.search(r'Q\d{4}', p) for p in parts)
    if not has_qnh:
        return False, "Parameter Altimeter/QNH (format Qxxxx) tidak valid atau kosong"

    return True, "Valid"


# ==========================================================
# CLASS: MONITOR THREAD
# ==========================================================
class Monitor(QThread):
    excel_status_signal = Signal(bool, str, str)
    upload_status_signal = Signal(str)
    metar_updated_signal = Signal(str)
    log_signal = Signal(str)
    weather_data_signal = Signal(object) 
    config_check_signal = Signal(bool)
    upload_result_signal = Signal(bool, str) 

    def __init__(self, config: dict):
        super().__init__()
        self.config = config
        self.running = True
        self.upload_enabled = False 
        
        self.db_path = self.config.get("database", {}).get("path", "metar_history.sqlite3")
        init_db(self.db_path)
        
        self.target_workbook_override = self.config.get("excel", {}).get("file_name", None)
        
        self.current_tracking_hour = -1  
        self.has_uploaded_successfully = False 
        self.failed_attempts_count = 0   
        
        self.current_version_num = 1

        if "excel" in self.config and "sheet_blocks" not in self.config["excel"]:
            self.config["excel"]["sheet_blocks"] = []

    def run(self):
        self.log_signal.emit("INFO: Background Monitor thread dimulai.")
        
        while self.running:
            try:
                now = datetime.now()
                jam_key_utc = f"{now.strftime('%Y-%m-%d')} {str(now.hour).zfill(2)}:00"
                
                if now.hour != self.current_tracking_hour:
                    self.current_tracking_hour = now.hour
                    self.has_uploaded_successfully = False
                    self.failed_attempts_count = 0
                    self.log_signal.emit(f"⏰ Jam berganti. Sekarang memantau data untuk jam {str(now.hour).zfill(2)}:00 LT.")

                try:
                    if self.target_workbook_override:
                        self.config["excel"]["required_workbook_contains"] = self.target_workbook_override
                    else:
                        self.config["excel"]["required_workbook_contains"] = self.config.get("excel", {}).get("file_name", "")

                    obs_data = get_active_observation(self.config)
                    wb_name = getattr(obs_data, 'workbook_name', 'Excel Aktif')
                    
                    metar_text = build_metar(obs_data, self.config)
                    
                    is_valid, val_msg = validate_metar_text(metar_text)
                    
                    if not is_valid:
                        self.excel_status_signal.emit(False, f"⚠️ Format Invalid: {val_msg}", wb_name)
                        self.metar_updated_signal.emit(f"[GAGAL VALIDASI: {val_msg}] -> {metar_text}")
                        self.log_signal.emit(f"⚠️ VALIDASI BATAL: Sandi tidak lolos QC ({val_msg}). Teks: '{metar_text}'")
                        
                        self.upload_status_signal.emit("Blocked (Invalid Data)")
                        
                        interval_menit = self.config.get("excel", {}).get("check_interval_minutes", 1)
                        time.sleep(interval_menit * 60)
                        continue  
                        
                    self.excel_status_signal.emit(True, "Terhubung & Aktif", wb_name)
                    self.metar_updated_signal.emit(metar_text)
                    self.weather_data_signal.emit(obs_data)
                    
                    if metar_text.strip():
                        v_num, is_new = save_metar_version(self.db_path, jam_key_utc, metar_text, wb_name)
                        
                        self.current_version_num = v_num
                        if is_new:
                            self.log_signal.emit(f"📝 Perubahan baru terdeteksi! Dicatat sbg [Versi {v_num}] untuk jam {now.hour}:00 dari {wb_name}.")
                    
                except ExcelReadError as e:
                    self.excel_status_signal.emit(False, str(e), "-")
                    self.metar_updated_signal.emit("")
                    time.sleep(2)
                    continue

                if self.upload_enabled and not self.has_uploaded_successfully:
                    # ========================================================
                    # 🔥 FIX: JADWAL PENGIRIMAN DIUBAH MENJADI MENIT KE-02
                    # ========================================================
                    if 1 <= now.minute <= 55:
                        self.log_signal.emit(f"🚀 [AUTO-UPLOAD TRIGGERED] Menit menunjukkan {now.minute}. Memulai sinkronisasi web...")
                        success = self._execute_selenium_upload(metar_text)
                        if success:
                            self.has_uploaded_successfully = True
                            self.failed_attempts_count = 0
                            
                            mark_metar_as_uploaded(self.db_path, jam_key_utc, self.current_version_num)
                            self.log_signal.emit(f"✅ Versi {self.current_version_num} resmi ditandai sebagai [TERKIRIM 🚀] di database.")
                            self.upload_result_signal.emit(True, "Auto-Upload Berhasil!")
                        else:
                            self.failed_attempts_count += 1
                            self.log_signal.emit(f"❌ Percobaan gagal ke-{self.failed_attempts_count}. Akan dicoba lagi dalam 1 menit.")
                            self.upload_result_signal.emit(False, f"Auto-Upload Gagal (Percobaan ke-{self.failed_attempts_count})")
                            time.sleep(60)
                            continue
                    else:
                        # Pesan status UI juga diupdate menjadi :02
                        self.upload_status_signal.emit("Outside Window (:02-:55)")

                interval_menit = self.config.get("excel", {}).get("check_interval_minutes", 1)
                time.sleep(interval_menit * 60)
            except Exception as main_err:
                self.log_signal.emit(f"CRITICAL ERROR (Monitor Loop): {str(main_err)}")
                time.sleep(2)

    def force_recheck_config(self):
        self.log_signal.emit(f"🔄 Mengunci target pembacaan baru ke file: {self.target_workbook_override}")

    def _execute_selenium_upload(self, metar_code: str) -> bool:
        driver = None
        try:
            self.upload_status_signal.emit("Uploading...")
            
            upload_cfg = self.config.get("upload", {})
            selenium_cfg = upload_cfg.get("selenium", {})
            targets = selenium_cfg.get("targets", [])
            
            if not targets:
                self.log_signal.emit("⚠️ ABORT: Tidak ada target pengiriman otomatis yang terkonfigurasi di config.json.")
                self.upload_status_signal.emit("Idle")
                return False

            chrome_driver_path = selenium_cfg.get("chromedriver_path", "")
            
            options = webdriver.ChromeOptions()
            
            if selenium_cfg.get("headless", False):
                options.add_argument("--headless=new")
                options.add_argument("--disable-gpu")
                options.add_argument("--no-sandbox")
                options.add_argument("--disable-dev-shm-usage")
                options.add_argument("--window-size=1920,1080")
                options.add_argument("--window-position=-32000,-32000")
                options.add_argument("--log-level=3")
                options.add_argument("--disable-blink-features=AutomationControlled")
                options.add_experimental_option('excludeSwitches', ['enable-logging', 'enable-automation'])
                options.add_experimental_option('useAutomationExtension', False)
                self.log_signal.emit("👻 [Mode Siluman Absolut] Mengunggah senyap tanpa mencuri fokus layar...")
            else:
                self.log_signal.emit("🌐 [Mode Normal] Membuka jendela Browser untuk upload...")

            if chrome_driver_path and os.path.exists(chrome_driver_path):
                service = Service(executable_path=chrome_driver_path)
                if hasattr(subprocess, "CREATE_NO_WINDOW"):
                    service.creation_flags = subprocess.CREATE_NO_WINDOW
                driver = webdriver.Chrome(service=service, options=options)
            else:
                service = Service()
                if hasattr(subprocess, "CREATE_NO_WINDOW"):
                    service.creation_flags = subprocess.CREATE_NO_WINDOW
                driver = webdriver.Chrome(service=service, options=options)

            driver.implicitly_wait(7)

            login_url = selenium_cfg.get("url", "")
            if login_url:
                self.log_signal.emit(f"Menuju halaman login portal utama: {login_url}")
                driver.get(login_url)
                time.sleep(3)
                
                try:
                    username_field = driver.find_element(By.CSS_SELECTOR, "input[type='text'], input[name*='user'], input[id*='user']")
                    password_field = driver.find_element(By.CSS_SELECTOR, "input[type='password']")
                    login_button = driver.find_element(By.CSS_SELECTOR, "button[type='submit'], input[type='submit']")
                    
                    username_field.clear()
                    username_field.send_keys(selenium_cfg.get("username", ""))
                    password_field.clear()
                    password_field.send_keys(selenium_cfg.get("password", ""))
                    time.sleep(0.5)
                    login_button.click()
                    self.log_signal.emit("🔑 Berhasil mengisi kredensial login portal...")
                    time.sleep(4)
                except Exception:
                    self.log_signal.emit("ℹ️ Form login langsung tidak terdeteksi, melanjutkan langsung ke target form...")

            for idx, target in enumerate(targets):
                if not target.get("active", True):
                    self.log_signal.emit(f"⏩ Target Form #{idx+1} dinonaktifkan (skipped).")
                    continue
                
                url = target.get("target_url", "")
                text_selector = target.get("form_selector", "").strip()
                submit_selector = target.get("submit_selector", "").strip()

                if not url or not text_selector:
                    self.log_signal.emit(f"⚠️ Target Form #{idx+1} tidak valid (URL/Selector Kosong).")
                    continue

                self.log_signal.emit(f"Menuju URL Tujuan #{idx+1}: {url}")
                driver.get(url)
                time.sleep(3)

                form_element = driver.find_element(By.CSS_SELECTOR, text_selector)
                
                driver.execute_script("""
                    arguments[0].value = arguments[1];
                    arguments[0].dispatchEvent(new Event('input', { bubbles: true }));
                    arguments[0].dispatchEvent(new Event('change', { bubbles: true }));
                """, form_element, metar_code)
                
                self.log_signal.emit(f"✍️ Menulis sandi METAR ke form tujuan...")
                time.sleep(1)

                if submit_selector:
                    try:
                        submit_btn = driver.find_element(By.CSS_SELECTOR, submit_selector)
                        submit_btn.click()
                        self.log_signal.emit(f"▶️ AUTO SUBMIT: Berhasil menekan tombol kirim form #{idx+1}.")
                        time.sleep(3) 
                    except Exception as submit_err:
                        self.log_signal.emit(f"⚠️ WARNING: Gagal mengklik tombol submit target #{idx+1}. Pesan: {str(submit_err)}")
                else:
                    self.log_signal.emit(f"📝 INFO: Target #{idx+1} diatur tanpa kirim otomatis (Hanya tulis teks saja).")

            if driver:
                try: driver.quit()
                except Exception: pass

            self.upload_status_signal.emit("Idle")
            self.log_signal.emit("✅ BERHASIL: Semua target pengiriman otomatis selesai diproses.")
            return True
            
        except Exception as e:
            self.upload_status_signal.emit("Error Selenium")
            self.log_signal.emit(f"❌ ERROR UPLOADER: Pengiriman otomatis terhenti -> {str(e)}")
            if driver: 
                try: driver.quit()
                except Exception: pass
            return False

    def stop(self):
        self.running = False
        self.wait()