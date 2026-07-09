import logging
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

class MetarUploader:
    def __init__(self, config: dict):
        """
        Mengambil konfigurasi upload khusus dari config.json
        """
        self.upload_cfg = config.get("upload", {}).get("selenium", {})
        self.timeout = int(self.upload_cfg.get("timeout_seconds", 30))

    def _init_driver(self) -> webdriver.Chrome:
        """
        Inisialisasi browser Chrome secara otomatis
        """
        options = webdriver.ChromeOptions()
        
        # Jika di config diatur headless: true, browser berjalan di latar belakang
        if self.upload_cfg.get("headless", False):
            options.add_argument("--headless")
            
        options.add_argument("--disable-gpu")
        options.add_argument("--window-size=1920,1080")
        
        # Menggunakan webdriver-manager agar driver Chrome otomatis ter-update
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=options)
        return driver

    def upload_metar(self, metar_content: str) -> bool:
        """
        Proses Login -> Navigasi ke Form GTS -> Input METAR -> Submit
        """
        if not self.upload_cfg:
            logging.error("Konfigurasi Selenium tidak ditemukan di config.json")
            return False

        driver = self._init_driver()
        wait = WebDriverWait(driver, self.timeout)

        try:
            # 1. Buka Halaman Login BMKG
            logging.info(f"Membuka halaman login: {self.upload_cfg['url']}")
            driver.get(self.upload_cfg["url"])

            # 2. Proses Login
            selectors = self.upload_cfg["selectors"]
            
            username_field = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, selectors["username"])))
            password_field = driver.find_element(By.CSS_SELECTOR, selectors["password"])
            login_button = driver.find_element(By.CSS_SELECTOR, selectors["login_button"])

            username_field.send_keys(self.upload_cfg["username"])
            password_field.send_keys(self.upload_cfg["password"])
            login_button.click()

            # 3. Navigasi ke Halaman Form Kirim Pesan GTS
            logging.info(f"Navigasi ke halaman tujuan: {self.upload_cfg['target_url']}")
            wait.until(EC.url_changes(self.upload_cfg["url"])) # Tunggu sampai URL berubah setelah login
            driver.get(self.upload_cfg["target_url"])

            # 4. Input Sandi METAR ke Textarea
            sandi_field = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, selectors["sandi_field"])))
            sandi_field.clear()
            sandi_field.send_keys(metar_content)
            logging.info("Sandi METAR berhasil dimasukkan ke form.")

            # 5. Submit Form
            submit_button = driver.find_element(By.CSS_SELECTOR, selectors["submit_button"])
            submit_button.click()
            
            # Beri jeda sebentar memastikan proses submit selesai sebelum browser close
            wait.until(EC.staleness_of(sandi_field)) 
            logging.info("Auto-Upload METAR ke pusat sukses dilakukan!")
            return True

        except Exception as e:
            logging.error(f"Gagal melakukan auto-upload: {str(e)}")
            return False

        finally:
            # Pastikan browser selalu tertutup setelah selesai/error agar ram tidak penuh
            driver.quit()