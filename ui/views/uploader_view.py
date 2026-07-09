import time
import json
import subprocess 
from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit, 
    QCheckBox, QGroupBox, QPushButton, QMessageBox, QScrollArea, 
    QFrame, QTableWidget, QTableWidgetItem, QHeaderView
)
from PySide6.QtCore import Qt, Signal, QThread
from PySide6.QtGui import QPainter, QColor, QBrush, QFont, QAction

try:
    from selenium import webdriver
    from selenium.webdriver.common.by import By
    from selenium.webdriver.chrome.service import Service
except ImportError:
    pass

class SeleniumTestWorker(QThread):
    finished_signal = Signal(bool, str)

    def __init__(self, selenium_cfg):
        super().__init__()
        self.cfg = selenium_cfg

    def run(self):
        driver = None
        try:
            options = webdriver.ChromeOptions()
            
            if self.cfg.get("headless", False):
                options.add_argument("--headless=new")
                options.add_argument("--disable-gpu")
                options.add_argument("--no-sandbox")
                options.add_argument("--disable-dev-shm-usage")
                options.add_argument("--window-size=1920,1080")
            else:
                options.add_experimental_option("detach", True)
                options.add_argument("--start-maximized")
            
            try:
                from webdriver_manager.chrome import ChromeDriverManager
                service = Service(ChromeDriverManager().install())
            except Exception:
                service = Service()
                
            if hasattr(subprocess, "CREATE_NO_WINDOW"):
                service.creation_flags = subprocess.CREATE_NO_WINDOW
                
            driver = webdriver.Chrome(service=service, options=options)
                    
            driver.get(self.cfg.get("url", ""))
            time.sleep(3)
            
            username_field = driver.find_element(By.CSS_SELECTOR, "input[type='text'], input[name*='user'], input[id*='user']")
            password_field = driver.find_element(By.CSS_SELECTOR, "input[type='password']")
            login_button = driver.find_element(By.CSS_SELECTOR, "button[type='submit'], input[type='submit']")
            
            username_field.clear()
            username_field.send_keys(self.cfg.get("username", ""))
            password_field.clear()
            password_field.send_keys(self.cfg.get("password", ""))
            time.sleep(0.5)
            login_button.click()
            time.sleep(4)
            
            metar_text = self.cfg.get("current_metar_text", "").strip()
            if not metar_text:
                metar_text = "METAR WAAA 010200Z 12005KT 9999 FEW015 28/24 Q1010="

            active_targets = [t for t in self.cfg.get("targets", []) if t.get("active", False) and t.get("target_url", "")]
            
            for idx, target in enumerate(active_targets):
                target_url = target.get("target_url")
                form_selector = target.get("form_selector", "[name='metar_content']").strip()
                submit_selector = target.get("submit_selector", "").strip()
                if not form_selector: form_selector = "[name='metar_content']"
                
                driver.get(target_url)
                time.sleep(3)
                
                form_element = driver.find_element(By.CSS_SELECTOR, form_selector)
                
                driver.execute_script("""
                    arguments[0].value = arguments[1];
                    arguments[0].dispatchEvent(new Event('input', { bubbles: true }));
                    arguments[0].dispatchEvent(new Event('change', { bubbles: true }));
                """, form_element, metar_text)
                time.sleep(1)
                
                if submit_selector:
                    submit_btn = driver.find_element(By.CSS_SELECTOR, submit_selector)
                    submit_btn.click()
                    time.sleep(2)

            if self.cfg.get("headless", False) and driver:
                try: driver.quit()
                except Exception: pass

            self.finished_signal.emit(True, "Simulasi sukses diproses!")
        except Exception as e:
            if driver:
                try: driver.quit()
                except Exception: pass
            self.finished_signal.emit(False, str(e))


class UploaderView(QWidget):
    def __init__(self, parent_window_or_config):
        super().__init__()
        if isinstance(parent_window_or_config, dict):
            self.window_ref = None
            self.config = parent_window_or_config
        else:
            self.window_ref = parent_window_or_config
            if hasattr(parent_window_or_config, "config"):
                self.config = parent_window_or_config.config
            else:
                self.config = {}
                try:
                    import os
                    if os.path.exists("config.json"):
                        with open("config.json", "r") as f:
                            self.config = json.load(f)
                except Exception:
                    pass
            
        self.init_ui()
        self.load_config_to_ui()

    def init_ui(self):
        self.setAttribute(Qt.WA_StyledBackground, True)
        self.setStyleSheet("background-color: #0d0e12;")
        
        main_scroll = QScrollArea(self)
        main_scroll.setWidgetResizable(True)
        main_scroll.setStyleSheet("QScrollArea { border: none; background-color: transparent; }")
        
        scroll_content = QWidget()
        scroll_layout = QVBoxLayout(scroll_content)
        scroll_layout.setContentsMargins(15, 15, 15, 15)
        scroll_layout.setSpacing(15)
        
        account_group = QGroupBox("🔐 Autentikasi Portal Utama (BMKG Satu)")
        account_group.setStyleSheet("""
            QGroupBox {
                font-weight: bold; font-size: 13px; color: #e1e1e6;
                border: 1px solid #29292e; border-radius: 8px;
                margin-top: 12px; padding-top: 15px;
            }
            QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 5px; }
        """)
        account_layout = QVBoxLayout(account_group)
        account_layout.setContentsMargins(15, 15, 15, 15)
        account_layout.setSpacing(12)
        
        url_layout = QHBoxLayout()
        lbl_url = QLabel("URL Portal Login:")
        lbl_url.setFixedWidth(120)
        lbl_url.setStyleSheet("color: #a8a8b3; font-weight: bold;")
        self.txt_url = QLineEdit()
        self.txt_url.setPlaceholderText("Contoh: https://bmkgsatu.bmkg.go.id/login")
        self.apply_input_style(self.txt_url)
        url_layout.addWidget(lbl_url)
        url_layout.addWidget(self.txt_url)
        account_layout.addLayout(url_layout)
        
        cred_layout = QHBoxLayout()
        lbl_user = QLabel("Username / NIP:")
        lbl_user.setFixedWidth(120)
        lbl_user.setStyleSheet("color: #a8a8b3; font-weight: bold;")
        self.txt_user = QLineEdit()
        self.txt_user.setPlaceholderText("Masukkan NIP/ID")
        self.apply_input_style(self.txt_user)
        
        lbl_pass = QLabel("Password:")
        lbl_pass.setStyleSheet("color: #a8a8b3; font-weight: bold; margin-left: 20px;")
        
        self.txt_pass = QLineEdit()
        self.txt_pass.setEchoMode(QLineEdit.Password)
        self.txt_pass.setPlaceholderText("Masukkan kata sandi")
        self.apply_input_style(self.txt_pass)
        
        self.toggle_password_action = QAction(self.txt_pass)
        self.toggle_password_action.setText("👁️")
        self.toggle_password_action.setCheckable(True)
        self.toggle_password_action.triggered.connect(self.toggle_password_visibility)
        self.txt_pass.addAction(self.toggle_password_action, QLineEdit.TrailingPosition)
        
        cred_layout.addWidget(lbl_user)
        cred_layout.addWidget(self.txt_user)
        cred_layout.addWidget(lbl_pass)
        cred_layout.addWidget(self.txt_pass)
        account_layout.addLayout(cred_layout)
        
        opt_layout = QHBoxLayout()
        self.chk_headless = QCheckBox("Jalankan Tanpa Membuka Browser Fisik (Headless Mode)")
        self.chk_headless.setStyleSheet("""
            QCheckBox { color: #e1e1e6; font-size: 12px; font-weight: 500; } 
            QCheckBox::indicator { width: 16px; height: 16px; }
            QCheckBox::indicator:checked { background-color: #04d361; border-radius: 3px; }
        """)
        opt_layout.addWidget(self.chk_headless)
        account_layout.addLayout(opt_layout)
        
        scroll_layout.addWidget(account_group)
        
        routes_group = QGroupBox("📡 Manajemen Rute Pengiriman Form")
        routes_group.setStyleSheet("""
            QGroupBox {
                font-weight: bold; font-size: 13px; color: #e1e1e6;
                border: 1px solid #29292e; border-radius: 8px;
                margin-top: 5px; padding-top: 15px;
            }
            QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 5px; }
        """)
        routes_group.setMinimumHeight(320)
        routes_layout = QVBoxLayout(routes_group)
        routes_layout.setContentsMargins(15, 15, 15, 15)
        routes_layout.setSpacing(10)
        
        table_actions = QHBoxLayout()
        self.btn_add_route = QPushButton("➕ Tambah Rute Baru")
        self.btn_add_route.setCursor(Qt.PointingHandCursor)
        self.btn_add_route.setStyleSheet("""
            QPushButton {
                background-color: #202024; color: #04d361; font-weight: bold; font-size: 12px;
                padding: 7px 15px; border-radius: 5px; border: 1px solid #323238;
            }
            QPushButton:hover { background-color: #29292e; border-color: #04d361; }
        """)
        self.btn_add_route.clicked.connect(self.add_new_row)
        table_actions.addWidget(self.btn_add_route)
        table_actions.addStretch()
        routes_layout.addLayout(table_actions)
        
        self.table_targets = QTableWidget()
        self.table_targets.setColumnCount(5)
        self.table_targets.setHorizontalHeaderLabels([
            "Aktif", 
            "URL Target Form Isian", 
            "CSS Selector Form Sandi", 
            "CSS Selector Submit (Kosongkan jika hanya tulis)", 
            "Aksi"
        ])
        self.table_targets.setSelectionBehavior(QTableWidget.SelectRows)
        self.table_targets.setAlternatingRowColors(True)
        
        # 🌟 FIX TYPO: alternative-background-color diganti menjadi alternate-background-color
        self.table_targets.setStyleSheet("""
            QTableWidget {
                background-color: #121214; alternate-background-color: #1a1a1e;
                border: 1px solid #29292e; border-radius: 6px; color: #e1e1e6; gridline-color: #202024;
            }
            QHeaderView::section {
                background-color: #202024; color: #a8a8b3; font-weight: bold;
                padding: 8px; border: none; border-bottom: 1px solid #29292e;
            }
        """)
        self.table_targets.horizontalHeader().setSectionResizeMode(0, QHeaderView.Fixed)
        self.table_targets.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table_targets.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table_targets.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.table_targets.horizontalHeader().setSectionResizeMode(4, QHeaderView.Fixed)
        
        self.table_targets.setColumnWidth(0, 60)
        self.table_targets.setColumnWidth(4, 95)
        
        self.table_targets.verticalHeader().setVisible(False)
        self.table_targets.setMinimumHeight(180)
        routes_layout.addWidget(self.table_targets)
        
        scroll_layout.addWidget(routes_group)
        
        action_layout = QHBoxLayout()
        action_layout.setSpacing(12)
        
        self.btn_test = QPushButton("⚡ Jalankan Test Auto-Fill (Tanpa Kirim)")
        self.btn_test.setCursor(Qt.PointingHandCursor)
        self.btn_test.setStyleSheet("""
            QPushButton {
                background-color: #202024; color: #e1e1e6; font-weight: bold; font-size: 13px;
                padding: 12px 25px; border-radius: 6px; border: 1px solid #323238;
            }
            QPushButton:hover { background-color: #29292e; color: white; border-color: #48484f; }
            QPushButton:disabled { background-color: #121214; color: #7c7c8a; border-color: #202024; }
        """)
        self.btn_test.clicked.connect(self.run_selenium_test)
        
        self.lbl_test_status = QLabel("")
        self.lbl_test_status.setStyleSheet("font-size: 13px; font-weight: bold; color: #a8a8b3;")
        
        self.btn_save = QPushButton("💾 Simpan Konfigurasi Uploader")
        self.btn_save.setCursor(Qt.PointingHandCursor)
        self.btn_save.setStyleSheet("""
            QPushButton {
                background-color: #04d361; color: white; font-weight: bold; font-size: 13px;
                padding: 12px 30px; border-radius: 6px; border: none;
            }
            QPushButton:hover { background-color: #06ea6c; }
            QPushButton:pressed { background-color: #039843; }
        """)
        self.btn_save.clicked.connect(self.save_config_from_ui)
        
        action_layout.addWidget(self.btn_test)
        action_layout.addWidget(self.lbl_test_status)
        action_layout.addStretch()
        action_layout.addWidget(self.btn_save)
        scroll_layout.addLayout(action_layout)
        
        main_scroll.setWidget(scroll_content)
        vbox = QVBoxLayout(self)
        vbox.setContentsMargins(0,0,0,0)
        vbox.addWidget(main_scroll)

    def apply_input_style(self, line_edit: QLineEdit):
        line_edit.setStyleSheet("""
            QLineEdit {
                background-color: #202024; color: #e1e1e6; font-family: 'Consolas', monospace;
                border: 1px solid #29292e; border-radius: 6px; padding: 8px 10px; font-size: 13px;
            }
            QLineEdit:focus {
                border: 1px solid #04d361; background-color: #121214;
            }
        """)

    def toggle_password_visibility(self, checked):
        if checked:
            self.txt_pass.setEchoMode(QLineEdit.Normal)
            self.toggle_password_action.setText("🔒")  
        else:
            self.txt_pass.setEchoMode(QLineEdit.Password)
            self.toggle_password_action.setText("👁️")

    def load_config_to_ui(self):
        upload_cfg = self.config.get("upload", {})
        selenium_cfg = upload_cfg.get("selenium", {})
        
        self.txt_url.setText(selenium_cfg.get("url", "https://bmkgsatu.bmkg.go.id/login"))
        self.txt_user.setText(selenium_cfg.get("username", ""))
        self.txt_pass.setText(selenium_cfg.get("password", ""))
        self.chk_headless.setChecked(selenium_cfg.get("headless", False))
        
        targets = selenium_cfg.get("targets", [])
        self.table_targets.setRowCount(0)
        
        for t in targets:
            self.add_target_row_to_table(
                t.get("active", True), 
                t.get("target_url", ""), 
                t.get("form_selector", ""),
                t.get("submit_selector", "")
            )

    def add_new_row(self):
        self.add_target_row_to_table(True, "", "#textarea-sandi", "")

    def add_target_row_to_table(self, active: bool, url: str, selector: str, submit_selector: str):
        row = self.table_targets.rowCount()
        self.table_targets.insertRow(row)
        
        chk_widget = QWidget()
        chk_layout = QHBoxLayout(chk_widget)
        chk_layout.setContentsMargins(0, 0, 0, 0)
        chk_layout.setAlignment(Qt.AlignCenter)
        
        chk = QCheckBox()
        chk.setChecked(active)
        chk.setStyleSheet("""
            QCheckBox::indicator { 
                width: 16px; height: 16px; 
                border: 1px solid #48484f; border-radius: 3px; 
                background-color: #202024;
            }
            QCheckBox::indicator:checked { 
                background-color: #04d361; 
                border: 1px solid #04d361;
            }
        """)
        chk_layout.addWidget(chk)
        self.table_targets.setCellWidget(row, 0, chk_widget)
        
        txt_url = QLineEdit(url)
        txt_url.setPlaceholderText("https://bmkgsatu.bmkg.go.id/gts_messages")
        self.apply_input_style(txt_url)
        txt_url.setStyleSheet(txt_url.styleSheet() + "QLineEdit { border: none; background-color: transparent; }")
        self.table_targets.setCellWidget(row, 1, txt_url)
        
        txt_sel = QLineEdit(selector)
        txt_sel.setPlaceholderText("#textarea-sandi")
        self.apply_input_style(txt_sel)
        txt_sel.setStyleSheet(txt_sel.styleSheet() + "QLineEdit { border: none; background-color: transparent; font-family: 'Consolas'; }")
        self.table_targets.setCellWidget(row, 2, txt_sel)
        
        txt_sub = QLineEdit(submit_selector)
        txt_sub.setPlaceholderText("Contoh: button[type='submit']")
        self.apply_input_style(txt_sub)
        txt_sub.setStyleSheet(txt_sub.styleSheet() + "QLineEdit { border: none; background-color: transparent; font-family: 'Consolas'; }")
        self.table_targets.setCellWidget(row, 3, txt_sub)
        
        btn_del = QPushButton("❌ Hapus")
        btn_del.setCursor(Qt.PointingHandCursor)
        btn_del.setStyleSheet("""
            QPushButton {
                background-color: transparent; color: #f75a68; font-weight: bold; 
                border: none; font-size: 11px; padding-right: 10px;
            }
            QPushButton:hover { color: #ff6b7b; text-decoration: underline; }
        """)
        btn_del.clicked.connect(lambda: self.remove_specific_row(btn_del))
        self.table_targets.setCellWidget(row, 4, btn_del)
        
        self.table_targets.setRowHeight(row, 38)

    def remove_specific_row(self, button):
        for row in range(self.table_targets.rowCount()):
            if self.table_targets.cellWidget(row, 4) == button:
                self.table_targets.removeRow(row)
                break

    def save_config_from_ui(self):
        if "upload" not in self.config: self.config["upload"] = {}
        if "selenium" not in self.config["upload"]: self.config["upload"]["selenium"] = {}
        
        scfg = self.config["upload"]["selenium"]
        scfg["url"] = self.txt_url.text().strip()
        scfg["username"] = self.txt_user.text().strip()
        scfg["password"] = self.txt_pass.text().strip()
        scfg["headless"] = self.chk_headless.isChecked()
        
        targets_list = []
        for r in range(self.table_targets.rowCount()):
            chk_widget = self.table_targets.cellWidget(r, 0)
            chk_box = chk_widget.findChild(QCheckBox) if chk_widget else None
            is_active = chk_box.isChecked() if chk_box else True
            
            t_url = self.table_targets.cellWidget(r, 1).text().strip()
            t_sel = self.table_targets.cellWidget(r, 2).text().strip()
            t_sub = self.table_targets.cellWidget(r, 3).text().strip()
            
            if t_url:
                targets_list.append({
                    "active": is_active,
                    "target_url": t_url,
                    "form_selector": t_sel if t_sel else "#textarea-sandi",
                    "submit_selector": t_sub
                })
                
        scfg["targets"] = targets_list
        
        try:
            with open("config.json", "w") as f:
                json.dump(self.config, f, indent=4)
            self.lbl_test_status.setText("💾 Konfigurasi berhasil disimpan!")
            self.lbl_test_status.setStyleSheet("color: #04d361; font-size: 13px; font-weight: bold;")
        except Exception as e:
            self.lbl_test_status.setText(f"❌ Gagal simpan: {str(e)[:30]}")
            self.lbl_test_status.setStyleSheet("color: #f75a68; font-size: 13px; font-weight: bold;")

    def run_selenium_test(self):
        selenium_cfg = {
            "url": self.txt_url.text().strip(),
            "username": self.txt_user.text().strip(),
            "password": self.txt_pass.text().strip(),
            "headless": self.chk_headless.isChecked(),
            "targets": []
        }
        
        for r in range(self.table_targets.rowCount()):
            chk_widget = self.table_targets.cellWidget(r, 0)
            chk_box = chk_widget.findChild(QCheckBox) if chk_widget else None
            is_active = chk_box.isChecked() if chk_box else True
            
            t_url = self.table_targets.cellWidget(r, 1).text().strip()
            t_sel = self.table_targets.cellWidget(r, 2).text().strip()
            t_sub = self.table_targets.cellWidget(r, 3).text().strip()
            
            if t_url:
                selenium_cfg["targets"].append({
                    "active": is_active,
                    "target_url": t_url,
                    "form_selector": t_sel if t_sel else "#textarea-sandi",
                    "submit_selector": t_sub
                })
                
        current_sandi = ""
        try:
            from ui.views.monitor_view import MonitorView
            
            if self.window_ref and hasattr(self.window_ref, "findChild"):
                mv_instance = self.window_ref.findChild(MonitorView)
                if mv_instance and hasattr(mv_instance, 'txt_metar'):
                    current_sandi = mv_instance.txt_metar.toPlainText().strip()
            else:
                top_parent = self.parentWidget()
                while top_parent is not None:
                    if hasattr(top_parent, "findChild"):
                        mv_instance = top_parent.findChild(MonitorView)
                        if mv_instance and hasattr(mv_instance, 'txt_metar'):
                            current_sandi = mv_instance.txt_metar.toPlainText().strip()
                            break
                    top_parent = top_parent.parentWidget()
        except Exception as e:
            print(f"Gagal mendeteksi komponen teks layar utama: {e}")
            
        selenium_cfg["current_metar_text"] = current_sandi
        
        self.btn_test.setEnabled(False)
        self.btn_test.setText("⏳ Menjalankan Simulasi...")
        
        self.lbl_test_status.setText("⏳ Memproses background...")
        self.lbl_test_status.setStyleSheet("color: #e1e1e6; font-size: 13px;")
        
        self.test_worker = SeleniumTestWorker(selenium_cfg)
        self.test_worker.finished_signal.connect(self.on_test_finished)
        self.test_worker.start()

    def on_test_finished(self, success, message):
        self.btn_test.setEnabled(True)
        self.btn_test.setText("⚡ Jalankan Test Auto-Fill (Tanpa Kirim)")
        
        if success:
            self.lbl_test_status.setText("✅ BERHASIL SINKRON!")
            self.lbl_test_status.setStyleSheet("color: #04d361; font-size: 13px; font-weight: bold;")
        else:
            clean_err = message.split('\n')[0][:50]
            self.lbl_test_status.setText(f"❌ GAGAL: {clean_err}")
            self.lbl_test_status.setStyleSheet("color: #f75a68; font-size: 13px; font-weight: bold;")