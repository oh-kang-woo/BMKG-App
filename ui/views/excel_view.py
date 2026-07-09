import os
import json
from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit, QGroupBox, 
    QPushButton, QMessageBox, QScrollArea, QSpinBox, QGraphicsDropShadowEffect
)
from PySide6.QtCore import Qt, Signal, QTimer, QPropertyAnimation, QEasingCurve, QEvent
from PySide6.QtGui import QColor, QFont, QPainter, QBrush

# ==============================================================================
# 🌟 MODAL POPUP PREMIUM: SOLID BACKGROUND, ROUNDED ICON, & AUTO-CLOSE ON BLUR
# ==============================================================================
class ProfessionalPopup(QWidget):
    def __init__(self, parent=None):
        super().__init__(None)
        self.main_window = parent
        
        self.setWindowFlags(Qt.Window | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setAttribute(Qt.WA_StyledBackground, False)
        self.setFixedSize(380, 240)
        
        layout = QVBoxLayout(self)
        layout.setContentsMargins(24, 28, 24, 20)
        layout.setAlignment(Qt.AlignCenter)
        
        self.icon_label = QLabel()
        self.icon_label.setFixedSize(64, 64)
        self.icon_label.setAlignment(Qt.AlignCenter)
        self.icon_label.setStyleSheet("border-radius: 32px; font-size: 32px; padding-bottom: 2px;")
        layout.addWidget(self.icon_label, 0, Qt.AlignCenter)
        
        layout.addSpacing(12)
        
        self.title_label = QLabel()
        self.title_label.setFont(QFont("Segoe UI", 12, QFont.Bold))
        self.title_label.setStyleSheet("color: #ffffff;")
        self.title_label.setAlignment(Qt.AlignCenter)
        layout.addWidget(self.title_label)
        
        layout.addSpacing(6)
        
        self.message_label = QLabel()
        self.message_label.setFont(QFont("Segoe UI", 10, QFont.Normal))
        self.message_label.setStyleSheet("color: #a8a8b3;")
        self.message_label.setAlignment(Qt.AlignCenter)
        self.message_label.setWordWrap(True)
        layout.addWidget(self.message_label)
        
        layout.addSpacing(16)
        
        self.close_btn = QPushButton("Mengerti")
        self.close_btn.setFixedSize(110, 34)
        self.close_btn.setFont(QFont("Segoe UI", 9, QFont.Bold))
        self.close_btn.setCursor(Qt.PointingHandCursor)
        self.close_btn.clicked.connect(self.close_with_animation)
        layout.addWidget(self.close_btn, 0, Qt.AlignCenter)
        
        self.anim_timer = QTimer(self)
        self.anim_timer.setSingleShot(True)
        self.anim_timer.timeout.connect(self.close_with_animation)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        
        shadow_color = QColor(0, 0, 0, 160)
        for i in range(1, 7):
            painter.setPen(Qt.NoPen)
            painter.setBrush(QBrush(QColor(0, 0, 0, int(25 / i))))
            painter.drawRoundedRect(self.rect().adjusted(i, i, -i, -i), 12, 12)
            
        painter.setPen(Qt.NoPen)
        painter.setBrush(QBrush(QColor("#1d1d20")))
        painter.drawRoundedRect(self.rect().adjusted(5, 5, -5, -5), 10, 10)
        
        painter.setPen(QColor("#29292e"))
        painter.setBrush(Qt.NoPen)
        painter.drawRoundedRect(self.rect().adjusted(5, 5, -5, -5), 10, 10)

    def show_popup(self, message, mode="success", title=None, duration=4000):
        if mode == "success":
            self.icon_label.setText("✓")
            self.icon_label.setStyleSheet("background-color: rgba(4, 211, 97, 0.15); color: #04d361; font-size: 32px; border-radius: 32px;")
            self.title_label.setText(title if title else "Berhasil Saved")
            self.close_btn.setStyleSheet("QPushButton { background-color: #04d361; color: white; border: none; border-radius: 4px; } QPushButton:hover { background-color: #06ea6b; }")
        else:
            self.icon_label.setText("✕")
            self.icon_label.setStyleSheet("background-color: rgba(247, 90, 104, 0.15); color: #f75a68; font-size: 28px; border-radius: 32px;")
            self.title_label.setText(title if title else "Konfigurasi Gagal")
            self.close_btn.setStyleSheet("QPushButton { background-color: #f75a68; color: white; border: none; border-radius: 4px; } QPushButton:hover { background-color: #ff6b78; }")
            
        self.message_label.setText(message)
        
        if self.main_window:
            main_geo = self.main_window.geometry()
            popup_x = main_geo.x() + (main_geo.width() - self.width()) // 2
            popup_y = main_geo.y() + (main_geo.height() - self.height()) // 2
            self.move(popup_x, popup_y)
            
        self.setWindowOpacity(0.0)
        self.show()
        
        self.anim = QPropertyAnimation(self, b"windowOpacity")
        self.anim.setDuration(200)
        self.anim.setStartValue(0.0)
        self.anim.setEndValue(1.0)
        self.anim.setEasingCurve(QEasingCurve.OutCubic)
        self.anim.start()
        
        if duration > 0:
            self.anim_timer.start(duration)

    def close_with_animation(self):
        self.anim_timer.stop()
        self.anim_close = QPropertyAnimation(self, b"windowOpacity")
        self.anim_close.setDuration(150)
        self.anim_close.setStartValue(self.windowOpacity())
        self.anim_close.setEndValue(0.0)
        self.anim_close.setEasingCurve(QEasingCurve.InCubic)
        self.anim_close.finished.connect(self.close)
        self.anim_close.start()

    def event(self, event):
        if event.type() == QEvent.WindowDeactivate:
            self.close_with_animation()
            return True
        return super().event(event)


# ==============================================================================
# 🗂️ WINDOW VIEW UTAMA CARD 2: CONFIGURATION INTERVAL & STATION CODE ONLY
# ==============================================================================
class ExcelView(QWidget):
    # 🌟 FIX 1: Deklarasikan Signal yang dicari oleh main.py agar tidak Error
    file_selection_changed_signal = Signal(str)

    def __init__(self, config: dict, parent_window=None):
        super().__init__()
        self.config = config
        self.window = parent_window
        self.popup = ProfessionalPopup(parent_window)
        
        self.init_ui()
        self.load_configuration_values()

    def init_ui(self):
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(15, 15, 15, 15)
        main_layout.setSpacing(15)

        # 🌟 FIX 2: Tambahkan UI Card "Live File Monitor" (Card 2) 
        # untuk menampilkan status nama file yang sedang sukses dibaca secara live
        live_card = QGroupBox("📊 LIVE FILE MONITOR")
        live_card.setFont(QFont("Segoe UI", 10, QFont.Bold))
        live_card.setStyleSheet("""
            QGroupBox {
                background-color: #1d1d20;
                color: #e1e1e6;
                border: 1px solid #29292e;
                border-radius: 8px;
                margin-top: 12px;
                padding: 20px 15px 15px 15px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                left: 15px;
                padding: 0 5px;
                color: #04d361;
            }
        """)
        live_layout = QVBoxLayout(live_card)
        
        self.lbl_live_file = QLabel("Workbook Aktif: Menghubungkan...")
        self.lbl_live_file.setFont(QFont("Segoe UI", 9, QFont.Bold))
        self.lbl_live_file.setStyleSheet("""
            QLabel {
                color: #7c7c8a;
                background-color: #121214;
                padding: 8px;
                border-radius: 4px;
                border: 1px solid #29292e;
            }
        """)
        live_layout.addWidget(self.lbl_live_file)
        main_layout.addWidget(live_card)

        # Container Utama Frame Card (Konfigurasi Asli Anda)
        card_frame = QGroupBox("⚙️ CONFIGURATION ENGINE SENSOR")
        card_frame.setFont(QFont("Segoe UI", 10, QFont.Bold))
        card_frame.setStyleSheet("""
            QGroupBox {
                background-color: #1d1d20;
                color: #e1e1e6;
                border: 1px solid #29292e;
                border-radius: 8px;
                margin-top: 12px;
                padding: 20px 15px 15px 15px;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                subcontrol-position: top left;
                left: 15px;
                padding: 0 5px;
                color: #ff9000;
            }
        """)
        card_layout = QVBoxLayout(card_frame)
        card_layout.setSpacing(16)

        # 1. INPUT KODE STASIUN METEO
        station_layout = QVBoxLayout()
        lbl_station = QLabel("Kode Identitas Stasiun (ICAO):")
        lbl_station.setFont(QFont("Segoe UI", 9, QFont.Medium))
        lbl_station.setStyleSheet("color: #a8a8b3;")
        
        self.input_station = QLineEdit()
        self.input_station.setPlaceholderText("Contoh: WITN, WIDN, etc.")
        self.input_station.setFont(QFont("Segoe UI", 9))
        self.input_station.setStyleSheet("""
            QLineEdit {
                background-color: #121214;
                color: #e1e1e6;
                border: 1px solid #29292e;
                border-radius: 5px;
                padding: 8px 10px;
            }
            QLineEdit:focus {
                border: 1px solid #ff9000;
            }
        """)
        station_layout.addWidget(lbl_station)
        station_layout.addWidget(self.input_station)
        card_layout.addLayout(station_layout)

        # 2. INPUT INTERVAL WAKTU (MENIT)
        interval_layout = QVBoxLayout()
        lbl_interval = QLabel("Interval Pengecekan Data Otomatis (Menit):")
        lbl_interval.setFont(QFont("Segoe UI", 9, QFont.Medium))
        lbl_interval.setStyleSheet("color: #a8a8b3;")
        
        self.spin_interval = QSpinBox()
        self.spin_interval.setRange(1, 60)
        self.spin_interval.setValue(1)
        self.spin_interval.setFont(QFont("Segoe UI", 9, QFont.Bold))
        self.spin_interval.setStyleSheet("""
            QSpinBox {
                background-color: #121214;
                color: #ff9000;
                border: 1px solid #29292e;
                border-radius: 5px;
                padding: 7px 10px;
            }
            QSpinBox:focus {
                border: 1px solid #ff9000;
            }
        """)
        interval_layout.addWidget(lbl_interval)
        interval_layout.addWidget(self.spin_interval)
        card_layout.addLayout(interval_layout)

        # Spacer Pemisah
        card_layout.addSpacing(10)

        # 3. TOMBOL SIMPAN KONFIGURASI
        self.btn_save = QPushButton("💾 Simpan Konfigurasi")
        self.btn_save.setFont(QFont("Segoe UI", 9, QFont.Bold))
        self.btn_save.setCursor(Qt.PointingHandCursor)
        self.btn_save.setStyleSheet("""
            QPushButton {
                background-color: #ff9000;
                color: #121214;
                padding: 10px 20px;
                border-radius: 5px;
                border: none;
            }
            QPushButton:hover {
                background-color: #fca330;
            }
            QPushButton:pressed {
                background-color: #da7b02;
            }
        """)
        self.btn_save.clicked.connect(self.save_configuration)
        card_layout.addWidget(self.btn_save)

        main_layout.addWidget(card_frame)
        main_layout.addStretch()

    def load_configuration_values(self):
        """Memuat isi konfigurasi awal yang tersimpan di dalam berkas config.json"""
        excel_cfg = self.config.get("excel", {})
        
        # Ambil nama kode stasiun cuaca
        station_code = excel_cfg.get("station", "WITN")
        self.input_station.setText(str(station_code))
        
        # Ambil data siklus interval detak menit pembacaan
        interval_min = excel_cfg.get("check_interval_minutes", 1)
        self.spin_interval.setValue(int(interval_min))

    def save_configuration(self):
        """Menyimpan data stasiun dan interval baru langsung ke dalam berkas config.json"""
        station_text = self.input_station.text().strip().upper()
        
        if not station_text:
            self.popup.show_popup("Gagal! Kode stasiun tidak boleh kosong.", "error")
            return
            
        if "excel" not in self.config: 
            self.config["excel"] = {}
        
        # Simpan value ke variabel memori config
        self.config["excel"]["station"] = station_text
        self.config["excel"]["check_interval_minutes"] = self.spin_interval.value()
        
        try:
            with open("config.json", "w") as f:
                json.dump(self.config, f, indent=4)
            
            # Tampilkan pop-up premium sukses
            self.popup.show_popup(
                f"Sistem diperbarui ke Stasiun {station_text} dengan interval pemantauan tiap {self.spin_interval.value()} menit.", 
                "success"
            )
        except Exception as e:
            self.popup.show_popup(f"Gagal menulis file config.json: {str(e)}", "error")

    # 🌟 FIX 3: Tambahkan fungsi update display live untuk menangkap sinyal dari thread monitor
    def update_live_file_display(self, connected, text, current_workbook_name=None):
        if connected and current_workbook_name and current_workbook_name != "-":
            self.lbl_live_file.setText(f"Workbook Aktif: {current_workbook_name}")
            self.lbl_live_file.setStyleSheet("""
                QLabel {
                    color: #04d361;
                    font-weight: bold;
                    background-color: #121214;
                    padding: 8px;
                    border-radius: 4px;
                    border: 1px solid #04d361;
                }
            """)
        else:
            self.lbl_live_file.setText(f"Workbook Aktif: Terputus ({text})")
            self.lbl_live_file.setStyleSheet("""
                QLabel {
                    color: #f75a68;
                    font-weight: bold;
                    background-color: #121214;
                    padding: 8px;
                    border-radius: 4px;
                    border: 1px solid #f75a68;
                }
            """)