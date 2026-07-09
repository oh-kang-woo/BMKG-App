import os
from datetime import datetime, timezone
import win32com.client
import pythoncom  
from PySide6.QtWidgets import QWidget, QVBoxLayout, QHBoxLayout, QPushButton, QLabel, QTextEdit, QFrame, QMenu, QFileDialog
from PySide6.QtCore import Qt, QTimer, Signal, QByteArray
from PySide6.QtGui import QFont, QAction, QIcon, QPixmap, QPainter
from PySide6.QtSvg import QSvgRenderer

class MonitorView(QWidget):
    refresh_clicked_signal = Signal()
    workbook_changed_signal = Signal(str)
    file_selection_changed_signal = Signal(str)

    def __init__(self, parent_window):
        super().__init__()
        self.window = parent_window  
        
        now_utc = datetime.now(timezone.utc)
        self.current_utc_hour = now_utc.hour
        self.current_utc_day = now_utc.day
        
        self.is_waiting_new_day = False
        self.wait_new_day_start = None
        
        self.target_folder = ""
        
        self.last_metar_text = ""
        self.metar_version = 1
        
        self.init_ui()
        
        self.monitor_timer = QTimer(self)
        self.monitor_timer.timeout.connect(self.update_target_monitoring_info)
        self.monitor_timer.start(1000)

    def get_svg_icon(self, svg_path_data, color="#a8a8b3", size=16):
        svg_xml = f"""
        <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="{size}" height="{size}">
            <path d="{svg_path_data}" fill="{color}"/>
        </svg>
        """
        renderer = QSvgRenderer(QByteArray(svg_xml.encode('utf-8')))
        pixmap = QPixmap(size, size)
        pixmap.fill(Qt.transparent)
        
        painter = QPainter(pixmap)
        renderer.render(painter)
        painter.end()
        
        return QIcon(pixmap)

    def init_ui(self):
        self.icon_paths = {
            "dashboard": "M19,3H5C3.89,3 3,3.89 3,5V19A2,2 0 0,0 5,21H19A2,2 0 0,0 21,19V5C21,3.89 20.1,3 19,3M19,7.5H5V5H19V7.5M19,12H5V9.5H19V12M19,16.5H5V14H19V16.5M19,19H5V18.5H19V19Z",
            "play": "M8,5V19L19,12L8,5Z",
            "stop": "M18,18H6V6H18V18Z",
            "refresh": "M17.65,6.35C16.2,4.9 14.21,4 12,4A8,8 0 0,0 4,12A8,8 0 0,0 12,20C15.73,20 18.84,17.45 19.73,14H17.65C16.83,16.33 14.61,18 12,18A6,6 0 0,1 6,12A6,6 0 0,1 12,6C13.66,6 15.14,6.69 16.22,7.78L13,11H20V4L17.65,6.35Z",
            "excel": "M14,2H6A2,2 0 0,0 4,4V20A2,2 0 0,0 6,21H18A2,2 0 0,0 20,19V8L14,2M18,19H6V4H13V9H18V19M16,11L14.5,14L16,17H14L13,15L12,15L11,17H9L10.5,14L9,11H11L12,13L13,13L14,11H16Z",
            "time": "M12,20A8,8 0 0,0 20,12A8,8 0 0,0 12,4A8,8 0 0,0 12,20M12,2A10,10 0 0,1 22,12A10,10 0 0,1 12,22A10,10 0 0,1 2,12A10,10 0 0,1 12,2M12.5,7V12.25L17,14.92L16.25,16.15L11,13V7H12.5Z",
            "search": "M9.5,3A6.5,6.5 0 0,1 16,9.5C16,11.11 15.41,12.59 14.44,13.73L14.71,14H15.5L20.5,19L19,20.5L14,15.5V14.71L13.73,14.44C12.59,15.41 11.11,16 9.5,16A6.5,6.5 0 0,1 3,9.5A6.5,6.5 0 0,1 9.5,3M9.5,5A4.5,4.5 0 0,0 5,9.5A4.5,4.5 0 0,0 9.5,14A4.5,4.5 0 0,0 14,9.5A4.5,4.5 0 0,0 9.5,5Z",
            "metar": "M12,3C7.03,3 3,7.03 3,12C3,14.48 4,16.73 5.63,18.36L7.05,16.95C5.78,15.68 5,13.93 5,12C5,8.13 8.13,5 12,5C15.87,5 19,8.13 19,12C19,13.93 18.22,15.68 16.95,16.95L18.36,18.36C20,16.73 21,14.48 21,12C21,7.03 16.97,3 12,3M12,7C9.24,7 7,9.24 7,12C7,13.38 7.56,14.63 8.46,15.54L9.88,14.12C9.33,13.57 9,12.82 9,12C9,10.34 10.34,9 12,9C13.66,9 15,10.34 15,12C15,12.82 14.67,13.57 14.12,14.12L15.54,15.54C16.44,14.63 17,13.38 17,12C17,9.24 14.76,7 12,7M12,11A1,1 0 0,0 11,12A1,1 0 0,0 12,13A1,1 0 0,0 13,12A1,1 0 0,0 12,11Z",
            "terminal": "M20,19H4A2,2 0 0,1 2,17V7A2,2 0 0,1 4,5H20A2,2 0 0,1 22,7V17A2,2 0 0,1 20,19M20,7H4V17H20V7M5,10H11V12H5V10M5,14H8V16H5V14M18,16H12V14H18V16Z",
            "update": "M12,18A6,6 0 0,1 6,12C6,11 6.25,10.03 6.7,9.2L5.24,7.74C4.46,8.97 4,10.43 4,12A8,8 0 0,0 12,20V23L16,19L12,15M12,4V1L8,5L12,9V6A6,6 0 0,1 18,12C18,13 17.75,13.97 17.3,14.8L18.76,16.26C19.54,15.03 20,13.57 20,12A8,8 0 0,0 12,4Z",
            "check": "M21,7L9,19L3.5,13.5L4.91,12.09L9,16.17L19.59,5.59L21,7Z",
            "alert": "M13,14H11V10H13M13,18H11V16H13M1,21H23L12,2L1,21Z",
            "lock": "M12,17A2,2 0 0,0 14,15C14,13.89 13.1,13 12,13A2,2 0 0,0 10,15A2,2 0 0,0 12,17M18,8A2,2 0 0,1 20,10V20A2,2 0 0,1 18,22H6A2,2 0 0,1 4,20V10C4,8.89 4.9,8 6,8H7V6A5,5 0 0,1 12,1A5,5 0 0,1 17,6V8H18M12,3A3,3 0 0,0 9,6V8H15V6A3,3 0 0,0 12,3Z",
            "unlock": "M18,8A2,2 0 0,1 20,10V20A2,2 0 0,1 18,22H6A2,2 0 0,1 4,20V10A2,2 0 0,1 6,8H14V6A2,2 0 0,0 12,4A2,2 0 0,0 10,6H8A4,4 0 0,1 12,2A4,4 0 0,1 16,6V8H18M12,17A2,2 0 0,0 14,15A2,2 0 0,0 12,13A2,2 0 0,0 10,15A2,2 0 0,0 12,17Z",
            "folder": "M10,4H4C2.89,4 2,4.89 2,6V18A2,2 0 0,0 4,20H20A2,2 0 0,0 22,18V8C22,6.89 21.1,6 20,6H12L10,4Z"
        }

        layout = QVBoxLayout(self)
        layout.setContentsMargins(15, 15, 15, 15)
        layout.setSpacing(10)

        style_title = "font-family: 'Segoe UI', Arial; font-weight: bold; font-size: 13px; color: #e1e1e6; background: transparent; border: none;"

        top_cards_layout = QHBoxLayout()
        top_cards_layout.setSpacing(10)

        # ==========================================================
        # CARD 1: PANEL KONTROL UPLOAD
        # ==========================================================
        control_card = QFrame()
        control_card.setStyleSheet("QFrame { background-color: #1a1a1e; border: 1px solid #2e2e36; border-radius: 6px; }")
        control_layout = QVBoxLayout(control_card)
        control_layout.setContentsMargins(14, 12, 14, 12)
        control_layout.setSpacing(10)
        
        header_control = QHBoxLayout()
        header_control.setSpacing(8)
        lbl_icon_control = QLabel()
        lbl_icon_control.setPixmap(self.get_svg_icon(self.icon_paths["dashboard"], "#04d361").pixmap(16, 16))
        lbl_icon_control.setStyleSheet("background: transparent; border: none;")
        lbl_title_control = QLabel("Panel Kontrol Upload")
        lbl_title_control.setStyleSheet(style_title)
        
        self.btn_lock_upload = QPushButton()
        self.btn_lock_upload.setIcon(self.get_svg_icon(self.icon_paths["lock"], "#f75a68"))
        self.btn_lock_upload.setCheckable(True)
        self.btn_lock_upload.setChecked(True)
        self.btn_lock_upload.setCursor(Qt.PointingHandCursor)
        self.btn_lock_upload.setStyleSheet("QPushButton { background: transparent; border: none; padding: 2px; }")
        self.btn_lock_upload.toggled.connect(self.toggle_lock_upload)
        
        header_control.addWidget(lbl_icon_control)
        header_control.addWidget(lbl_title_control)
        header_control.addStretch()
        header_control.addWidget(self.btn_lock_upload)
        control_layout.addLayout(header_control)
        
        row1_control = QHBoxLayout()
        row1_control.setSpacing(8)
        
        self.btn_toggle = QPushButton(" Aktifkan Auto-Upload")
        self.btn_toggle.setIcon(self.get_svg_icon(self.icon_paths["play"], "#ffffff"))
        self.btn_toggle.setCheckable(True)
        self.btn_toggle.setCursor(Qt.PointingHandCursor)
        self.btn_toggle.setEnabled(False)
        self.btn_toggle.setStyleSheet("""
            QPushButton { background-color: #04d361; color: white; font-weight: bold; font-size: 12px; padding: 7px 14px; border-radius: 4px; border: none; text-align: center; }
            QPushButton:hover:!disabled { background-color: #06ea6c; }
            QPushButton:pressed:!disabled { background-color: #039843; }
            QPushButton:disabled { background-color: #2e2e36; color: #7c7c8a; }
        """)
        self.btn_toggle.toggled.connect(self.handle_button_toggle_style)
        
        self.btn_refresh = QPushButton(" Refresh")
        self.btn_refresh.setIcon(self.get_svg_icon(self.icon_paths["refresh"], "#e1e1e6"))
        self.btn_refresh.setCursor(Qt.PointingHandCursor)
        self.btn_refresh.setStyleSheet("""
            QPushButton { background-color: #202024; color: #e1e1e6; font-weight: bold; font-size: 12px; padding: 7px 12px; border-radius: 4px; border: 1px solid #323238; text-align: center; }
            QPushButton:hover { background-color: #29292e; color: #ffffff; border-color: #48484f; }
            QPushButton:pressed { background-color: #121214; }
        """)
        self.btn_refresh.clicked.connect(lambda: self.refresh_clicked_signal.emit())
        
        row1_control.addWidget(self.btn_toggle)
        row1_control.addWidget(self.btn_refresh)
        row1_control.addStretch()
        
        row2_control = QHBoxLayout()
        self.lbl_upload_status = QLabel("Upload: Idle")
        self.lbl_upload_status.setAlignment(Qt.AlignCenter)
        self.lbl_upload_status.setStyleSheet("QLabel { background-color: #202024; color: #7c7c8a; font-weight: bold; font-size: 11px; padding: 7px 14px; border-radius: 4px; border: 1px solid #2e2e36; }")
        row2_control.addWidget(self.lbl_upload_status)
        row2_control.addStretch()
        
        control_layout.addLayout(row1_control)
        control_layout.addLayout(row2_control)
        control_layout.addStretch() 
        top_cards_layout.addWidget(control_card)

        # ==========================================================
        # CARD 2: MONITORING EXCEL
        # ==========================================================
        excel_card = QFrame()
        excel_card.setStyleSheet("QFrame { background-color: #1a1a1e; border: 1px solid #2e2e36; border-radius: 6px; }")
        excel_layout = QVBoxLayout(excel_card)
        excel_layout.setContentsMargins(14, 12, 14, 12)
        excel_layout.setSpacing(10)
        
        header_excel = QHBoxLayout()
        header_excel.setSpacing(8)
        lbl_icon_excel = QLabel()
        lbl_icon_excel.setPixmap(self.get_svg_icon(self.icon_paths["excel"], "#04d361").pixmap(16, 16))
        lbl_icon_excel.setStyleSheet("background: transparent; border: none;")
        lbl_title_excel = QLabel("Monitoring Excel")
        lbl_title_excel.setStyleSheet(style_title)
        
        self.btn_lock_excel = QPushButton()
        self.btn_lock_excel.setIcon(self.get_svg_icon(self.icon_paths["lock"], "#f75a68"))
        self.btn_lock_excel.setCheckable(True)
        self.btn_lock_excel.setChecked(True)
        self.btn_lock_excel.setCursor(Qt.PointingHandCursor)
        self.btn_lock_excel.setStyleSheet("QPushButton { background: transparent; border: none; padding: 2px; }")
        self.btn_lock_excel.toggled.connect(self.toggle_lock_excel)
        
        header_excel.addWidget(lbl_icon_excel)
        header_excel.addWidget(lbl_title_excel)
        header_excel.addStretch()
        header_excel.addWidget(self.btn_lock_excel)
        excel_layout.addLayout(header_excel)

        # --- ROW FOLDER ---
        folder_row = QHBoxLayout()
        self.btn_folder = QPushButton(" Set Folder")
        self.btn_folder.setIcon(self.get_svg_icon(self.icon_paths["folder"], "#ff9f1c"))
        self.btn_folder.setCursor(Qt.PointingHandCursor)
        self.btn_folder.setEnabled(False) 
        self.btn_folder.setStyleSheet("""
            QPushButton { background-color: #202024; color: #ff9f1c; font-weight: bold; font-size: 11px; padding: 6px 10px; border-radius: 4px; border: 1px solid #2e2e36; }
            QPushButton:hover:!disabled { border-color: #ff9f1c; background-color: #2b1d14; }
            QPushButton:disabled { background-color: #1a1a1e; color: #48484f; border-color: #2e2e36; }
        """)
        self.btn_folder.clicked.connect(self.choose_folder)
        
        self.lbl_folder_path = QLabel("Folder: Belum diatur")
        self.lbl_folder_path.setStyleSheet("color: #7c7c8a; font-size: 10px; font-style: italic;")
        
        folder_row.addWidget(self.btn_folder)
        folder_row.addWidget(self.lbl_folder_path)
        folder_row.addStretch()
        excel_layout.addLayout(folder_row)
        
        # --- ROW STATUS EXCEL ---
        row1_excel = QHBoxLayout()
        self.lbl_excel_status = QLabel("Excel: Terputus")
        self.lbl_excel_status.setAlignment(Qt.AlignCenter)
        self.lbl_excel_status.setStyleSheet("QLabel { background-color: #202024; color: #f75a68; font-weight: bold; font-size: 11px; padding: 7px 14px; border-radius: 4px; border: 1px solid #f75a68; }")
        row1_excel.addWidget(self.lbl_excel_status)
        row1_excel.addStretch()
        
        row2_excel = QHBoxLayout()
        self.btn_active_workbook = QPushButton(" Workbook: Mencari...")
        self.btn_active_workbook.setIcon(self.get_svg_icon(self.icon_paths["excel"], "#7c7c8a"))
        self.btn_active_workbook.setCursor(Qt.PointingHandCursor)
        self.btn_active_workbook.setEnabled(False)
        self.btn_active_workbook.setStyleSheet("""
            QPushButton { background-color: #202024; color: #7c7c8a; font-weight: bold; font-size: 11px; padding: 7px 12px; border-radius: 4px; border: 1px solid #2e2e36; text-align: left; }
            QPushButton:hover:!disabled { border-color: #04d361; color: #ffffff; }
            QPushButton:disabled { background-color: #1a1a1e; color: #48484f; border-color: #2e2e36; }
        """)
        self.btn_active_workbook.clicked.connect(self.show_running_workbooks_menu)
        row2_excel.addWidget(self.btn_active_workbook)
        row2_excel.addStretch()
        
        excel_layout.addLayout(row1_excel)
        excel_layout.addLayout(row2_excel)
        excel_layout.addStretch() 
        top_cards_layout.addWidget(excel_card)

        layout.addLayout(top_cards_layout)

        # ==========================================================
        # CARD 3: INFO JAM PENGAMATAN
        # ==========================================================
        info_frame = QFrame()
        info_frame.setStyleSheet("QFrame { background-color: #1a1a1e; border: 1px solid #2e2e36; border-radius: 6px; }")
        info_layout = QHBoxLayout(info_frame)
        info_layout.setContentsMargins(14, 8, 14, 8)
        
        self.lbl_current_time_icon = QLabel()
        self.lbl_current_time_icon.setPixmap(self.get_svg_icon(self.icon_paths["time"], "#a8a8b3").pixmap(14, 14))
        self.lbl_current_time_icon.setStyleSheet("background: transparent; border: none;")
        self.lbl_current_time = QLabel("--:--:-- LT")
        self.lbl_current_time.setStyleSheet("font-family: 'Consolas', Arial; font-size: 12px; color: #a8a8b3; font-weight: bold; border: none; background: transparent;")
        
        v_line = QFrame()
        v_line.setFrameShape(QFrame.VLine)
        v_line.setStyleSheet("background-color: #2e2e36; max-width: 1px; margin: 0 8px; border: none;")
        
        self.lbl_target_hour_icon = QLabel()
        self.lbl_target_hour_icon.setPixmap(self.get_svg_icon(self.icon_paths["search"], "#ff9f1c").pixmap(14, 14))
        self.lbl_target_hour_icon.setStyleSheet("background: transparent; border: none;")
        self.lbl_target_hour = QLabel("Menunggu data...")
        self.lbl_target_hour.setStyleSheet("font-family: 'Segoe UI', Arial; font-size: 12px; color: #ff9f1c; font-weight: bold; border: none; background: transparent;")
        
        info_layout.addWidget(self.lbl_current_time_icon)
        info_layout.addWidget(self.lbl_current_time)
        info_layout.addWidget(v_line)
        info_layout.addWidget(self.lbl_target_hour_icon)
        info_layout.addWidget(self.lbl_target_hour)
        info_layout.addStretch()
        layout.addWidget(info_frame)
        
        # ==========================================================
        # CARD SANDI METAR 
        # ==========================================================
        metar_card = QFrame()
        metar_card.setStyleSheet("QFrame { background-color: #1a1a1e; border: 1px solid #2e2e36; border-radius: 6px; }")
        metar_layout = QVBoxLayout(metar_card)
        metar_layout.setContentsMargins(14, 12, 14, 12)
        metar_layout.setSpacing(10)
        
        header_metar = QHBoxLayout()
        lbl_icon_metar = QLabel()
        lbl_icon_metar.setPixmap(self.get_svg_icon(self.icon_paths["metar"], "#04d361").pixmap(16, 16))
        lbl_icon_metar.setStyleSheet("background: transparent; border: none;")
        lbl_title_metar = QLabel("Sandi METAR Terakhir (GTS Format)")
        lbl_title_metar.setStyleSheet(style_title)
        
        self.metar_badge_container = QFrame()
        self.metar_badge_container.setStyleSheet("QFrame { background-color: #202024; border: 1px solid #2e2e36; border-radius: 4px; }")
        badge_layout = QHBoxLayout(self.metar_badge_container)
        badge_layout.setContentsMargins(8, 4, 8, 4)
        badge_layout.setSpacing(6)
        
        self.lbl_metar_badge_icon = QLabel()
        self.lbl_metar_badge_icon.setPixmap(self.get_svg_icon(self.icon_paths["time"], "#7c7c8a").pixmap(14, 14))
        self.lbl_metar_badge_icon.setStyleSheet("background: transparent; border: none;")
        self.lbl_metar_badge = QLabel("Menunggu Sinkronisasi...")
        self.lbl_metar_badge.setStyleSheet("font-size: 11px; font-weight: bold; color: #7c7c8a; background: transparent; border: none;")
        
        badge_layout.addWidget(self.lbl_metar_badge_icon)
        badge_layout.addWidget(self.lbl_metar_badge)
        
        header_metar.addWidget(lbl_icon_metar)
        header_metar.addWidget(lbl_title_metar)
        header_metar.addStretch()
        header_metar.addWidget(self.metar_badge_container) 
        metar_layout.addLayout(header_metar)
        
        self.txt_metar = QTextEdit()
        self.txt_metar.setReadOnly(True)
        self.txt_metar.setFont(QFont("Consolas", 15, QFont.Bold))
        self.txt_metar.setStyleSheet("""
            QTextEdit { 
                background-color: #09090b; 
                border: 2px solid #1a1a1e; 
                border-radius: 8px; 
                color: #04d361; 
                padding-top: 35px;      
                padding-bottom: 35px; 
                padding-left: 15px;     
                padding-right: 15px;
            }
        """)
        
        self.txt_metar.textChanged.connect(self.handle_metar_text_changed)
        metar_layout.addWidget(self.txt_metar)
        layout.addWidget(metar_card)
        
        # ==========================================================
        # CARD 5: LOG AKTIVITAS
        # ==========================================================
        log_card = QFrame()
        log_card.setStyleSheet("QFrame { background-color: #1a1a1e; border: 1px solid #2e2e36; border-radius: 6px; }")
        log_layout = QVBoxLayout(log_card)
        log_layout.setContentsMargins(14, 12, 14, 12)
        log_layout.setSpacing(8)
        
        header_log = QHBoxLayout()
        lbl_icon_log = QLabel()
        lbl_icon_log.setPixmap(self.get_svg_icon(self.icon_paths["terminal"], "#ff9f1c").pixmap(16, 16))
        lbl_icon_log.setStyleSheet("background: transparent; border: none;")
        lbl_title_log = QLabel("Log Aktivitas Sistem")
        lbl_title_log.setStyleSheet(style_title)
        header_log.addWidget(lbl_icon_log)
        header_log.addWidget(lbl_title_log)
        header_log.addStretch()
        log_layout.addLayout(header_log)
        
        self.txt_log = QTextEdit()
        self.txt_log.setReadOnly(True)
        self.txt_log.setFont(QFont("Consolas", 10))
        self.txt_log.setStyleSheet("QTextEdit { background-color: #09090a; border: 1px solid #202024; border-radius: 4px; color: #c4c4cc; padding: 10px; }")
        log_layout.addWidget(self.txt_log)
        layout.addWidget(log_card)

    def choose_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "Pilih Folder Excel Bulan Ini")
        if folder:
            self.target_folder = os.path.normpath(folder)
            
            display_path = self.target_folder
            if len(display_path) > 35:
                display_path = "..." + display_path[-32:]
                
            self.lbl_folder_path.setText(f"Folder: {display_path}")
            self.lbl_folder_path.setStyleSheet("color: #04d361; font-size: 10px; font-weight: bold;")
            self.txt_log.append(f"<span style='color: #04d361;'>[INFO] Folder keamanan Excel bulan ini diatur ke:<br>{self.target_folder}</span>")

    def toggle_lock_upload(self, checked):
        if checked:
            self.btn_lock_upload.setIcon(self.get_svg_icon(self.icon_paths["lock"], "#f75a68"))
            self.btn_toggle.setEnabled(False)
        else:
            self.btn_lock_upload.setIcon(self.get_svg_icon(self.icon_paths["unlock"], "#04d361"))
            self.btn_toggle.setEnabled(True)

    def toggle_lock_excel(self, checked):
        if checked:
            self.btn_lock_excel.setIcon(self.get_svg_icon(self.icon_paths["lock"], "#f75a68"))
            self.btn_active_workbook.setEnabled(False)
            self.btn_folder.setEnabled(False)
        else:
            self.btn_lock_excel.setIcon(self.get_svg_icon(self.icon_paths["unlock"], "#04d361"))
            self.btn_active_workbook.setEnabled(True)
            self.btn_folder.setEnabled(True)

    def handle_metar_text_changed(self):
        self.txt_metar.blockSignals(True)
        try:
            current_text = self.txt_metar.toPlainText().strip()
            if not current_text:
                return
                
            self.txt_metar.selectAll()
            self.txt_metar.setAlignment(Qt.AlignLeft)
            
            cursor = self.txt_metar.textCursor()
            cursor.clearSelection()
            self.txt_metar.setTextCursor(cursor)
            
            if "GAGAL VALIDASI" in current_text:
                self.lbl_metar_badge.setText("Format Invalid / Ditolak")
                self.lbl_metar_badge.setStyleSheet("font-size: 11px; font-weight: bold; color: #f75a68; background: transparent; border: none;")
                self.lbl_metar_badge_icon.setPixmap(self.get_svg_icon(self.icon_paths["alert"], "#f75a68").pixmap(14, 14))
                self.metar_badge_container.setStyleSheet("QFrame { background-color: #2b1114; border: 1px solid #f75a68; border-radius: 4px; }")
                
                self.txt_metar.setStyleSheet("""
                    QTextEdit { 
                        background-color: #09090b; 
                        border: 2px solid #f75a68; 
                        border-radius: 8px; 
                        color: #f75a68; 
                        padding-top: 35px;      
                        padding-bottom: 35px; 
                        padding-left: 15px;     
                        padding-right: 15px;
                    }
                """)
                return
                
            self.txt_metar.setStyleSheet("""
                QTextEdit { 
                    background-color: #09090b; 
                    border: 2px solid #1a1a1e; 
                    border-radius: 8px; 
                    color: #04d361; 
                    padding-top: 35px;      
                    padding-bottom: 35px; 
                    padding-left: 15px;     
                    padding-right: 15px;
                }
            """)
            
            if not self.last_metar_text:
                self.metar_version = 1
                self.last_metar_text = current_text
                self.lbl_metar_badge.setText(f"Data Stabil (v{self.metar_version})")
                self.lbl_metar_badge.setStyleSheet("font-size: 11px; font-weight: bold; color: #04d361; background: transparent; border: none;")
                self.lbl_metar_badge_icon.setPixmap(self.get_svg_icon(self.icon_paths["check"], "#04d361").pixmap(14, 14))
                self.metar_badge_container.setStyleSheet("QFrame { background-color: #12291d; border: 1px solid #04d361; border-radius: 4px; }")
                
            elif current_text != self.last_metar_text:
                self.metar_version += 1
                self.last_metar_text = current_text
                self.lbl_metar_badge.setText(f"Perubahan Dideteksi! (v{self.metar_version})")
                self.lbl_metar_badge.setStyleSheet("font-size: 11px; font-weight: bold; color: #ff9f1c; background: transparent; border: none;")
                self.lbl_metar_badge_icon.setPixmap(self.get_svg_icon(self.icon_paths["update"], "#ff9f1c").pixmap(14, 14))
                self.metar_badge_container.setStyleSheet("QFrame { background-color: #3b2b14; border: 1px solid #ff9f1c; border-radius: 4px; }")

            else:
                # ==========================================================
                # 🔥 FIX: JIKA SANDI DIPERBAIKI KEMBALI KE KONDISI VALID SEBELUMNYA
                # ==========================================================
                self.lbl_metar_badge.setText(f"Data Valid & Stabil (v{self.metar_version})")
                self.lbl_metar_badge.setStyleSheet("font-size: 11px; font-weight: bold; color: #04d361; background: transparent; border: none;")
                self.lbl_metar_badge_icon.setPixmap(self.get_svg_icon(self.icon_paths["check"], "#04d361").pixmap(14, 14))
                self.metar_badge_container.setStyleSheet("QFrame { background-color: #12291d; border: 1px solid #04d361; border-radius: 4px; }")

        finally:
            self.txt_metar.blockSignals(False)

    def update_target_monitoring_info(self):
        now_local = datetime.now()
        now_utc = datetime.now(timezone.utc)
        self.lbl_current_time.setText(f"{now_local.strftime('%H:%M:%S')} LT")
        self.lbl_target_hour.setText(f"Memantau Data Jam: {str(now_local.hour).zfill(2)}:00 LT ({str(now_utc.hour).zfill(2)}:00 UTC)")
        
        if self.current_utc_day != now_utc.day:
            self.current_utc_day = now_utc.day
            self.is_waiting_new_day = True
            self.wait_new_day_start = now_local
            self.txt_log.append(f"<span style='color: #04d361;'>[INFO] Pergantian Hari UTC (00:00Z). Memulai Protokol Auto-Open Tgl <b>{self.current_utc_day}</b>...</span>")
            
        if self.is_waiting_new_day:
            elapsed = (now_local - self.wait_new_day_start).total_seconds()
            
            if elapsed <= 180:
                sisa_waktu = int(180 - elapsed)
                self.lbl_metar_badge.setText(f"Mencari & Membuka Excel Tgl {self.current_utc_day} ({sisa_waktu}s)")
                self.lbl_metar_badge.setStyleSheet("font-size: 11px; font-weight: bold; color: #ff9f1c; background: transparent; border: none;")
                self.lbl_metar_badge_icon.setPixmap(self.get_svg_icon(self.icon_paths["search"], "#ff9f1c").pixmap(14, 14))
                self.metar_badge_container.setStyleSheet("QFrame { background-color: #3b2b14; border: 1px solid #ff9f1c; border-radius: 4px; }")
                
                if not self.target_folder:
                    self.txt_log.append("<span style='color: #f75a68;'>[GAGAL] Anda belum menyetel 'Folder Bulan Ini'. Fitur buka otomatis dibatalkan.</span>")
                    self.is_waiting_new_day = False
                    return

                pythoncom.CoInitialize()
                try:
                    try:
                        xl = win32com.client.GetActiveObject("Excel.Application")
                    except:
                        xl = win32com.client.Dispatch("Excel.Application")
                        xl.Visible = True

                    target_names = [
                        f"{self.current_utc_day}.xlsx", f"{self.current_utc_day}.xlsm", f"{self.current_utc_day}.xls",
                        f"{self.current_utc_day:02d}.xlsx", f"{self.current_utc_day:02d}.xlsm", f"{self.current_utc_day:02d}.xls"
                    ]
                    
                    target_full_path = None
                    for fname in target_names:
                        test_path = os.path.normpath(os.path.join(self.target_folder, fname))
                        if os.path.exists(test_path):
                            target_full_path = test_path
                            break
                            
                    if target_full_path:
                        is_open = False
                        target_wb = None
                        for wb in xl.Workbooks:
                            try:
                                if os.path.normpath(wb.FullName) == target_full_path:
                                    target_wb = wb
                                    is_open = True
                                    break
                            except: pass
                            
                        if not is_open:
                            self.txt_log.append(f"<span style='color: #ff9f1c;'>[AUTO-OPEN] Membuka file {os.path.basename(target_full_path)}...</span>")
                            target_wb = xl.Workbooks.Open(target_full_path)
                            
                        if target_wb:
                            self.is_waiting_new_day = False
                            self.handle_workbook_selection(target_wb.Name)
                            
                            self.btn_lock_excel.setChecked(True)
                            self.btn_lock_upload.setChecked(True)
                            self.txt_log.append(f"<span style='color: #04d361;'>[SUCCESS] Autopilot Selesai! Excel <b>{target_wb.Name}</b> otomatis terbaca.</span>")

                except Exception as e:
                    pass
                finally:
                    pythoncom.CoUninitialize()
            else:
                self.is_waiting_new_day = False
                self.txt_log.append(f"<span style='color: #f75a68;'>[TIMEOUT] File Excel tgl {self.current_utc_day} tidak ditemukan di folder aktif setelah 3 menit pencarian.</span>")
                self.lbl_metar_badge.setText("Menunggu Sinkronisasi...")
                self.lbl_metar_badge.setStyleSheet("font-size: 11px; font-weight: bold; color: #7c7c8a; background: transparent; border: none;")
                self.lbl_metar_badge_icon.setPixmap(self.get_svg_icon(self.icon_paths["time"], "#7c7c8a").pixmap(14, 14))
                self.metar_badge_container.setStyleSheet("QFrame { background-color: #202024; border: 1px solid #2e2e36; border-radius: 4px; }")

        if self.current_utc_hour != now_utc.hour:
            self.current_utc_hour = now_utc.hour
            self.metar_version = 1
            self.last_metar_text = ""
            
            if not self.is_waiting_new_day:
                self.lbl_metar_badge.setText("Menunggu Data Jam Baru...")
                self.lbl_metar_badge.setStyleSheet("font-size: 11px; font-weight: bold; color: #7c7c8a; background: transparent; border: none;")
                self.lbl_metar_badge_icon.setPixmap(self.get_svg_icon(self.icon_paths["time"], "#7c7c8a").pixmap(14, 14))
                self.metar_badge_container.setStyleSheet("QFrame { background-color: #202024; border: 1px solid #2e2e36; border-radius: 4px; }")
            
            self.txt_metar.blockSignals(True)
            self.txt_metar.clear()
            self.txt_metar.blockSignals(False)

    def show_running_workbooks_menu(self):
        pythoncom.CoInitialize()
        
        menu = QMenu(self)
        menu.setStyleSheet("""
            QMenu { background-color: #202024; color: #e1e1e6; border: 1px solid #29292e; font-weight: bold; padding: 4px; }
            QMenu::item { padding: 5px 18px; border-radius: 4px; }
            QMenu::item:selected { background-color: #04d361; color: #121214; }
        """)
        
        workbooks = []
        try:
            xl = win32com.client.GetActiveObject("Excel.Application")
            for wb in xl.Workbooks:
                try:
                    if self.target_folder:
                        wb_folder_path = os.path.normpath(wb.Path)
                        if wb_folder_path != self.target_folder:
                            continue 
                            
                    workbooks.append(wb.Name)
                except: pass
        except Exception:
            pass
        finally:
            pythoncom.CoUninitialize()

        if not workbooks:
            action = menu.addAction("No active valid Excel")
            action.setEnabled(False)
        else:
            for name in workbooks:
                action = QAction(name, self)
                action.setIcon(self.get_svg_icon(self.icon_paths["excel"], "#e1e1e6"))
                action.triggered.connect(lambda checked=False, name=name: self.handle_workbook_selection(name))
                menu.addAction(action)
                
        self.btn_active_workbook.setMenu(menu)
        menu.exec(self.btn_active_workbook.mapToGlobal(self.btn_active_workbook.rect().bottomLeft()))
        self.btn_active_workbook.setMenu(None) 

    def handle_workbook_selection(self, name):
        self.workbook_changed_signal.emit(name)
        self.file_selection_changed_signal.emit(name)
        self.txt_log.append(f"<span style='color: #ff9f1c;'>[INFO] Mengunci monitoring sistem pada workbook: {name}</span>")

    def set_excel_status_text(self, connected, text, current_workbook_name=None):
        self.lbl_excel_status.setText(f"Excel: {text}")
        
        if current_workbook_name and current_workbook_name != "-":
            self.btn_active_workbook.setText(f" {current_workbook_name}")
            self.btn_active_workbook.setIcon(self.get_svg_icon(self.icon_paths["excel"], "#04d361"))
            self.btn_active_workbook.setStyleSheet("""
                QPushButton { background-color: #202024; color: #04d361; font-weight: bold; font-size: 11px; padding: 7px 12px; border-radius: 4px; border: 1px solid #04d361; text-align: left; }
                QPushButton:hover:!disabled { border-color: #06ea6c; color: #ffffff; }
                QPushButton:disabled { background-color: #1a1a1e; color: #48484f; border-color: #2e2e36; }
            """)
        else:
            self.btn_active_workbook.setText(" Workbook: Terputus/Kosong")
            self.btn_active_workbook.setIcon(self.get_svg_icon(self.icon_paths["excel"], "#7c7c8a"))
            self.btn_active_workbook.setStyleSheet("""
                QPushButton { background-color: #202024; color: #7c7c8a; font-weight: bold; font-size: 11px; padding: 7px 12px; border-radius: 4px; border: 1px solid #2e2e36; text-align: left; }
                QPushButton:hover:!disabled { border-color: #04d361; color: #ffffff; }
                QPushButton:disabled { background-color: #1a1a1e; color: #48484f; border-color: #2e2e36; }
            """)

        if not connected:
            self.lbl_excel_status.setStyleSheet("QLabel { background-color: #202024; color: #f75a68; font-weight: bold; font-size: 11px; padding: 7px 14px; border-radius: 4px; border: 1px solid #f75a68; }")
        elif "⚠️" in text:
            self.lbl_excel_status.setStyleSheet("QLabel { background-color: #202024; color: #ff9f1c; font-weight: bold; font-size: 11px; padding: 7px 14px; border-radius: 4px; border: 1px solid #ff9f1c; }")
        else:
            self.lbl_excel_status.setStyleSheet("QLabel { background-color: #202024; color: #04d361; font-weight: bold; font-size: 11px; padding: 7px 14px; border-radius: 4px; border: 1px solid #04d361; }")

    def handle_button_toggle_style(self, checked):
        if checked:
            self.btn_toggle.setText(" Matikan Auto-Upload")
            self.btn_toggle.setIcon(self.get_svg_icon(self.icon_paths["stop"], "#ffffff"))
            self.btn_toggle.setStyleSheet("""
                QPushButton { background-color: #f75a68; color: white; font-weight: bold; font-size: 12px; padding: 7px 14px; border-radius: 4px; border: none; } 
                QPushButton:hover:!disabled { background-color: #cc4b57; }
                QPushButton:pressed:!disabled { background-color: #a83d47; }
                QPushButton:disabled { background-color: #2e2e36; color: #7c7c8a; }
            """)
            self.lbl_upload_status.setText("Upload: Active (:05-:55)")
            self.lbl_upload_status.setStyleSheet("QLabel { background-color: #202024; color: #04d361; font-weight: bold; font-size: 11px; padding: 7px 14px; border-radius: 4px; border: 1px solid #04d361; }")
        else:
            self.btn_toggle.setText(" Aktifkan Auto-Upload")
            self.btn_toggle.setIcon(self.get_svg_icon(self.icon_paths["play"], "#ffffff"))
            self.btn_toggle.setStyleSheet("""
                QPushButton { background-color: #04d361; color: white; font-weight: bold; font-size: 12px; padding: 7px 14px; border-radius: 4px; border: none; } 
                QPushButton:hover:!disabled { background-color: #06ea6c; }
                QPushButton:pressed:!disabled { background-color: #039843; }
                QPushButton:disabled { background-color: #2e2e36; color: #7c7c8a; }
            """)
            self.lbl_upload_status.setText("Upload: Idle")
            self.lbl_upload_status.setStyleSheet("QLabel { background-color: #202024; color: #7c7c8a; font-weight: bold; font-size: 11px; padding: 7px 14px; border-radius: 4px; border: 1px solid #2e2e36; }")

ExcelView = MonitorView