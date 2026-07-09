import sys
import os
from datetime import datetime
from PySide6.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, 
    QPushButton, QLabel, QGroupBox, QTreeWidget, QTreeWidgetItem, 
    QStackedWidget, QFrame, QGraphicsOpacityEffect
)
from PySide6.QtCore import Slot, Qt, QPropertyAnimation, QEasingCurve, QPoint
from PySide6.QtGui import QFont, QPixmap

# Impor sub-views dari foldernya masing-masing
from ui.views.excel_view import ExcelView
from ui.views.uploader_view import UploaderView
from ui.views.monitor_view import MonitorView
from ui.views.history_view import HistoryView

class MainWindow(QMainWindow):
    def __init__(self, config: dict):
        super().__init__()
        self.config = config
        self.station_name = config.get("excel", {}).get("station", "UNKNOWN")
        
        self._drag_position = QPoint()
        
        self.setWindowFlags(Qt.FramelessWindowHint | Qt.WindowSystemMenuHint)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        
        self.init_ui()
        
    def init_ui(self):
        # 🌟 NAMA APLIKASI KEREN
        self.setWindowTitle(f"KOMET - Otopilot METAR ({self.station_name})")
        self.setMinimumSize(1024, 768)
        
        # --------------------------------------------------
        # STYLESHEET GLOBAL & KONTEN UTAMA
        # --------------------------------------------------
        self.setStyleSheet("""
            QFrame#MainBackground {
                background-color: #0d0e12;
                border-radius: 16px;
            }
            QLabel { 
                color: #e2e8f0; 
                font-family: 'Segoe UI', -apple-system, sans-serif; 
            }
            QGroupBox {
                font-weight: bold; 
                font-size: 13px; 
                border: 1px solid #1e293b;
                border-radius: 10px; 
                background-color: #111827; 
                color: #94a3b8;
                padding-top: 25px; 
                margin-top: 10px;
            }
            QGroupBox::title {
                subcontrol-origin: margin; 
                subcontrol-position: top left;
                left: 15px; 
                padding: 0 5px; 
                top: 2px;
            }
            QLineEdit {
                background-color: #1f2937; 
                border: 1px solid #374151;
                border-radius: 8px; 
                padding: 10px 12px; 
                color: #f3f4f6; 
                font-size: 13px;
            }
            QLineEdit:focus { 
                border: 1px solid #3b82f6; 
            }
            
            QScrollBar:vertical {
                border: none; 
                background: #0d0e12; 
                width: 6px; 
                margin: 0px;
            }
            QScrollBar::handle:vertical {
                background: #1e293b; 
                min-height: 30px; 
                border-radius: 3px;
            }
            QScrollBar::handle:vertical:hover { 
                background: #3b82f6; 
            }
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { 
                border: none; 
                background: none; 
            }
        """)

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        window_layout = QVBoxLayout(central_widget)
        window_layout.setContentsMargins(0, 0, 0, 0)
        
        self.main_bg = QFrame()
        self.main_bg.setObjectName("MainBackground")
        main_layout = QHBoxLayout(self.main_bg)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)
        window_layout.addWidget(self.main_bg)
        
        # --------------------------------------------------
        # PANEL KIRI: SIDEBAR NAVIGASI (DESAIN BARU)
        # --------------------------------------------------
        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(270)
        sidebar.setStyleSheet("""
            QFrame#Sidebar { 
                background-color: #050608; /* Lebih gelap agar kontras */
                border-right: 1px solid #11141a; 
                border-top-left-radius: 16px;
                border-bottom-left-radius: 16px;
            }
            QTreeWidget { 
                background: transparent; 
                border: none; 
                outline: none;
                font-size: 14px; 
                font-family: 'Segoe UI', sans-serif;
            }
            QTreeWidget::item { 
                padding: 12px 18px; 
                border-radius: 10px; 
                margin: 4px 16px; 
                color: #94a3b8; 
                font-weight: 500;
            }
            QTreeWidget::item:hover { 
                background-color: #11151e; 
                color: #f8fafc; 
            }
            QTreeWidget::item:selected { 
                background-color: #2563eb; /* Biru solid modern */
                color: #ffffff; 
                font-weight: 600; 
            }
            QTreeWidget:focus {
                outline: none;
            }
            /* Hilangkan panah tree / indensi sama sekali */
            QTreeWidget::branch {
                background: transparent;
                border: none;
                width: 0px;
            }
        """)
        sidebar_layout = QVBoxLayout(sidebar)
        sidebar_layout.setContentsMargins(0, 24, 0, 24)
        
        # Header Branding
        brand_container = QWidget()
        brand_layout = QHBoxLayout(brand_container)
        brand_layout.setContentsMargins(20, 4, 20, 24)
        brand_layout.setSpacing(14)
        
        self.logo_label = QLabel()
        self.logo_label.setAlignment(Qt.AlignCenter)
        
        logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "assets", "BMKG.png")
        if not os.path.exists(logo_path):
            logo_path = "assets/BMKG.png"

        if os.path.exists(logo_path):
            pixmap = QPixmap(logo_path)
            pixmap = pixmap.scaled(45, 45, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            self.logo_label.setPixmap(pixmap)
            self.logo_label.setStyleSheet("border: none; background: transparent;")
        else:
            self.logo_label.setText("🚀") 
            self.logo_label.setStyleSheet("""
                QLabel {
                    background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #1e1b4b, stop:1 #0f172a);
                    border: 1px solid #1e293b;
                    border-radius: 12px;
                    font-size: 22px;
                    padding: 8px;
                }
            """)
        
        brand_text_layout = QVBoxLayout()
        brand_text_layout.setSpacing(2)
        brand_text_layout.setContentsMargins(0, 0, 0, 0)
        
        lbl_auto_controller = QLabel("METARFLOW APP")
        lbl_auto_controller.setFont(QFont("Segoe UI", 13, QFont.Bold))
        lbl_auto_controller.setStyleSheet("color: #f8fafc; letter-spacing: 0.5px;")
        
        lbl_internal_app = QLabel(f"Stasiun {self.station_name}")
        lbl_internal_app.setFont(QFont("Segoe UI", 9, QFont.Medium))
        lbl_internal_app.setStyleSheet("color: #64748b;")
        
        brand_text_layout.addWidget(lbl_auto_controller)
        brand_text_layout.addWidget(lbl_internal_app)
        
        brand_layout.addWidget(self.logo_label)
        brand_layout.addLayout(brand_text_layout)
        brand_layout.addStretch()
        sidebar_layout.addWidget(brand_container)
        
        separator = QFrame()
        separator.setFrameShape(QFrame.HLine)
        separator.setStyleSheet("background-color: #1e293b; max-height: 1px; margin: 0px 20px 16px 20px;")
        sidebar_layout.addWidget(separator)
        
        cat_label = QLabel("MENU UTAMA")
        cat_label.setFont(QFont("Segoe UI", 8, QFont.Bold))
        cat_label.setStyleSheet("color: #475569; letter-spacing: 1.5px; margin-left: 24px; margin-bottom: 8px;")
        sidebar_layout.addWidget(cat_label)
        
        self.nav_tree = QTreeWidget()
        self.nav_tree.setHeaderHidden(True)
        self.nav_tree.setIndentation(0) # <-- Indensi dinolkan agar menu rata kiri (rapi)
        sidebar_layout.addWidget(self.nav_tree)
        sidebar_layout.addStretch()
        main_layout.addWidget(sidebar)
        
        # --------------------------------------------------
        # PANEL KANAN: KONTEN UTAMA & TITLEBAR
        # --------------------------------------------------
        right_container = QWidget()
        right_layout = QVBoxLayout(right_container)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(0)
        
        self.titlebar = QFrame()
        self.titlebar.setFixedHeight(50)
        self.titlebar.setStyleSheet("""
            QFrame { 
                background-color: #0d0e12; 
                border-bottom: 1px solid #11151e; 
                border-top-right-radius: 16px;
            }
        """)
        titlebar_layout = QHBoxLayout(self.titlebar)
        titlebar_layout.setContentsMargins(24, 0, 24, 0)
        
        left_spacer = QWidget()
        left_spacer.setFixedWidth(70)
        titlebar_layout.addWidget(left_spacer)
        
        self.lbl_titlebar_text = QLabel("Kirim Otomatis METAR")
        self.lbl_titlebar_text.setAlignment(Qt.AlignCenter)
        self.lbl_titlebar_text.setFont(QFont("Segoe UI", 11, QFont.Bold))
        self.lbl_titlebar_text.setStyleSheet("color: #94a3b8; letter-spacing: 0.5px;")
        titlebar_layout.addWidget(self.lbl_titlebar_text, stretch=1)
        
        mac_buttons_widget = QWidget()
        mac_buttons_widget.setFixedWidth(70)
        mac_buttons_layout = QHBoxLayout(mac_buttons_widget)
        mac_buttons_layout.setContentsMargins(0, 0, 0, 0)
        mac_buttons_layout.setSpacing(8)
        mac_buttons_layout.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        
        self.btn_minimize = QPushButton()
        self.btn_fullscreen = QPushButton()
        self.btn_close = QPushButton()
        
        for btn in [self.btn_minimize, self.btn_fullscreen, self.btn_close]:
            btn.setFixedSize(13, 13)
            btn.setCursor(Qt.PointingHandCursor)
            
        self.btn_minimize.setStyleSheet("QPushButton { background-color: #fbbf24; border-radius: 6px; border: none; } QPushButton:hover { background-color: #f59e0b; }")
        self.btn_fullscreen.setStyleSheet("QPushButton { background-color: #34d399; border-radius: 6px; border: none; } QPushButton:hover { background-color: #10b981; }")
        self.btn_close.setStyleSheet("QPushButton { background-color: #f87171; border-radius: 6px; border: none; } QPushButton:hover { background-color: #ef4444; }")
        
        mac_buttons_layout.addWidget(self.btn_minimize)
        mac_buttons_layout.addWidget(self.btn_fullscreen)
        mac_buttons_layout.addWidget(self.btn_close)
        
        titlebar_layout.addWidget(mac_buttons_widget)
        right_layout.addWidget(self.titlebar)
        
        # --------------------------------------------------
        # WADAH STACK (HALAMAN)
        # --------------------------------------------------
        self.content_stack = QStackedWidget()
        self.content_stack.setStyleSheet("""
            QStackedWidget { 
                background-color: #0d0e12; 
                padding: 16px; 
                border-bottom-right-radius: 16px;
            }
        """)
        
        self.page_monitor = MonitorView(self)
        self.page_config_uploader = UploaderView(self.config)
        self.page_config_excel = ExcelView(self.config)
        self.page_history = HistoryView(self.config) 
        
        # =========================================================
        # 🔥 FITUR BARU: MENU RATA (FLAT) DENGAN IKON EMOJI KEREN
        # =========================================================
        item_monitor = self.add_sidebar_item(" 🖥️   Monitor Utama", self.page_monitor)
        self.add_sidebar_item(" 📊   Sumber Excel", self.page_config_excel)
        self.add_sidebar_item(" ☁️   Portal Upload", self.page_config_uploader)
        self.add_sidebar_item(" 🗃️   Riwayat Data", self.page_history)
        
        self.nav_tree.setCurrentItem(item_monitor)
        
        right_layout.addWidget(self.content_stack)
        main_layout.addWidget(right_container)
        
        self.nav_tree.itemClicked.connect(self.switch_page_by_tree)
        self.btn_close.clicked.connect(self.close)
        self.btn_minimize.clicked.connect(self.showMinimized)
        self.btn_fullscreen.clicked.connect(self.toggle_maximize_window)

        self.btn_toggle = self.page_monitor.btn_toggle
        self.lbl_excel_status = getattr(self.page_monitor, 'lbl_excel_status', None)
        self.lbl_upload_status = getattr(self.page_monitor, 'lbl_upload_status', None)
        self.input_excel_path = getattr(self.page_config_excel, 'input_excel_path', None)
        self.input_station = getattr(self.page_config_excel, 'input_station', None)
        self.input_reader_mode = getattr(self.page_config_excel, 'input_reader_mode', None)
        self.input_file_name = getattr(self.page_config_excel, 'combo_file_name', None)

    def add_sidebar_item(self, menu_title: str, widget_instance: QWidget) -> QTreeWidgetItem:
        # Menghapus sistem hierarki, semua menu sekarang setara di root tree
        new_index = self.content_stack.count()
        self.content_stack.addWidget(widget_instance)
        
        item = QTreeWidgetItem(self.nav_tree)
        item.setText(0, menu_title)
        item.setData(0, Qt.UserRole, new_index)
        return item

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._drag_position = event.globalPosition().toPoint() - self.frameGeometry().topLeft()
            event.accept()

    def mouseMoveEvent(self, event):
        if event.buttons() == Qt.LeftButton:
            self.move(event.globalPosition().toPoint() - self._drag_position)
            event.accept()

    def toggle_maximize_window(self):
        if self.isMaximized():
            self.showNormal()
            self.main_bg.setStyleSheet("QFrame#MainBackground { background-color: #0d0e12; border-radius: 16px; }")
        else:
            self.showMaximized()
            self.main_bg.setStyleSheet("QFrame#MainBackground { background-color: #0d0e12; border-radius: 0px; }")

    def switch_page_by_tree(self, item, column):
        page_index = item.data(0, Qt.UserRole)
        if page_index is not None:
            target_widget = self.content_stack.widget(page_index)
            if isinstance(target_widget, HistoryView):
                target_widget.load_data()
            self.switch_page_with_animation(page_index)

    def switch_page_with_animation(self, index):
        target_widget = self.content_stack.widget(index)
        
        opacity_effect = QGraphicsOpacityEffect(target_widget)
        target_widget.setGraphicsEffect(opacity_effect)
        self.content_stack.setCurrentIndex(index)
        
        target_widget.update()
        
        self.animation = QPropertyAnimation(opacity_effect, b"opacity")
        self.animation.setDuration(150)
        self.animation.setStartValue(0.0)
        self.animation.setEndValue(1.0)
        self.animation.setEasingCurve(QEasingCurve.OutQuad)
        self.animation.start()

    @Slot(str)
    def log_message(self, message: str):
        timestamp = datetime.now().strftime("%H:%M:%S")
        if hasattr(self.page_monitor, 'txt_log') and self.page_monitor.txt_log:
            self.page_monitor.txt_log.append(
                f"<span style='color: #475569;'>[{timestamp}]</span> <span style='color: #e2e8f0;'>{message}</span>"
            )

    @Slot(bool, str)
    def update_excel_status(self, is_connected: bool, status_text: str):
        if hasattr(self, 'lbl_excel_status') and self.lbl_excel_status:
            self.lbl_excel_status.setText(f"Excel: {status_text}")
            if is_connected:
                self.lbl_excel_status.setStyleSheet("color: #10b981; font-weight: bold; font-family: 'Segoe UI';")
            else:
                self.lbl_excel_status.setStyleSheet("color: #ef4444; font-weight: bold; font-family: 'Segoe UI';")

    @Slot(str)
    def update_metar_display(self, metar_text: str):
        if hasattr(self.page_monitor, 'txt_metar') and self.page_monitor.txt_metar:
            self.page_monitor.txt_metar.setPlainText(metar_text)