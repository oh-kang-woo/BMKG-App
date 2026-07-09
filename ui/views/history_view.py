import sqlite3
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QTableWidget, 
                               QTableWidgetItem, QHeaderView, QLabel, QPushButton, 
                               QSplitter, QFileDialog, QMessageBox, QInputDialog, 
                               QTabWidget, QStyle, QTreeWidget, QTreeWidgetItem, QFrame)
from PySide6.QtCore import Qt, QByteArray
from PySide6.QtGui import QColor, QFont, QIcon, QPixmap, QPainter
from PySide6.QtSvg import QSvgRenderer

class HistoryView(QWidget):
    def __init__(self, config: dict):
        super().__init__()
        self.config = config
        self.db_path = self.config.get("database", {}).get("path", "metar_history.sqlite3")
        
        self.setFont(QFont("Segoe UI", 10))
        self.init_ui()

    def get_svg_icon(self, svg_path_data, color="#a8a8b3", size=16):
        """Menghasilkan QIcon Vektor Premium secara instan dari data SVG"""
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
            "refresh": "M17.65,6.35C16.2,4.9 14.21,4 12,4A8,8 0 0,0 4,12A8,8 0 0,0 12,20C15.73,20 18.84,17.45 19.73,14H17.65C16.83,16.33 14.61,18 12,18A6,6 0 0,1 6,12A6,6 0 0,1 12,6C13.66,6 15.14,6.69 16.22,7.78L13,11H20V4L17.65,6.35Z",
            "download": "M5,20H19V18H5V20M19,9H15V3H9V9H5L12,16L19,9Z",
            "clock": "M12,20A8,8 0 0,0 20,12A8,8 0 0,0 12,4A8,8 0 0,0 12,20M12,2A10,10 0 0,1 22,12A10,10 0 0,1 12,22A10,10 0 0,1 2,12A10,10 0 0,1 12,2M12.5,7V12.25L17,14.92L16.25,16.15L11,13V7H12.5Z",
            "excel": "M14,2H6A2,2 0 0,0 4,4V20A2,2 0 0,0 6,21H18A2,2 0 0,0 20,19V8L14,2M18,19H6V4H13V9H18V19M16,11L14.5,14L16,17H14L13,15L12,15L11,17H9L10.5,14L9,11H11L12,13L13,13L14,11H16Z"
        }

        self.setStyleSheet("background-color: #121214;") 
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(15, 15, 15, 15)
        main_layout.setSpacing(15)
        
        # --- TOP HEADER BAR ---
        top_bar = QHBoxLayout()
        header_label = QLabel("Log & Riwayat Sandi METAR")
        header_label.setStyleSheet("font-family: 'Segoe UI', Arial; font-size: 16px; font-weight: bold; color: #e1e1e6; letter-spacing: 0.5px;")
        
        btn_style_outline = """
            QPushButton { background-color: #202024; border: 1px solid #323238; color: #e1e1e6; border-radius: 4px; padding: 7px 14px; font-weight: bold; font-size: 12px; }
            QPushButton:hover { background-color: #29292e; color: #ffffff; border-color: #48484f; }
            QPushButton:pressed { background-color: #121214; }
        """
        btn_style_primary = """
            QPushButton { background-color: #2563eb; border: none; color: #ffffff; border-radius: 4px; padding: 7px 14px; font-weight: bold; font-size: 12px; }
            QPushButton:hover { background-color: #3b82f6; }
            QPushButton:pressed { background-color: #1d4ed8; }
        """
        btn_style_success = """
            QPushButton { background-color: #04d361; border: none; color: #121214; border-radius: 4px; padding: 7px 14px; font-weight: bold; font-size: 12px; }
            QPushButton:hover { background-color: #06ea6c; }
            QPushButton:pressed { background-color: #039843; }
        """

        self.btn_refresh = QPushButton(" Segarkan")
        self.btn_refresh.setIcon(self.get_svg_icon(self.icon_paths["refresh"], "#e1e1e6"))
        self.btn_refresh.setCursor(Qt.PointingHandCursor)
        self.btn_refresh.setStyleSheet(btn_style_outline)
        self.btn_refresh.clicked.connect(self.load_data)

        self.btn_export_utc = QPushButton(" Unduh Excel (Per UTC)")
        self.btn_export_utc.setIcon(self.get_svg_icon(self.icon_paths["download"], "#121214"))
        self.btn_export_utc.setCursor(Qt.PointingHandCursor)
        self.btn_export_utc.setStyleSheet(btn_style_success)
        self.btn_export_utc.clicked.connect(self.export_all_to_excel)

        self.btn_export_excel = QPushButton(" Unduh Excel (Per File)")
        self.btn_export_excel.setIcon(self.get_svg_icon(self.icon_paths["download"], "#ffffff"))
        self.btn_export_excel.setCursor(Qt.PointingHandCursor)
        self.btn_export_excel.setStyleSheet(btn_style_primary)
        self.btn_export_excel.clicked.connect(self.export_by_excel_to_excel)
        
        top_bar.addWidget(header_label)
        top_bar.addStretch()
        top_bar.addWidget(self.btn_export_excel)
        top_bar.addWidget(self.btn_export_utc)   
        top_bar.addWidget(self.btn_refresh)
        main_layout.addLayout(top_bar)

        # --- CONTAINER STYLES ---
        table_style = """
            QTableWidget { background-color: #1a1a1e; border: 1px solid #2e2e36; border-radius: 6px; color: #e1e1e6; font-size: 13px; outline: none; }
            QTableWidget::item { padding: 8px 10px; border-bottom: 1px solid #2e2e36; }
            QTableWidget::item:selected { background-color: #2e2e36; color: #04d361; font-weight: bold; }
            QHeaderView::section { background-color: #202024; color: #7c7c8a; padding: 10px; font-weight: bold; font-size: 11px; border: none; border-bottom: 2px solid #2e2e36; text-transform: uppercase; }
        """
        tree_style = """
            QTreeWidget { background-color: #1a1a1e; border: 1px solid #2e2e36; border-radius: 6px; color: #e1e1e6; font-size: 13px; outline: none; }
            QTreeWidget::item { padding: 8px 6px; border-bottom: 1px solid #202024; }
            QTreeWidget::item:selected { background-color: #2e2e36; color: #04d361; font-weight: bold; }
            QTreeWidget::branch { background-color: transparent; }
            QHeaderView::section { background-color: #202024; color: #7c7c8a; padding: 10px; font-weight: bold; font-size: 11px; border: none; border-bottom: 2px solid #2e2e36; text-transform: uppercase; }
        """

        self.tabs = QTabWidget()
        self.tabs.setStyleSheet("""
            QTabWidget::pane { border: none; background-color: transparent; margin-top: 5px; }
            QTabBar::tab { background-color: transparent; color: #7c7c8a; padding: 8px 16px; font-weight: bold; font-size: 13px; border-bottom: 3px solid transparent; margin-right: 10px; }
            QTabBar::tab:selected { color: #04d361; border-bottom: 3px solid #04d361; }
            QTabBar::tab:hover:!selected { color: #e1e1e6; border-bottom: 3px solid #323238; }
        """)
        
        splitter_style = "QSplitter::handle { background-color: transparent; width: 12px; }"

        # =========================================================
        # TAB 1: BERDASARKAN JAM UTC
        # =========================================================
        self.tab_utc = QWidget()
        layout_utc = QVBoxLayout(self.tab_utc)
        layout_utc.setContentsMargins(0, 5, 0, 0)
        splitter_utc = QSplitter(Qt.Horizontal)
        splitter_utc.setStyleSheet(splitter_style)
        
        self.table_jam = QTableWidget()
        self.table_jam.setColumnCount(2)
        self.table_jam.setHorizontalHeaderLabels(["Jam Target (UTC)", "Total Versi"])
        self.table_jam.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table_jam.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table_jam.setSelectionBehavior(QTableWidget.SelectRows)
        self.table_jam.setSelectionMode(QTableWidget.SingleSelection)
        self.table_jam.setShowGrid(False)
        self.table_jam.setStyleSheet(table_style)
        self.table_jam.verticalHeader().setVisible(False)
        self.table_jam.itemSelectionChanged.connect(self.show_utc_details)
        splitter_utc.addWidget(self.table_jam)

        self.table_detail_utc = QTableWidget()
        self.table_detail_utc.setColumnCount(5)
        self.table_detail_utc.setHorizontalHeaderLabels(["Versi Data", "Waktu Deteksi", "Sumber File", "Sandi METAR", "Status"])
        self.table_detail_utc.horizontalHeader().setSectionResizeMode(0, QHeaderView.Interactive) 
        self.table_detail_utc.horizontalHeader().setSectionResizeMode(1, QHeaderView.Interactive) 
        self.table_detail_utc.horizontalHeader().setSectionResizeMode(2, QHeaderView.Interactive) 
        self.table_detail_utc.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)     
        self.table_detail_utc.horizontalHeader().setSectionResizeMode(4, QHeaderView.Interactive) 
        self.table_detail_utc.setColumnWidth(0, 105)  
        self.table_detail_utc.setColumnWidth(1, 140)  
        self.table_detail_utc.setColumnWidth(2, 160)  
        self.table_detail_utc.setColumnWidth(4, 95)   
        self.table_detail_utc.setSelectionBehavior(QTableWidget.SelectRows)
        self.table_detail_utc.setShowGrid(False)
        self.table_detail_utc.setStyleSheet(table_style)
        self.table_detail_utc.setWordWrap(True) 
        self.table_detail_utc.verticalHeader().setVisible(False)
        splitter_utc.addWidget(self.table_detail_utc)
        splitter_utc.setSizes([320, 880])
        layout_utc.addWidget(splitter_utc)
        
        self.tabs.addTab(self.tab_utc, self.get_svg_icon(self.icon_paths["clock"], "#7c7c8a"), " Riwayat Per Jam UTC")

        # =========================================================
        # TAB 2: BERDASARKAN FILE EXCEL
        # =========================================================
        self.tab_excel = QWidget()
        layout_excel = QVBoxLayout(self.tab_excel)
        layout_excel.setContentsMargins(0, 5, 0, 0)
        splitter_excel = QSplitter(Qt.Horizontal)
        splitter_excel.setStyleSheet(splitter_style)
        
        self.table_list_excel = QTableWidget()
        self.table_list_excel.setColumnCount(2)
        self.table_list_excel.setHorizontalHeaderLabels(["Nama File Excel", "Data"])
        self.table_list_excel.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table_list_excel.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table_list_excel.setSelectionBehavior(QTableWidget.SelectRows)
        self.table_list_excel.setSelectionMode(QTableWidget.SingleSelection)
        self.table_list_excel.setShowGrid(False)
        self.table_list_excel.setStyleSheet(table_style)
        self.table_list_excel.verticalHeader().setVisible(False)
        self.table_list_excel.itemSelectionChanged.connect(self.show_excel_details)
        splitter_excel.addWidget(self.table_list_excel)

        self.tree_detail_excel = QTreeWidget()
        self.tree_detail_excel.setColumnCount(5)
        self.tree_detail_excel.setHeaderLabels(["Jam UTC", "Hierarki Versi", "Waktu Deteksi", "Sandi METAR", "Status"])
        self.tree_detail_excel.header().setSectionResizeMode(0, QHeaderView.Interactive)
        self.tree_detail_excel.header().setSectionResizeMode(1, QHeaderView.Interactive)
        self.tree_detail_excel.header().setSectionResizeMode(2, QHeaderView.Interactive)
        self.tree_detail_excel.header().setSectionResizeMode(3, QHeaderView.Stretch) 
        self.tree_detail_excel.header().setSectionResizeMode(4, QHeaderView.Interactive)
        self.tree_detail_excel.setColumnWidth(0, 160)
        self.tree_detail_excel.setColumnWidth(1, 110)
        self.tree_detail_excel.setColumnWidth(2, 140)
        self.tree_detail_excel.setColumnWidth(4, 95)
        self.tree_detail_excel.setSelectionBehavior(QTreeWidget.SelectRows)
        self.tree_detail_excel.setStyleSheet(tree_style)
        self.tree_detail_excel.setWordWrap(True)
        self.tree_detail_excel.setUniformRowHeights(False) 
        self.tree_detail_excel.setVerticalScrollMode(QTreeWidget.ScrollPerPixel)
        self.tree_detail_excel.setIndentation(15) 
        self.tree_detail_excel.setRootIsDecorated(True)
        splitter_excel.addWidget(self.tree_detail_excel)
        splitter_excel.setSizes([320, 880])
        layout_excel.addWidget(splitter_excel)
        
        self.tabs.addTab(self.tab_excel, self.get_svg_icon(self.icon_paths["excel"], "#7c7c8a"), " Riwayat Per File Excel")
        main_layout.addWidget(self.tabs)
        self.load_data()

    def format_status_item(self, is_uploaded):
        if is_uploaded == 1:
            item = QTableWidgetItem("TERKIRIM")
            item.setForeground(QColor("#04d361")) 
            font = item.font(); font.setBold(True); item.setFont(font)
        else:
            item = QTableWidgetItem("Draft")
            item.setForeground(QColor("#7c7c8a")) 
        item.setTextAlignment(Qt.AlignCenter)
        return item

    def apply_tree_status(self, item, col_idx, is_uploaded):
        if is_uploaded == 1:
            item.setText(col_idx, "TERKIRIM")
            item.setForeground(col_idx, QColor("#04d361"))
            font = item.font(col_idx); font.setBold(True); item.setFont(col_idx, font)
        else:
            item.setText(col_idx, "Draft")
            item.setForeground(col_idx, QColor("#7c7c8a"))
        item.setTextAlignment(col_idx, Qt.AlignCenter)

    def load_data(self):
        self.table_jam.setRowCount(0)
        self.table_detail_utc.setRowCount(0)
        self.table_list_excel.setRowCount(0)
        self.tree_detail_excel.clear()
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            cursor.execute("SELECT tanggal_jam_utc, COUNT(versi_ke) FROM metar_version_history GROUP BY tanggal_jam_utc ORDER BY tanggal_jam_utc DESC")
            for row_idx, (jam_utc, total_versi) in enumerate(cursor.fetchall()):
                self.table_jam.insertRow(row_idx)
                self.table_jam.setItem(row_idx, 0, QTableWidgetItem(f"  {jam_utc}"))
                it = QTableWidgetItem(f"{total_versi} Versi"); it.setTextAlignment(Qt.AlignCenter); it.setForeground(QColor("#7c7c8a"))
                self.table_jam.setItem(row_idx, 1, it)

            cursor.execute("SELECT nama_file_excel, COUNT(id) FROM metar_version_history WHERE nama_file_excel IS NOT NULL AND nama_file_excel != 'Tidak Diketahui' GROUP BY nama_file_excel ORDER BY nama_file_excel ASC")
            for row_idx, (nama_excel, total_data) in enumerate(cursor.fetchall()):
                self.table_list_excel.insertRow(row_idx)
                self.table_list_excel.setItem(row_idx, 0, QTableWidgetItem(f"  {nama_excel}"))
                it_ex = QTableWidgetItem(f"{total_data} Item"); it_ex.setTextAlignment(Qt.AlignCenter); it_ex.setForeground(QColor("#7c7c8a"))
                self.table_list_excel.setItem(row_idx, 1, it_ex)
            conn.close()
        except Exception: pass

    def show_utc_details(self):
        self.table_detail_utc.setRowCount(0)
        selected_items = self.table_jam.selectedItems()
        if not selected_items: return
        jam_utc_terpilih = selected_items[0].text().strip()
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            cursor.execute("SELECT versi_ke, waktu_lokal_dibuat, nama_file_excel, kode_metar, is_uploaded FROM metar_version_history WHERE tanggal_jam_utc = ? ORDER BY versi_ke DESC", (jam_utc_terpilih,))
            for row_idx, (versi, waktu, nama_file, kode, is_uploaded) in enumerate(cursor.fetchall()):
                nama_file = nama_file if nama_file else "-"
                self.table_detail_utc.insertRow(row_idx)
                if row_idx == 0:
                    item_versi = QTableWidgetItem(f"v{versi} (Terakhir)")
                    item_versi.setForeground(QColor("#04d361"))
                    f = item_versi.font(); f.setBold(True); item_versi.setFont(f)
                    color_metar = QColor("#04d361")
                else:
                    item_versi = QTableWidgetItem(f"v{versi} (Cabang)")
                    item_versi.setForeground(QColor("#7c7c8a"))
                    color_metar = QColor("#ff9f1c")
                item_waktu = QTableWidgetItem(str(waktu))
                item_file = QTableWidgetItem(str(nama_file))
                item_status = self.format_status_item(is_uploaded)
                item_kode = QTableWidgetItem("\n" + str(kode) + "\n")
                item_kode.setTextAlignment(Qt.AlignVCenter | Qt.AlignLeft)
                item_kode.setFont(QFont("Consolas", 11, QFont.Bold))
                item_kode.setForeground(color_metar)
                item_versi.setTextAlignment(Qt.AlignCenter)
                item_waktu.setTextAlignment(Qt.AlignCenter)
                item_file.setTextAlignment(Qt.AlignCenter)
                self.table_detail_utc.setItem(row_idx, 0, item_versi)
                self.table_detail_utc.setItem(row_idx, 1, item_waktu)
                self.table_detail_utc.setItem(row_idx, 2, item_file)
                self.table_detail_utc.setItem(row_idx, 3, item_kode)
                self.table_detail_utc.setItem(row_idx, 4, item_status)
            self.table_detail_utc.resizeRowsToContents()
            conn.close()
        except Exception: pass

    def show_excel_details(self):
        self.tree_detail_excel.clear()
        selected_items = self.table_list_excel.selectedItems()
        if not selected_items: return
        excel_terpilih = selected_items[0].text().strip()
        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            cursor.execute("SELECT tanggal_jam_utc, versi_ke, waktu_lokal_dibuat, kode_metar, is_uploaded FROM metar_version_history WHERE nama_file_excel = ? ORDER BY tanggal_jam_utc DESC, versi_ke DESC", (excel_terpilih,))
            grouped_records = {}
            for row in cursor.fetchall():
                jam_utc = row[0]
                if jam_utc not in grouped_records: grouped_records[jam_utc] = []
                grouped_records[jam_utc].append(row)
            is_alt_color = False
            for jam_utc, versions in grouped_records.items():
                is_alt_color = not is_alt_color
                bg_color = QColor("#1a1a1e") if is_alt_color else QColor("#121214")
                latest_data = versions[0]
                _, versi, waktu, kode, is_uploaded = latest_data
                parent_item = QTreeWidgetItem(self.tree_detail_excel)
                parent_item.setText(0, f"{jam_utc} ({len(versions)} Versi)" if len(versions) > 1 else jam_utc)
                parent_item.setText(1, f"v{versi} (Terakhir)")
                parent_item.setText(2, str(waktu))
                parent_item.setText(3, "\n" + str(kode) + "\n")
                parent_item.setFont(3, QFont("Consolas", 11, QFont.Bold))
                parent_item.setForeground(3, QColor("#04d361"))
                self.apply_tree_status(parent_item, 4, is_uploaded)
                for col in range(5):
                    parent_item.setBackground(col, bg_color)
                    if col < 3: parent_item.setTextAlignment(col, Qt.AlignCenter)
                    elif col == 3: parent_item.setTextAlignment(col, Qt.AlignVCenter | Qt.AlignLeft)
                for old_data in versions[1:]:
                    child_item = QTreeWidgetItem(parent_item)
                    _, c_ver, c_waktu, c_kode, c_up = old_data
                    child_item.setText(0, " ↳ Cabang History")
                    child_item.setText(1, f"v{c_ver}")
                    child_item.setText(2, str(c_waktu))
                    child_item.setText(3, "\n" + str(c_kode) + "\n")
                    child_item.setFont(3, QFont("Consolas", 10))
                    child_item.setForeground(3, QColor("#ff9f1c"))
                    self.apply_tree_status(child_item, 4, c_up)
                    child_bg = QColor("#121214") if is_alt_color else QColor("#09090a")
                    for col in range(5):
                        child_item.setBackground(col, child_bg)
                        if col < 3: child_item.setTextAlignment(col, Qt.AlignCenter)
                        elif col == 3: child_item.setTextAlignment(col, Qt.AlignVCenter | Qt.AlignLeft)
            self.tree_detail_excel.expandAll()
            conn.close()
        except Exception: pass

    # =========================================================
    # REVISI PERBAIKAN: ANTI-TABRAKAN & PELEBARAN KOLOM MAKSIMAL
    # =========================================================
    def export_all_to_excel(self):
        """Mengekspor seluruh riwayat terkelompok per UTC ke Excel formal tanpa tabrakan teks"""
        file_path, _ = QFileDialog.getSaveFileName(self, "Simpan Riwayat METAR (Excel)", "Rekap_Berdasarkan_UTC.xlsx", "Excel Files (*.xlsx)")
        if not file_path: return
        
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            from openpyxl.utils import get_column_letter
        except ImportError:
            QMessageBox.critical(self, "Modul Tidak Ditemukan", "Modul 'openpyxl' diperlukan.\nSilakan jalankan di CMD/Terminal:\npip install openpyxl")
            return

        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            cursor.execute("SELECT DISTINCT tanggal_jam_utc FROM metar_version_history ORDER BY tanggal_jam_utc DESC")
            utc_list = cursor.fetchall()
            
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Rekap Per Jam UTC"
            ws.views.sheetView[0].showGridLines = True # Memastikan garis grid tegas terpampang
            
            # Pengaturan Palet Desain
            font_title = Font(name="Segoe UI", size=14, bold=True, color="1F4E78")
            font_header = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
            fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            
            font_latest = Font(name="Segoe UI", size=10, bold=True, color="1E4620")
            fill_latest = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid") # Hijau Lembut (Terakhir)
            
            font_branch = Font(name="Segoe UI", size=10, color="595959")
            fill_branch = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid") # Abu-abu Terang (Cabang)
            
            align_center = Alignment(horizontal="center", vertical="center")
            # FIX: wrap_text diubah ke False agar teks lurus panjang sempurna tanpa terlipat & menabrak sel lain
            align_left = Alignment(horizontal="left", vertical="center", wrap_text=False) 
            border_thin = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))
            
            # Judul Dokumen
            ws.merge_cells("A1:F1")
            ws["A1"] = "REKAP RIWAYAT DATA METAR AUTOMATION (BERDASARKAN TARGET UTC)"
            ws["A1"].font = font_title
            ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[1].height = 30
            ws.append([]) 
            
            # Baris Kepala Kolom
            headers = ["Jam Target (UTC)", "Hierarki Versi", "Waktu Lokal Deteksi", "Sumber File Excel", "Sandi METAR", "Status Pengiriman"]
            ws.append(headers)
            ws.row_dimensions[3].height = 25
            for col_idx in range(1, 7):
                cell = ws.cell(row=3, column=col_idx)
                cell.font = font_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_thin
                
            # Proses Pengisian Data
            current_row = 4
            for (jam_utc,) in utc_list:
                cursor.execute("SELECT versi_ke, waktu_lokal_dibuat, kode_metar, nama_file_excel, is_uploaded FROM metar_version_history WHERE tanggal_jam_utc = ? ORDER BY versi_ke DESC", (jam_utc,))
                versions = cursor.fetchall()
                
                for idx, (versi, waktu, kode, file_excel, is_uploaded) in enumerate(versions):
                    status_upload = "TERKIRIM" if is_uploaded == 1 else "Draft"
                    file_excel = file_excel if file_excel else "-"
                    clean_kode = str(kode).strip().replace('\n', ' ').replace('\r', '') # Bersihkan dari breakline liar
                    
                    if idx == 0:
                        hierarchy = f"v{versi} (Terakhir)"
                        row_font, row_fill = font_latest, fill_latest
                    else:
                        hierarchy = f"v{versi} (Cabang)"
                        row_font, row_fill = font_branch, fill_branch
                        
                    ws.append([jam_utc, hierarchy, str(waktu), str(file_excel), clean_kode, status_upload])
                    
                    # FIX: Berikan kelonggaran tinggi baris otomatis yang dinamis tanpa mengunci tinggi ketat
                    ws.row_dimensions[current_row].height = 24 if idx == 0 else 22
                    
                    for col_idx in range(1, 7):
                        cell = ws.cell(row=current_row, column=col_idx)
                        cell.font = row_font; cell.fill = row_fill; cell.border = border_thin
                        cell.alignment = align_center if col_idx in [1, 2, 3, 6] else align_left
                            
                    current_row += 1
                    
            # FIX: Auto-Fit Lebar Kolom Diperluas Maksimal secara Dinamis
            for col in ws.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    if cell.row == 1: continue # Lewati baris judul utama
                    if cell.value:
                        val_str = str(cell.value).strip()
                        if len(val_str) > max_len: 
                            max_len = len(val_str)
                # Beri margin padding aman +5 agar tidak mentok ke garis kolom
                ws.column_dimensions[col_letter].width = max(max_len + 5, 14)
                
            wb.save(file_path)
            conn.close()
            QMessageBox.information(self, "Berhasil", f"Laporan Excel berhasil diunduh:\n{file_path}")
        except Exception as e:
            QMessageBox.critical(self, "Gagal", f"Gagal membuat file Excel:\n{str(e)}")

    def export_by_excel_to_excel(self):
        """Mengekspor riwayat khusus satu file Excel tertentu ke dokumen .xlsx tanpa tabrakan teks"""
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            from openpyxl.utils import get_column_letter
        except ImportError:
            QMessageBox.critical(self, "Modul Tidak Ditemukan", "Modul 'openpyxl' diperlukan.\nSilakan jalankan di CMD/Terminal:\npip install openpyxl")
            return

        try:
            conn = sqlite3.connect(self.db_path)
            cursor = conn.cursor()
            cursor.execute("SELECT DISTINCT nama_file_excel FROM metar_version_history WHERE nama_file_excel IS NOT NULL AND nama_file_excel != 'Tidak Diketahui' ORDER BY nama_file_excel ASC")
            excel_list = [row[0] for row in cursor.fetchall() if row[0]]
            
            if not excel_list:
                QMessageBox.warning(self, "Data Kosong", "Belum ada rekaman log file Excel di database.")
                conn.close()
                return

            item_terpilih, ok = QInputDialog.getItem(self, "Pilih Sumber Excel", "Pilih nama file Excel yang ingin diunduh rekapnya:", excel_list, 0, False)
            if not ok or not item_terpilih:
                conn.close()
                return

            nama_default_xlsx = f"Rekap_{item_terpilih.replace('.xlsx', '').replace('.xls', '')}.xlsx"
            file_path, _ = QFileDialog.getSaveFileName(self, f"Simpan Data {item_terpilih}", nama_default_xlsx, "Excel Files (*.xlsx)")
            if not file_path:
                conn.close()
                return

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Rekap File Sumber"
            ws.views.sheetView[0].showGridLines = True
            
            font_title = Font(name="Segoe UI", size=14, bold=True, color="2B579A")
            font_header = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
            fill_header = PatternFill(start_color="2B579A", end_color="2B579A", fill_type="solid")
            
            font_latest = Font(name="Segoe UI", size=10, bold=True, color="1E4620")
            fill_latest = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid")
            
            font_branch = Font(name="Segoe UI", size=10, color="595959")
            fill_branch = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
            
            align_center = Alignment(horizontal="center", vertical="center")
            # FIX: wrap_text dimatikan agar sandi memanjang dengan rapi dalam satu sel tunggal
            align_left = Alignment(horizontal="left", vertical="center", wrap_text=False)
            border_thin = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

            ws.merge_cells("A1:E1")
            ws["A1"] = f"REKAP LOG METAR - SUMBER FILE: {item_terpilih}"
            ws["A1"].font = font_title
            ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[1].height = 30
            ws.append([]) 
            
            headers = ["Jam Target (UTC)", "Hierarki Versi", "Waktu Lokal Deteksi", "Sandi METAR", "Status Pengiriman"]
            ws.append(headers)
            ws.row_dimensions[3].height = 25
            for col_idx in range(1, 6):
                cell = ws.cell(row=3, column=col_idx)
                cell.font = font_header; cell.fill = fill_header; cell.alignment = align_center; cell.border = border_thin

            cursor.execute("SELECT tanggal_jam_utc, versi_ke, waktu_lokal_dibuat, kode_metar, is_uploaded FROM metar_version_history WHERE nama_file_excel = ? ORDER BY tanggal_jam_utc DESC, versi_ke DESC", (item_terpilih,))
            
            grouped_records = {}
            for row in cursor.fetchall():
                jam_utc = row[0]
                if jam_utc not in grouped_records: grouped_records[jam_utc] = []
                grouped_records[jam_utc].append(row)

            current_row = 4
            for jam_utc, versions in grouped_records.items():
                for idx, row_data in enumerate(versions):
                    _, versi, waktu, kode, is_uploaded = row_data
                    status_upload = "TERKIRIM" if is_uploaded == 1 else "Draft"
                    clean_kode = str(kode).strip().replace('\n', ' ').replace('\r', '')
                    
                    if idx == 0:
                        hierarchy = f"v{versi} (Terakhir)"
                        row_font, row_fill = font_latest, fill_latest
                    else:
                        hierarchy = f"v{versi} (Cabang)"
                        row_font, row_fill = font_branch, fill_branch
                        
                    ws.append([jam_utc, hierarchy, str(waktu), clean_kode, status_upload])
                    
                    # FIX: Tinggi baris longgar ideal
                    ws.row_dimensions[current_row].height = 24 if idx == 0 else 22
                    
                    for col_idx in range(1, 6):
                        cell = ws.cell(row=current_row, column=col_idx)
                        cell.font = row_font; cell.fill = row_fill; cell.border = border_thin
                        cell.alignment = align_center if col_idx in [1, 2, 3, 5] else align_left
                            
                    current_row += 1

            # FIX: Auto-Fit Lebar Kolom Diperluas Maksimal secara Dinamis
            for col in ws.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    if cell.row == 1: continue
                    if cell.value:
                        val_str = str(cell.value).strip()
                        if len(val_str) > max_len: 
                            max_len = len(val_str)
                ws.column_dimensions[col_letter].width = max(max_len + 5, 14)

            wb.save(file_path)
            conn.close()
            QMessageBox.information(self, "Berhasil", f"Rekap file '{item_terpilih}' sukses disimpan ke Excel:\n{file_path}")
        except Exception as e:
            QMessageBox.critical(self, "Gagal", f"Terjadi kesalahan saat mengekspor Excel:\n{str(e)}")