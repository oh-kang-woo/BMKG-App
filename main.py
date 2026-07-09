import os
import json
import sys
import logging
from PySide6.QtWidgets import QApplication
from ui.main_window import MainWindow
from core.monitor import Monitor

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)]
)

def load_config(config_path="config.json") -> dict:
    if not os.path.exists(config_path):
        logging.error(f"File {config_path} tidak ditemukan!")
        sys.exit(1)
    with open(config_path, "r") as f:
        return json.load(f)

def main():
    app = QApplication(sys.argv)
    config = load_config("config.json")
    
    window = MainWindow(config)
    monitor_thread = Monitor(config)
    
    # HUBUNGKAN LOG & METAR KE LAYAR UTAMA
    monitor_thread.upload_status_signal.connect(window.lbl_upload_status.setText)
    monitor_thread.metar_updated_signal.connect(window.update_metar_display)
    monitor_thread.log_signal.connect(window.log_message)
    
    # HUBUNGKAN KE MONITOR VIEW
    try:
        from ui.views.monitor_view import MonitorView
        mv_instance = window.findChild(MonitorView)
        if mv_instance:
            monitor_thread.excel_status_signal.connect(mv_instance.set_excel_status_text)
            monitor_thread.upload_status_signal.connect(mv_instance.lbl_upload_status.setText)
            monitor_thread.metar_updated_signal.connect(mv_instance.txt_metar.setText)
            
            # SINKRONISASI TOMBOL TOGGLE AUTO UPLOAD
            mv_instance.btn_toggle.toggled.connect(window.btn_toggle.setChecked)
            window.btn_toggle.toggled.connect(mv_instance.btn_toggle.setChecked)
            
            # FITUR FLEX: Sinkronisasi pilihan workbook manual dari menu klik kanan/badge monitor
            mv_instance.workbook_changed_signal.connect(
                lambda name: setattr(monitor_thread, 'target_workbook_override', name)
            )

            def handle_manual_refresh():
                monitor_thread.log_signal.emit("🔄 Operator meminta penyegaran data. Membaca ulang Excel aktif...")
                if not monitor_thread.isRunning():
                    monitor_thread.start()

            mv_instance.refresh_clicked_signal.connect(handle_manual_refresh)
            
    except Exception as e:
        logging.warning(f"Gagal memuat komponen monitor view: {e}")
        
    # HUBUNGKAN KE EXCEL VIEW (SISTEM FLEX SELECTION & LIVE UPDATE CARD 2)
    try:
        from ui.views.excel_view import ExcelView
        excel_view_instance = window.findChild(ExcelView)
        if excel_view_instance:
            # 1. Saat tombol simpan diklik, segarkan konfigurasi thread
            excel_view_instance.btn_save.clicked.connect(monitor_thread.force_recheck_config)
            
            # 2. SISTEM FLEX UTAMA: Saat admin ganti pilihan file di combobox, langsung override target pembacaan secara live!
            excel_view_instance.file_selection_changed_signal.connect(
                lambda filename: setattr(monitor_thread, 'target_workbook_override', filename)
            )
            
            # 3. Kirim status nama file yang sedang sukses dibaca dari monitor ke Card 2 ExcelView
            monitor_thread.excel_status_signal.connect(excel_view_instance.update_live_file_display)
            
    except Exception as e:
        logging.warning(f"Gagal menghubungkan pemicu instan tombol simpan atau tampilan live: {e}")

    monitor_thread.running = True
    monitor_thread.start()
    
    def toggle_backend(checked):
        if checked:
            monitor_thread.upload_enabled = True
            window.lbl_upload_status.setText("Upload: Active (:05-:55)")
        else:
            monitor_thread.upload_enabled = False
            window.lbl_upload_status.setText("Upload: Idle")
                
    window.btn_toggle.clicked.connect(toggle_backend)
    
    window.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()