import sqlite3
import os
from datetime import datetime

def init_db(db_path="metar_history.sqlite3"):
    os.makedirs(os.path.dirname(db_path) if os.path.dirname(db_path) else '.', exist_ok=True)
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    # 1. Buat tabel utama jika belum ada (dengan kolom baru nama_file_excel)
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS metar_version_history (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tanggal_jam_utc TEXT,       
        versi_ke INTEGER,           
        kode_metar TEXT,
        waktu_lokal_dibuat TEXT,    
        is_uploaded INTEGER DEFAULT 0,
        nama_file_excel TEXT DEFAULT 'Tidak Diketahui'
    )
    """)
    
    # 2. MIGRASI OTOMATIS: Cek apakah tabel lama sudah punya kolom nama_file_excel
    # Jika belum, kita tambahkan kolomnya secara aman tanpa menghapus data lama!
    cursor.execute("PRAGMA table_info(metar_version_history)")
    columns = [col[1] for col in cursor.fetchall()]
    if "nama_file_excel" not in columns:
        cursor.execute("ALTER TABLE metar_version_history ADD COLUMN nama_file_excel TEXT DEFAULT 'Tidak Diketahui'")
        
    conn.commit()
    conn.close()

def save_metar_version(db_path, tanggal_jam_utc, kode_metar, nama_file_excel="Tidak Diketahui"):
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    # Ambil versi terakhir berdasarkan Jam UTC (sekarang termasuk mengambil nama file)
    cursor.execute("""
        SELECT versi_ke, kode_metar, nama_file_excel FROM metar_version_history 
        WHERE tanggal_jam_utc = ? 
        ORDER BY versi_ke DESC LIMIT 1
    """, (tanggal_jam_utc,))
    row = cursor.fetchone()
    
    waktu_sekarang_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    if row is None:
        versi_baru = 1
        cursor.execute("""
            INSERT INTO metar_version_history (tanggal_jam_utc, versi_ke, kode_metar, waktu_lokal_dibuat, is_uploaded, nama_file_excel)
            VALUES (?, ?, ?, ?, 0, ?)
        """, (tanggal_jam_utc, versi_baru, kode_metar, waktu_sekarang_str, nama_file_excel))
        conn.commit()
        conn.close()
        return versi_baru, True
    else:
        last_versi, last_kode, last_file = row
        
        # 🌟 LOGIKA BARU: Buat Versi Baru JIKA Sandi Berubah ATAU Sumber Excel Berubah!
        if last_kode != kode_metar or last_file != nama_file_excel:
            versi_baru = last_versi + 1
            cursor.execute("""
                INSERT INTO metar_version_history (tanggal_jam_utc, versi_ke, kode_metar, waktu_lokal_dibuat, is_uploaded, nama_file_excel)
                VALUES (?, ?, ?, ?, 0, ?)
            """, (tanggal_jam_utc, versi_baru, kode_metar, waktu_sekarang_str, nama_file_excel))
            conn.commit()
            conn.close()
            return versi_baru, True
        else:
            # Jika Sandi sama persis DAN dari File Excel yang sama persis, jangan tambah versi
            conn.close()
            return last_versi, False

def mark_metar_as_uploaded(db_path, tanggal_jam_utc, versi_ke):
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    cursor.execute("""
        UPDATE metar_version_history 
        SET is_uploaded = 1 
        WHERE tanggal_jam_utc = ? AND versi_ke = ?
    """, (tanggal_jam_utc, versi_ke))
    conn.commit()
    conn.close()