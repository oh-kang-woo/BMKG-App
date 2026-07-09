import re

def validate_metar_text(metar_text: str) -> tuple[bool, str]:
    """
    Memvalidasi sandi METAR sebelum dikirim ke website target.
    Mengembalikan tuple: (is_valid: bool, alasan_error: str)
    """
    if not metar_text or not metar_text.strip():
        return False, "Sandi METAR kosong / tidak terisi"

    text = metar_text.strip()

    # 1. DETEKSI KARAKTER PLACEHOLDER CORETAN (Slash ganda atau lebih seperti //, ///, ////)
    if "//" in text:
        return False, "Mengandung karakter slash ganda (placeholder data kosong '//')"
    
    # 2. DETEKSI NIL (Data Kosong Total dari stasiun otomatis)
    if "NIL" in text.upper():
        return False, "Sandi mendeteksi indikasi data kosong ('NIL')"

    # 3. DETEKSI SPASI GANDA (Sangat Krusial!)
    # Jika build_metar merakit string dan ada parameter Excel yang kosong, 
    # hasilnya akan menyisakan spasi ganda (contoh: "WITN  27005KT" karena visibility-nya kosong)
    if "  " in text:
        return False, "Ditemukan spasi ganda (ada parameter kolom Excel yang kosong/terlewati)"

    # 4. VALIDASI JUMLAH PARAMETER MINIMUM
    # METAR standar minimal berisi: STASIUN, JAM, ANGIN, VISIBILITY, CLOUD, TEMP, QNH (Minimal 5-6 bagian)
    parts = text.split()
    if len(parts) < 5:
        return False, f"Jumlah parameter terlalu sedikit (hanya terdeteksi {len(parts)} parameter)"

    # 5. VALIDASI PARAMETER INTI (MUST-HAVE)
    
    # A. Cek Parameter Angin (Wajib diakhiri 'KT' atau mengandung 'VRB')
    has_wind = any("KT" in p or "VRB" in p for p in parts)
    if not has_wind:
        return False, "Parameter Angin (KT/VRB) tidak ditemukan atau formatnya salah"

    # B. Cek Parameter Temperatur & Dew Point (Wajib memiliki format angka/angka, contoh: 28/25 atau M01/M02)
    has_temp_dew = any(re.search(r'(M?\d{2})/(M?\d{2})', p) for p in parts)
    if not has_temp_dew:
        return False, "Parameter Temperatur/Dew Point (format xx/xx) tidak valid atau kosong"

    # C. Cek Parameter Tekanan Udara QNH (Wajib diawali huruf Q diikuti 4 digit angka, contoh: Q1010)
    has_qnh = any(re.search(r'Q\d{4}', p) for p in parts)
    if not has_qnh:
        return False, "Parameter Altimeter/QNH (format Qxxxx) tidak valid atau kosong"

    return True, "Valid"