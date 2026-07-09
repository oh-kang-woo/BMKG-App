from __future__ import annotations

import math
from datetime import datetime, UTC


def _normalize_visibility(vis: str) -> str:
    if not vis:
        return "9999"

    try:
        meter = int(vis)
    except ValueError:
        return "9999"

    if meter >= 10000:
        return "9999"

    return f"{meter:04d}"


def _normalize_wind(wind: str) -> str:
    if not wind:
        return "00000KT"

    wind = wind.strip().upper()

    if wind.endswith("KT"):
        return wind

    return wind + "KT"


def _normalize_cloud(cloud: str) -> str:
    if not cloud:
        return "NSC"

    return cloud.strip().upper()


def _round_temp_string(val_str: str) -> str:
    """Membulatkan suhu berkoma dengan aturan custom: 
       > 0.5 naik ke atas (23.6 -> 24)
       <= 0.5 turun ke bawah (25.5 -> 25)
    """
    if not val_str:
        return ""
        
    try:
        # Ubah koma menjadi titik agar terbaca sebagai desimal
        val = float(val_str.replace(",", "."))
        
        # Pisahkan nilai mutlaknya untuk mempermudah perhitungan
        is_negative = val < 0
        abs_val = abs(val)
        
        integer_part = int(abs_val)
        decimal_part = abs_val - integer_part
        
        # LOGIKA CUSTOM:
        if decimal_part > 0.5:
            rounded = integer_part + 1
        else:
            rounded = integer_part
            
        # Kembalikan tanda minus jika suhu di bawah nol (M = Minus di METAR)
        if is_negative and rounded > 0:
            return f"M{rounded:02d}"
        return f"{rounded:02d}"
        
    except ValueError:
        # Jika isinya berupa teks coretan seperti ///
        return val_str.strip()


def _normalize_temp_dew(temp_dew: str) -> str:
    if not temp_dew:
        return "//"

    # Cek jika formatnya dipisah garis miring (Temp/Dew)
    if "/" in temp_dew:
        parts = temp_dew.split("/")
        if len(parts) == 2:
            t_str = _round_temp_string(parts[0])
            d_str = _round_temp_string(parts[1])
            return f"{t_str}/{d_str}"
            
    # Jika hanya angka tunggal
    return _round_temp_string(temp_dew)


def _normalize_qnh(qnh: str) -> str:
    if not qnh:
        return "Q////"

    qnh = qnh.upper().strip()
    
    # BONUS OTOMATIS: Standar METAR WMO -> QNH SELALU dibulatkan ke BAWAH
    # Misal: 1013.9 akan otomatis menjadi Q1013
    if "." in qnh or "," in qnh:
        try:
            num = float(qnh.replace(",", ".").replace("Q", ""))
            return f"Q{int(math.floor(num)):04d}"
        except ValueError:
            pass

    if qnh.startswith("Q"):
        return qnh

    return f"Q{qnh}"


def build_metar(
    data,
    config: dict,
    hour_utc: int | None = None,
) -> str:

    metar_cfg = config["metar"]
    now = datetime.now(UTC)

    if hour_utc is None:
        hour_utc = now.hour

    day = now.day
    # Waktu tanpa Z untuk GTS Header
    time_group = f"{day:02d}{hour_utc:02d}00"

    station = data.station.upper()
    wind = _normalize_wind(data.wind)
    visibility = _normalize_visibility(data.visibility)
    cloud = _normalize_cloud(data.cloud)
    temp_dew = _normalize_temp_dew(data.temp_dew)
    qnh = _normalize_qnh(data.qnh)

    trend = (
        getattr(data, "trend", None)
        or metar_cfg.get("default_trend", "NOSIG")
    )

    # 1. Bikin GTS Header (Baris Pertama)
    # Header format = SAID35 [STASIUN] [TANGGAL_JAM]
    gts_header = f"SAID35 {station} {time_group}"

    # 2. Bikin Body METAR (Baris Kedua)
    metar_header = f"METAR {station} {time_group}Z"
    parts = [metar_header, wind, visibility, cloud, temp_dew, qnh, trend]
    
    # Gabungkan dengan spasi, lalu akhiri dengan tanda sama dengan "="
    metar_body = " ".join([p for p in parts if p]) + "="
    
    # 3. Gabungkan Keduanya dengan Enter (\n)
    return f"{gts_header}\n{metar_body}"