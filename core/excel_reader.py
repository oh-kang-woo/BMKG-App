from __future__ import annotations

import os
import math
import logging
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Any

import win32com.client
import pythoncom


# ==========================================================
# EXCEPTION
# ==========================================================

class ExcelReadError(RuntimeError):
    """Error ketika membaca Excel."""


# ==========================================================
# DATA CLASS
# ==========================================================

@dataclass(frozen=True)
class Observation:
    station: str
    wind: str
    visibility: str
    cloud: str
    temp_dew: str
    qnh: str
    trend: str | None = None
    workbook_name: str = ""


# ==========================================================
# HELPER
# ==========================================================

def _clean_cell(value: Any) -> str:
    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


def _to_float(value: Any) -> float | None:
    text = _clean_cell(value).replace(",", ".")

    if not text:
        return None

    try:
        return float(text)
    except ValueError:
        return None


def _cell(column: str, row: int) -> str:
    return f"{column}{row}"


def _read(sheet, column: str, row: int):
    return sheet.Range(_cell(column, row)).Value


def _format_signed_temp(value: float | None) -> str:
    if value is None:
        return ""

    # ==========================================================
    # 🔥 LOGIKA CUSTOM PEMBULATAN SUHU (SYNOP READER)
    # ==========================================================
    is_negative = value < 0
    abs_val = abs(value)
    
    integer_part = int(abs_val)
    decimal_part = abs_val - integer_part
    
    # Jika desimal lebih dari 0.5 -> naik. Jika 0.5 atau kurang -> tetap/turun
    if decimal_part > 0.5:
        rounded = integer_part + 1
    else:
        rounded = integer_part

    if is_negative and rounded > 0:
        return f"M{rounded:02d}"

    return f"{rounded:02d}"


def _cloud_amount_to_code(amount: float | None) -> str:
    if amount is None:
        return "SCT"

    if amount <= 0:
        return "SKC"

    if amount <= 2:
        return "FEW"

    if amount <= 4:
        return "SCT"

    if amount <= 7:
        return "BKN"

    return "OVC"


# ==========================================================
# SHEET
# ==========================================================

def _find_sheet(workbook, excel_config, utc_hour):
    for block in excel_config["sheet_blocks"]:
        start = int(block["start_hour"])
        end = start + 5

        if start <= utc_hour <= end:
            try:
                sheet = workbook.Sheets(block["name"])
            except Exception:
                try:
                    sheet = workbook.Sheets(1)
                    logging.info(f"⚠️ Sheet '{block['name']}' tidak ditemukan. Otomatis membaca sheet pertama: '{sheet.Name}'")
                except Exception as exc:
                    raise ExcelReadError(
                        f"Gagal memuat sheet cadangan pertama pada Workbook."
                    ) from exc

            return sheet, start

    raise ExcelReadError(
        f"Tidak ada sheet untuk UTC {utc_hour}"
    )


def _calculate_row(cfg, utc_hour, start_hour):
    return (
        int(cfg["first_data_row"])
        + ((utc_hour - start_hour) * int(cfg["rows_per_hour"]))
    )


# ==========================================================
# PUBLIC
# ==========================================================

def get_active_observation(config: dict[str, Any]) -> Observation:
    excel_config = config["excel"]

    try:
        pythoncom.CoInitialize()
    except Exception:
        pass

    excel = None

    try:
        excel = win32com.client.GetObject(Class="Excel.Application")
    except Exception:
        excel = None

    if excel is None:
        try:
            excel = win32com.client.Dispatch("Excel.Application")
            _ = excel.Workbooks.Count
        except Exception as exc:
            raise ExcelReadError(
                "Microsoft Excel tidak sedang terbuka atau tidak dapat diakses sistem."
            ) from exc

    orig_updating = True
    orig_alerts = True
    try:
        orig_updating = excel.ScreenUpdating
        orig_alerts = excel.DisplayAlerts
        excel.ScreenUpdating = False  
        excel.DisplayAlerts = False   
    except Exception:
        pass

    try:
        required_workbook_contains = excel_config.get("required_workbook_contains", "")
        wb = None

        if required_workbook_contains:
            target_path = os.path.normpath(required_workbook_contains).lower()
            
            for w in excel.Workbooks:
                try:
                    full_name_lower = os.path.normpath(w.FullName).lower()
                except Exception:
                    full_name_lower = w.Name.lower()
                
                if "rekap" in full_name_lower:
                    continue
                    
                if target_path in full_name_lower:
                    wb = w
                    break
            
            if wb is None:
                short_name = os.path.basename(required_workbook_contains)
                raise ExcelReadError(
                    f"File '{short_name}' tidak ditemukan di folder yang diizinkan."
                )
        else:
            try:
                active_wb = excel.ActiveWorkbook
                if active_wb and "rekap" in active_wb.Name.lower():
                    for w in excel.Workbooks:
                        if "rekap" not in w.Name.lower():
                            wb = w
                            break
                    if wb is None:
                        raise ExcelReadError(
                            "Fokus saat ini ada di file Rekap. Silakan buka file data METAR asli Anda."
                        )
                else:
                    wb = active_wb
            except Exception:
                wb = None

        if wb is None:
            raise ExcelReadError(
                "Tidak ada workbook data aktif yang terdeteksi atau Excel sedang terkunci (Edit Mode)."
            )

        now_utc = datetime.now(timezone.utc)

        sheet, utc_start_hour = _find_sheet(
            wb,
            excel_config,
            now_utc.hour,
        )

        required_sheet_name = excel_config.get("required_sheet_name")

        if required_sheet_name and sheet.Name != required_sheet_name:
            raise ExcelReadError(
                f"Sheet aktif '{sheet.Name}' tidak sesuai target {required_sheet_name}."
            )

        reader_mode = excel_config.get("reader_mode")

        if reader_mode == "synop_hourly_blocks":
            observation = _read_synop_hourly_block(
                sheet,
                excel_config,
                utc_start_hour,
                wb.Name
            )

            logging.info(
                "Workbook=%s | Sheet=%s | Station=%s",
                wb.Name,
                sheet.Name,
                observation.station,
            )

            return observation

        mapping = excel_config["cell_mapping"]
        values = {}
        has_essential_data = False

        for key, cell in mapping.items():
            val = _clean_cell(sheet.Range(cell).Value)
            values[key] = val
            
            if val and key in ["temp_dew", "qnh", "wind", "visibility"]:
                has_essential_data = True

        if not has_essential_data:
            raise ExcelReadError(f"Data pengamatan untuk jam {now_utc.hour:02d} UTC belum diisi di Excel.")

        logging.info(
            "Workbook=%s | Sheet=%s",
            wb.Name,
            sheet.Name,
        )
        
        return Observation(
            station=values.get("station", ""),
            wind=values.get("wind", ""),
            visibility=values.get("visibility", ""),
            cloud=values.get("cloud", ""),
            temp_dew=values.get("temp_dew", ""),
            qnh=values.get("qnh", ""),
            trend=values.get("trend") or None,
            workbook_name=wb.Name
        )

    finally:
        try:
            excel.ScreenUpdating = orig_updating
            excel.DisplayAlerts = orig_alerts
        except Exception:
            pass


# ==========================================================
# SYNOP READER
# ==========================================================

def _read_synop_hourly_block(
    sheet,
    excel_config,
    utc_start_hour,
    wb_name: str = ""
) -> Observation:

    cfg = excel_config["synop_hourly_blocks"]
    now_utc = datetime.now(timezone.utc)

    data_row = _calculate_row(
        cfg,
        now_utc.hour,
        utc_start_hour,
    )

    station = str(
        excel_config.get("station", "")
    ).strip().upper()

    visibility_km = _to_float(_read(sheet, cfg["visibility_km_col"], data_row))
    temp = _to_float(_read(sheet, cfg["temp_col"], data_row))
    dew = _to_float(_read(sheet, cfg["dew_col"], data_row))
    qnh = _to_float(_read(sheet, cfg["qnh_col"], data_row + 1))
    wind_dir = _to_float(_read(sheet, cfg["wind_dir_col"], data_row + cfg.get("wind_dir_row_offset", 2)))
    wind_speed = _to_float(_read(sheet, cfg["wind_speed_col"], data_row + cfg.get("wind_speed_row_offset", 3)))
    cloud_amount = _to_float(_read(sheet, cfg["cloud_amount_col"], data_row + cfg.get("cloud_amount_row_offset", 2)))
    cloud_height = _to_float(_read(sheet, cfg["cloud_height_col"], data_row + cfg.get("cloud_height_row_offset", 2)))

    if temp is None and qnh is None and wind_speed is None and visibility_km is None:
        raise ExcelReadError(f"Data pengamatan untuk jam {now_utc.hour:02d} UTC masih kosong/belum diisi.")

    wind = ""
    if wind_dir is not None and wind_speed is not None:
        wind = f"{int(round(wind_dir / 10) * 10):03d}{int(round(wind_speed)):02d}KT"

    visibility = ""
    if visibility_km is not None:
        visibility_meter = int(round(visibility_km * 1000))
        visibility = "9999" if visibility_meter >= 10000 else f"{visibility_meter:04d}"

    cloud_code = _cloud_amount_to_code(cloud_amount)
    if cloud_code == "SKC":
        cloud = "SKC"
    elif cloud_height is not None:
        feet100 = max(0, int(round((cloud_height * 3.28084) / 100)))
        cloud = f"{cloud_code}{feet100:03d}"
    else:
        cloud = cloud_code

    temp_dew = ""
    if temp is not None and dew is not None:
        # Suhu sekarang diproses menggunakan logika pembulatan custom lokal Anda
        temp_dew = f"{_format_signed_temp(temp)}/{_format_signed_temp(dew)}"

    qnh_text = ""
    if qnh is not None:
        qnh_text = f"Q{int(math.floor(qnh)):04d}"

    logging.info(
        "Reading SYNOP | sheet=%s | row=%s | utc=%02d",
        sheet.Name,
        data_row,
        now_utc.hour,
    )

    return Observation(
        station=station,
        wind=wind,
        visibility=visibility,
        cloud=cloud,
        temp_dew=temp_dew,
        qnh=qnh_text,
        trend=None,
        workbook_name=wb_name
    )