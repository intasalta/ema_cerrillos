#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador incremental del historial meteorológico de EMA Cerrillos (INTA Salta).

Fuentes:
  - Carpeta wlk/ (YYYY-MM.wlk): formato binario oficial Davis WeatherLink Rev B.
  - downld08.txt y downld02.txt: complementan cualquier registro más reciente
    aún no volcado en el .wlk del mes en curso (o si hubo corte de internet).

Salidas:
  - historico/ema_cerrillos_YYYY.xlsx: registros crudos por intervalo (38 columnas
    equivalentes a downld08.xlsx), separados por año.
  - historico/ema_cerrillos_diario_historico.xlsx: resumen diario consolidado
    de todos los años (2006–presente) en un único archivo liviano.
  - historico/.manifest.json: hashes SHA-256 de cada .wlk para modo incremental.
  - historico.json: catálogo consumido por resumen.html para renderizar descargas.

Uso:
  python generar_historico_wlk.py          # Modo incremental (ideal para Actions)
  python generar_historico_wlk.py --all    # Reconstruye todos los años desde cero
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import glob
import hashlib
import json
import math
import os
import re
import struct
import sys
from collections import defaultdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ==============================================================================
# Rutas y configuración
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent
WLK_DIR = BASE_DIR / "wlk"
OUT_DIR = BASE_DIR / "historico"
MANIFEST_PATH = OUT_DIR / ".manifest.json"
CATALOG_PATH = BASE_DIR / "historico.json"
DAILY_XLSX_NAME = "ema_cerrillos_diario_historico.xlsx"
TXT_SOURCES = [BASE_DIR / "downld08.txt", BASE_DIR / "downld02.txt"]

ESTACION_NOMBRE = "EMA Cerrillos - INTA EEA Salta"

# Constantes Davis WeatherLink Rev B
HEADER_SIZE = 212
RECORD_SIZE = 88
INVALID_TEMP_RAW = {32767, -32768}
INVALID_HUM_RAW = {255, -32768, 32767}
INVALID_BAR_RAW = {0, -32768, 32767}
INVALID_WIND_RAW = {255, -32768, 32767}
INVALID_SOLAR_RAW = {-32768, 32767}

WIND_DIRS = [
    "N", "NNE", "NE", "ENE", "E", "ESE", "SE", "SSE",
    "S", "SSW", "SW", "WSW", "W", "WNW", "NW", "NNW",
]

# Multiplicador de lluvia (mm por click) según nibble superior de rain_raw
RAIN_COLLECTOR_MM = {
    0: 2.54,   # 0.1 in
    1: 0.254,  # 0.01 in
    2: 0.2,    # 0.2 mm
    3: 1.0,    # 1.0 mm
    6: 0.1,    # 0.1 mm
}

# 38 columnas exactas (mismo orden que downld08.txt / downld08.xlsx)
HOURLY_COLUMNS = [
    "Fecha", "Hora", "Temp Ext (°C)", "Temp Máx (°C)", "Temp Mín (°C)",
    "Humedad Ext (%)", "Punto Rocío (°C)", "Vel Viento (km/h)", "Dir Viento",
    "Recorrido Viento (km)", "Vel Máx (km/h)", "Dir Máx", "Sens Térmica (°C)",
    "Índice Calor (°C)", "THW (°C)", "THSW (°C)", "Presión (hPa)",
    "Lluvia (mm)", "Int Lluvia (mm/h)", "Rad Solar (W/m²)",
    "Energía Solar (Ly)", "Rad Solar Máx (W/m²)", "Índice UV",
    "Dosis UV (MEDs)", "UV Máx", "Grados Día Calef", "Grados Día Enfr",
    "Temp Int (°C)", "Humedad Int (%)", "Punto Rocío Int (°C)",
    "Índice Calor Int (°C)", "EMC Int (%)", "Densidad Aire Int",
    "ET (mm)", "Muestras Viento", "Tx Viento", "Recepción ISS (%)",
    "Intervalo Arc (min)",
]

DAILY_COLUMNS = [
    "Fecha",
    "Año",
    "Mes",
    "Día",
    "Registros",
    "Temp Media (°C)",
    "Temp Máx (°C)",
    "Temp Mín (°C)",
    "Humedad Media (%)",
    "Humedad Máx (%)",
    "Humedad Mín (%)",
    "Punto Rocío Medio (°C)",
    "Presión Media (hPa)",
    "Presión Máx (hPa)",
    "Presión Mín (hPa)",
    "Lluvia Total (mm)",
    "Int Lluvia Máx (mm/h)",
    "Vel Viento Media (km/h)",
    "Ráfaga Máx (km/h)",
    "Dir Ráfaga Máx",
    "Recorrido Viento Total (km)",
    "Rad Solar Media (W/m²)",
    "Rad Solar Máx (W/m²)",
    "Energía Solar Total (Ly)",
    "UV Máx",
    "Dosis UV Total (MEDs)",
    "ET Total (mm)",
    "Grados Día Calef",
    "Grados Día Enfr",
    "Temp Int Media (°C)",
    "Humedad Int Media (%)",
]

# Estilos reutilizables para encabezados Excel
HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)


# ==============================================================================
# Fórmulas meteorológicas (compatibles con Davis WeatherLink)
# ==============================================================================
def f_to_c(t_f: float) -> float:
    return (t_f - 32.0) * 5.0 / 9.0


def c_to_f(t_c: float) -> float:
    return t_c * 9.0 / 5.0 + 32.0


def dew_point_c(t_c: Optional[float], rh: Optional[float]) -> Optional[float]:
    if t_c is None or rh is None or rh <= 0:
        return None
    rh_clamped = min(100.0, max(1.0, rh))
    a, b = 17.625, 243.04
    gamma = math.log(rh_clamped / 100.0) + (a * t_c) / (b + t_c)
    return round((b * gamma) / (a - gamma), 1)


def wind_chill_c(t_c: Optional[float], ws_kmh: Optional[float]) -> Optional[float]:
    if t_c is None:
        return None
    if ws_kmh is None or t_c > 10.0 or ws_kmh <= 4.8:
        return round(t_c, 1)
    v016 = ws_kmh ** 0.16
    wc = 13.12 + 0.6215 * t_c - 11.37 * v016 + 0.3965 * t_c * v016
    return round(wc, 1)


def heat_index_c(t_c: Optional[float], rh: Optional[float]) -> Optional[float]:
    if t_c is None or rh is None:
        return None
    t_f = c_to_f(t_c)
    hi_f = 0.5 * (t_f + 61.0 + ((t_f - 68.0) * 1.2) + (rh * 0.094))
    if (hi_f + t_f) / 2.0 >= 80.0:
        hi_f = (
            -42.379
            + 2.04901523 * t_f
            + 10.14333127 * rh
            - 0.22475541 * t_f * rh
            - 0.00683783 * t_f * t_f
            - 0.05481717 * rh * rh
            + 0.00122874 * t_f * t_f * rh
            + 0.00085282 * t_f * rh * rh
            - 0.00000199 * t_f * t_f * rh * rh
        )
        if rh < 13.0 and 80.0 <= t_f <= 112.0:
            hi_f -= ((13.0 - rh) / 4.0) * math.sqrt((17.0 - abs(t_f - 95.0)) / 17.0)
        elif rh > 85.0 and 80.0 <= t_f <= 87.0:
            hi_f += ((rh - 85.0) / 10.0) * ((87.0 - t_f) / 5.0)
    else:
        return round(t_c, 1)
    return round(f_to_c(hi_f), 1)


def thw_index_c(
    t_c: Optional[float], rh: Optional[float], ws_kmh: Optional[float]
) -> Optional[float]:
    if t_c is None or rh is None:
        return None
    hi = heat_index_c(t_c, rh)
    if ws_kmh is None or hi is None:
        return hi
    # Aproximación estándar cuando T <= 10°C: incorpora enfriamiento por viento
    if t_c <= 10.0 and ws_kmh > 4.8:
        wc = wind_chill_c(t_c, ws_kmh)
        if wc is not None:
            return round(hi + (wc - t_c), 1)
    return hi


def emc_percent(t_c: Optional[float], rh: Optional[float]) -> Optional[float]:
    """Humedad de equilibrio de la madera (fórmula Hailwood-Horrobin / Davis)."""
    if t_c is None or rh is None or rh < 0:
        return None
    t_f = c_to_f(t_c)
    h = min(100.0, max(0.0, rh)) / 100.0
    try:
        w = 330.0 + 0.452 * t_f + 0.00415 * t_f * t_f
        k = 0.791 + 0.000463 * t_f - 0.000000844 * t_f * t_f
        k1 = 6.34 + 0.000775 * t_f - 0.0000935 * t_f * t_f
        k2 = 1.09 + 0.0284 * t_f - 0.0000904 * t_f * t_f
        kh = k * h
        denom1 = 1.0 - kh
        denom2 = 1.0 + k1 * kh + k1 * k2 * kh * kh
        if denom1 <= 0 or denom2 <= 0:
            return None
        m = (1800.0 / w) * (kh / denom1 + (k1 * kh + 2.0 * k1 * k2 * kh * kh) / denom2)
        return round(m, 2)
    except Exception:
        return None


def air_density_davis(
    t_c: Optional[float], rh: Optional[float], bar_hpa: Optional[float]
) -> Optional[float]:
    """Densidad de aire en lb/ft³ (misma unidad que exporta downld08.txt)."""
    if t_c is None or bar_hpa is None or bar_hpa <= 0:
        return None
    p_pa = bar_hpa * 100.0
    t_k = t_c + 273.15
    e_pa = 0.0
    if rh is not None and rh > 0:
        e_sat_pa = 610.94 * math.exp((17.625 * t_c) / (t_c + 243.04))
        e_pa = (min(100.0, max(0.0, rh)) / 100.0) * e_sat_pa
    p_d = p_pa - e_pa
    rho_kg_m3 = (p_d / (287.058 * t_k)) + (e_pa / (461.495 * t_k))
    rho_lb_ft3 = rho_kg_m3 * 0.06242796
    return round(rho_lb_ft3, 4)


def degree_days_c(
    t_c: Optional[float], arc_min: Optional[int]
) -> Tuple[Optional[float], Optional[float]]:
    if t_c is None or not arc_min:
        return None, None
    t_f = c_to_f(t_c)
    frac = arc_min / 1440.0
    hdd = max(0.0, (65.0 - t_f) * 5.0 / 9.0) * frac
    cdd = max(0.0, (t_f - 65.0) * 5.0 / 9.0) * frac
    return round(hdd, 3), round(cdd, 3)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def parse_float_or_none(val: str) -> Optional[float]:
    s = val.strip()
    if not s or s in ("---", "---.-", "----", "--", "n/a", "N/A"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_int_or_none(val: str) -> Optional[int]:
    f = parse_float_or_none(val)
    return int(round(f)) if f is not None else None


# ==============================================================================
# Decodificación binaria Davis WeatherLink Rev B (.wlk)
# ==============================================================================
def parse_wlk_file(path: Path) -> Dict[Tuple[int, int, int, int, int], list]:
    """
    Lee un archivo YYYY-MM.wlk y devuelve un diccionario indexado por
    (año, mes, día, hora, minuto) -> fila de 38 columnas (mismo orden que HOURLY_COLUMNS).
    """
    m = re.match(r"^(\d{4})-(\d{2})\.wlk$", path.name, re.IGNORECASE)
    if not m:
        return {}
    year = int(m.group(1))
    month = int(m.group(2))

    data = path.read_bytes()
    if len(data) < HEADER_SIZE:
        return {}

    n_records = (len(data) - HEADER_SIZE) // RECORD_SIZE
    records: Dict[Tuple[int, int, int, int, int], list] = {}

    for day in range(1, 32):
        cnt, pos = struct.unpack_from("<hi", data, 20 + day * 6)
        if cnt <= 0 or pos < 0:
            continue
        for idx in range(cnt):
            rec_idx = pos + idx
            if rec_idx >= n_records:
                break
            off = HEADER_SIZE + rec_idx * RECORD_SIZE
            if data[off] != 1:  # Solo WeatherDataRecord (dataType == 1)
                continue

            arc_int = data[off + 1]
            if arc_int == 0:
                arc_int = 60

            packed_time = struct.unpack_from("<h", data, off + 4)[0]
            if packed_time < 0 or packed_time > 1440:
                continue

            try:
                base_date = dt.datetime(year, month, day)
            except ValueError:
                continue

            # En WeatherLink, packed_time == 1440 (24:00) se muestra como día siguiente 00:00
            timestamp = base_date + dt.timedelta(minutes=packed_time)
            key = (
                timestamp.year,
                timestamp.month,
                timestamp.day,
                timestamp.hour,
                timestamp.minute,
            )

            out_t_raw, hi_t_raw, lo_t_raw, in_t_raw, bar_raw = struct.unpack_from(
                "<hhhhh", data, off + 6
            )
            out_h_raw, in_h_raw = struct.unpack_from("<hh", data, off + 16)
            rain_raw, hi_rr_raw = struct.unpack_from("<HH", data, off + 20)
            ws_raw, hi_ws_raw = struct.unpack_from("<hh", data, off + 24)
            wd_raw, hi_wd_raw = data[off + 28], data[off + 29]
            num_ws = struct.unpack_from("<h", data, off + 30)[0]
            sol_raw, hi_sol_raw = struct.unpack_from("<hh", data, off + 32)
            uv_raw, hi_uv_raw = data[off + 36], data[off + 37]
            et_raw = data[off + 57]

            # Temperaturas (°C)
            temp_out = None if out_t_raw in INVALID_TEMP_RAW else round(f_to_c(out_t_raw / 10.0), 1)
            temp_hi = None if hi_t_raw in INVALID_TEMP_RAW else round(f_to_c(hi_t_raw / 10.0), 1)
            temp_lo = None if lo_t_raw in INVALID_TEMP_RAW else round(f_to_c(lo_t_raw / 10.0), 1)
            temp_in = None if in_t_raw in INVALID_TEMP_RAW else round(f_to_c(in_t_raw / 10.0), 1)

            # Humedades (%)
            hum_out = None if out_h_raw in INVALID_HUM_RAW or out_h_raw < 0 or out_h_raw > 1000 else round(out_h_raw / 10.0, 0)
            hum_in = None if in_h_raw in INVALID_HUM_RAW or in_h_raw < 0 or in_h_raw > 1000 else round(in_h_raw / 10.0, 0)
            if hum_out is not None:
                hum_out = int(hum_out)
            if hum_in is not None:
                hum_in = int(hum_in)

            # Presión (hPa)
            bar_hpa = None if bar_raw in INVALID_BAR_RAW or bar_raw < 20000 or bar_raw > 35000 else round((bar_raw / 1000.0) * 33.8638866667, 1)

            # Lluvia (mm) según código de pluviómetro del registro
            rc_code = (rain_raw >> 12) & 0x0F
            clicks = rain_raw & 0x0FFF
            mm_per_click = RAIN_COLLECTOR_MM.get(rc_code, 0.2)
            rain_mm = round(clicks * mm_per_click, 2)
            rain_rate = None if hi_rr_raw == 0xFFFF else round(hi_rr_raw * mm_per_click, 1)

            # Viento (km/h)
            ws_kmh = None if ws_raw in INVALID_WIND_RAW or ws_raw < 0 else round((ws_raw / 10.0) * 1.609344, 1)
            hi_ws_kmh = None if hi_ws_raw in INVALID_WIND_RAW or hi_ws_raw < 0 else round((hi_ws_raw / 10.0) * 1.609344, 1)
            wind_run = None if ws_kmh is None else round(ws_kmh * (arc_int / 60.0), 2)
            wd_str = WIND_DIRS[wd_raw] if 0 <= wd_raw < 16 else None
            hi_wd_str = WIND_DIRS[hi_wd_raw] if 0 <= hi_wd_raw < 16 else None

            # Radiación solar (W/m²) y Energía (Ly)
            sol_rad = None if sol_raw in INVALID_SOLAR_RAW or sol_raw < 0 else int(sol_raw)
            hi_sol_rad = None if hi_sol_raw in INVALID_SOLAR_RAW or hi_sol_raw < 0 else int(hi_sol_raw)
            sol_energy = None if sol_rad is None else round(sol_rad * (arc_int * 60.0) / 41855.0, 2)

            # UV y Dosis UV (MEDs)
            uv_idx = None if uv_raw == 0xFF else round(uv_raw / 10.0, 1)
            hi_uv_idx = None if hi_uv_raw == 0xFF else round(hi_uv_raw / 10.0, 1)
            uv_dose = None if uv_idx is None else round(uv_idx * (3.0 / 7.0) * (arc_int / 60.0), 2)

            # ET (mm) — byte 57 en milésimas de pulgada
            et_mm = None if et_raw == 0xFF else round((et_raw / 1000.0) * 25.4, 2)

            # Muestras de viento y recepción ISS (%)
            wind_samp = None if num_ws in INVALID_SOLAR_RAW or num_ws < 0 else int(num_ws)
            wind_tx = 1
            # Paquetes esperados para transmisor Davis ID 1 (2.5625 + (id-1)*0.0625 s; ~22.8/min)
            expected_samp = (arc_int * 60.0) / 2.63125
            iss_recept = None
            if wind_samp is not None and expected_samp > 0:
                iss_recept = round(min(100.0, (wind_samp / expected_samp) * 100.0), 1)

            # Derivados
            dew_out = dew_point_c(temp_out, hum_out)
            dew_in = dew_point_c(temp_in, hum_in)
            w_chill = wind_chill_c(temp_out, ws_kmh)
            h_idx_out = heat_index_c(temp_out, hum_out)
            h_idx_in = heat_index_c(temp_in, hum_in)
            thw_out = thw_index_c(temp_out, hum_out, ws_kmh)
            emc_in = emc_percent(temp_in, hum_in)
            air_dens = air_density_davis(temp_in, hum_in, bar_hpa)
            hdd, cdd = degree_days_c(temp_out, arc_int)

            fecha_str = f"{timestamp.day:02d}/{timestamp.month:02d}/{timestamp.year:04d}"
            hora_str = f"{timestamp.hour:02d}:{timestamp.minute:02d}"

            records[key] = [
                fecha_str, hora_str, temp_out, temp_hi, temp_lo,
                hum_out, dew_out, ws_kmh, wd_str, wind_run,
                hi_ws_kmh, hi_wd_str, w_chill, h_idx_out, thw_out,
                None,  # THSW no se almacena en WLK estándar
                bar_hpa, rain_mm, rain_rate, sol_rad,
                sol_energy, hi_sol_rad, uv_idx, uv_dose, hi_uv_idx,
                hdd, cdd, temp_in, hum_in, dew_in,
                h_idx_in, emc_in, air_dens, et_mm, wind_samp,
                wind_tx, iss_recept, arc_int,
            ]

    return records


# ==============================================================================
# Lectura de downld08.txt / downld02.txt (complemento incremental)
# ==============================================================================
def parse_downld_txt(path: Path) -> Dict[Tuple[int, int, int, int, int], list]:
    """Lee un archivo downldXX.txt de WeatherLink y devuelve registros con clave (Y,M,D,H,m)."""
    records: Dict[Tuple[int, int, int, int, int], list] = {}
    if not path.exists():
        return records

    with open(path, "r", encoding="latin1", errors="ignore") as f:
        lines = f.readlines()

    for line in lines[3:]:
        parts = line.split()
        if len(parts) < 38:
            continue
        date_s, time_s = parts[0], parts[1]
        dm = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{2,4})$", date_s)
        tm = re.match(r"^(\d{1,2}):(\d{2})$", time_s)
        if not dm or not tm:
            continue
        day = int(dm.group(1))
        month = int(dm.group(2))
        year = int(dm.group(3))
        if year < 100:
            year += 2000 if year < 80 else 1900
        hour = int(tm.group(1))
        minute = int(tm.group(2))
        if hour == 24 and minute == 0:
            ts = dt.datetime(year, month, day) + dt.timedelta(days=1)
            year, month, day, hour, minute = ts.year, ts.month, ts.day, ts.hour, ts.minute

        key = (year, month, day, hour, minute)
        fecha_str = f"{day:02d}/{month:02d}/{year:04d}"
        hora_str = f"{hour:02d}:{minute:02d}"

        dir_v = None if parts[8] == "---" else parts[8]
        dir_m = None if parts[11] == "---" else parts[11]

        row = [
            fecha_str,
            hora_str,
            parse_float_or_none(parts[2]),   # Temp Ext
            parse_float_or_none(parts[3]),   # Temp Máx
            parse_float_or_none(parts[4]),   # Temp Mín
            parse_int_or_none(parts[5]),     # Hum Ext
            parse_float_or_none(parts[6]),   # Punto Rocío
            parse_float_or_none(parts[7]),   # Vel Viento
            dir_v,                           # Dir Viento
            parse_float_or_none(parts[9]),   # Wind Run
            parse_float_or_none(parts[10]),  # Vel Máx
            dir_m,                           # Dir Máx
            parse_float_or_none(parts[12]),  # Wind Chill
            parse_float_or_none(parts[13]),  # Heat Index
            parse_float_or_none(parts[14]),  # THW
            parse_float_or_none(parts[15]),  # THSW
            parse_float_or_none(parts[16]),  # Presión
            parse_float_or_none(parts[17]),  # Lluvia
            parse_float_or_none(parts[18]),  # Int Lluvia
            parse_int_or_none(parts[19]),    # Rad Solar
            parse_float_or_none(parts[20]),  # Energía Solar
            parse_int_or_none(parts[21]),    # Rad Solar Máx
            parse_float_or_none(parts[22]),  # UV
            parse_float_or_none(parts[23]),  # Dosis UV
            parse_float_or_none(parts[24]),  # UV Máx
            parse_float_or_none(parts[25]),  # Grados Día H
            parse_float_or_none(parts[26]),  # Grados Día C
            parse_float_or_none(parts[27]),  # Temp Int
            parse_int_or_none(parts[28]),    # Hum Int
            parse_float_or_none(parts[29]),  # Punto Rocío Int
            parse_float_or_none(parts[30]),  # Heat Int
            parse_float_or_none(parts[31]),  # EMC Int
            parse_float_or_none(parts[32]),  # Densidad Aire Int
            parse_float_or_none(parts[33]),  # ET
            parse_int_or_none(parts[34]),    # Muestras Viento
            parse_int_or_none(parts[35]),    # Tx Viento
            parse_float_or_none(parts[36]),  # Recepción ISS
            parse_int_or_none(parts[37]),    # Intervalo Arc
        ]
        records[key] = row

    return records


# ==============================================================================
# Agregación diaria
# ==============================================================================
def _avg(values: List[float], digits: int = 1) -> Optional[float]:
    return round(sum(values) / len(values), digits) if values else None


def _sum(values: List[float], digits: int = 2) -> Optional[float]:
    return round(sum(values), digits) if values else None


def compute_daily_rows(
    records: Dict[Tuple[int, int, int, int, int], list]
) -> List[list]:
    """Agrupa registros horarios/por intervalo por día calendario (Fecha)."""
    by_day: Dict[Tuple[int, int, int], List[list]] = defaultdict(list)
    for (y, m, d, _h, _mi), row in records.items():
        by_day[(y, m, d)].append(row)

    daily_rows: List[list] = []
    for (y, m, d) in sorted(by_day.keys()):
        rows = by_day[(y, m, d)]
        t_out = [r[2] for r in rows if r[2] is not None]
        t_hi = [r[3] for r in rows if r[3] is not None]
        t_lo = [r[4] for r in rows if r[4] is not None]
        hum = [r[5] for r in rows if r[5] is not None]
        dew = [r[6] for r in rows if r[6] is not None]
        ws = [r[7] for r in rows if r[7] is not None]
        w_run = [r[9] for r in rows if r[9] is not None]
        bar = [r[16] for r in rows if r[16] is not None]
        rain = [r[17] for r in rows if r[17] is not None]
        rain_rate = [r[18] for r in rows if r[18] is not None]
        sol = [r[19] for r in rows if r[19] is not None]
        sol_hi = [r[21] for r in rows if r[21] is not None]
        sol_en = [r[20] for r in rows if r[20] is not None]
        uv_hi = [r[24] for r in rows if r[24] is not None]
        uv_dose = [r[23] for r in rows if r[23] is not None]
        hdd = [r[25] for r in rows if r[25] is not None]
        cdd = [r[26] for r in rows if r[26] is not None]
        t_in = [r[27] for r in rows if r[27] is not None]
        hum_in = [r[28] for r in rows if r[28] is not None]
        et = [r[33] for r in rows if r[33] is not None]

        # Ráfaga máxima y su dirección
        max_gust = None
        max_gust_dir = None
        for r in rows:
            if r[10] is not None and (max_gust is None or r[10] > max_gust):
                max_gust = r[10]
                max_gust_dir = r[11]

        t_max = max(t_hi) if t_hi else (max(t_out) if t_out else None)
        t_min = min(t_lo) if t_lo else (min(t_out) if t_out else None)
        sol_max = max(sol_hi) if sol_hi else (max(sol) if sol else None)

        daily_rows.append([
            f"{d:02d}/{m:02d}/{y:04d}",
            y, m, d,
            len(rows),
            _avg(t_out, 1),
            round(t_max, 1) if t_max is not None else None,
            round(t_min, 1) if t_min is not None else None,
            _avg(hum, 1),
            int(max(hum)) if hum else None,
            int(min(hum)) if hum else None,
            _avg(dew, 1),
            _avg(bar, 1),
            round(max(bar), 1) if bar else None,
            round(min(bar), 1) if bar else None,
            _sum(rain, 2),
            round(max(rain_rate), 1) if rain_rate else None,
            _avg(ws, 1),
            round(max_gust, 1) if max_gust is not None else None,
            max_gust_dir,
            _sum(w_run, 2),
            _avg(sol, 1),
            int(sol_max) if sol_max is not None else None,
            _sum(sol_en, 2),
            round(max(uv_hi), 1) if uv_hi else None,
            _sum(uv_dose, 2),
            _sum(et, 2),
            _sum(hdd, 3),
            _sum(cdd, 3),
            _avg(t_in, 1),
            _avg(hum_in, 1),
        ])

    return daily_rows


# ==============================================================================
# Escritura rápida de Excel (write_only=True)
# ==============================================================================
def write_excel_fast(
    out_path: Path,
    sheet_title: str,
    columns: List[str],
    rows: List[list],
    col_widths: Optional[List[int]] = None,
) -> None:
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet(title=sheet_title)
    ws.freeze_panes = "A2"

    for idx, col_name in enumerate(columns, 1):
        letter = get_column_letter(idx)
        width = col_widths[idx - 1] if col_widths and idx - 1 < len(col_widths) else max(11, min(18, len(col_name) + 2))
        ws.column_dimensions[letter].width = width

    header_cells = []
    for col_name in columns:
        cell = WriteOnlyCell(ws, value=col_name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGN
        header_cells.append(cell)
    ws.append(header_cells)

    for row in rows:
        ws.append(row)

    tmp_path = out_path.with_suffix(".xlsx.tmp")
    wb.save(tmp_path)
    tmp_path.replace(out_path)


def save_daily_cache(year: int, daily_rows: List[list]) -> None:
    cache_dir = OUT_DIR / ".daily_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_file = cache_dir / f"{year}.json"
    cache_file.write_text(json.dumps(daily_rows, ensure_ascii=False), encoding="utf-8")


def load_daily_cache(year: int) -> Optional[List[list]]:
    cache_file = OUT_DIR / ".daily_cache" / f"{year}.json"
    if not cache_file.exists():
        return None
    try:
        return json.loads(cache_file.read_text(encoding="utf-8"))
    except Exception:
        return None


# ==============================================================================
# Persistencia de manifiesto y catálogo historico.json
# ==============================================================================
def load_manifest() -> dict:
    if not MANIFEST_PATH.exists():
        return {"wlk_hashes": {}, "txt_hashes": {}, "years": {}}
    try:
        return json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    except Exception:
        return {"wlk_hashes": {}, "txt_hashes": {}, "years": {}}


def save_manifest(manifest: dict) -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    MANIFEST_PATH.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2, sort_keys=True),
        encoding="utf-8",
    )


def format_size_mb(num_bytes: int) -> str:
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.0f} KB"
    return f"{num_bytes / (1024 * 1024):.2f} MB"


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Genera archivos Excel históricos desde wlk/ + downld08.txt / downld02.txt"
    )
    parser.add_argument(
        "--all",
        action="store_true",
        help="Reconstruye todos los años desde cero.",
    )
    args = parser.parse_args()

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    manifest = load_manifest() if not args.all else {"wlk_hashes": {}, "txt_hashes": {}, "years": {}}
    prev_wlk_hashes: Dict[str, str] = manifest.get("wlk_hashes", {})
    prev_txt_hashes: Dict[str, str] = manifest.get("txt_hashes", {})
    years_meta: Dict[str, dict] = manifest.get("years", {})

    # 1. Descubrir archivos .wlk agrupados por año
    wlk_files = sorted(WLK_DIR.glob("*.wlk"))
    wlk_by_year: Dict[int, List[Path]] = defaultdict(list)
    curr_wlk_hashes: Dict[str, str] = {}
    changed_years: set[int] = set()

    for p in wlk_files:
        m = re.match(r"^(\d{4})-(\d{2})\.wlk$", p.name, re.IGNORECASE)
        if not m:
            continue
        year = int(m.group(1))
        wlk_by_year[year].append(p)
        h = sha256_file(p)
        curr_wlk_hashes[p.name] = h
        if args.all or prev_wlk_hashes.get(p.name) != h:
            changed_years.add(year)

    # 2. Leer downld08.txt y downld02.txt (si cambiaron o en --all)
    curr_txt_hashes: Dict[str, str] = {}
    txt_changed = args.all
    for p in TXT_SOURCES:
        if p.exists():
            h = sha256_file(p)
            curr_txt_hashes[p.name] = h
            if prev_txt_hashes.get(p.name) != h:
                txt_changed = True

    txt_records_by_year: Dict[int, Dict[Tuple[int, int, int, int, int], list]] = defaultdict(dict)
    for p in reversed(TXT_SOURCES):  # downld02 primero, downld08 pisa si hay solapamiento
        if not p.exists():
            continue
        recs = parse_downld_txt(p)
        for key, row in recs.items():
            txt_records_by_year[key[0]][key] = row

    if txt_changed:
        for y in txt_records_by_year.keys():
            changed_years.add(y)

    # También regenerar cualquier año cuyo archivo Excel o caché diaria falte
    all_years = sorted(set(wlk_by_year.keys()) | set(txt_records_by_year.keys()))

    # Si cambió diciembre de algún año, su registro 24:00 corresponde al 01/01 del año siguiente
    for fname, h in curr_wlk_hashes.items():
        if prev_wlk_hashes.get(fname) != h:
            dm = re.match(r"^(\d{4})-12\.wlk$", fname, re.IGNORECASE)
            if dm:
                next_y = int(dm.group(1)) + 1
                if next_y in all_years:
                    changed_years.add(next_y)
    for y in all_years:
        xlsx_path = OUT_DIR / f"ema_cerrillos_{y}.xlsx"
        if not xlsx_path.exists() or load_daily_cache(y) is None:
            changed_years.add(y)

    if not changed_years and (OUT_DIR / DAILY_XLSX_NAME).exists() and CATALOG_PATH.exists():
        print("Sin cambios en wlk/, downld08.txt ni downld02.txt. Historial al día.")
        return

    print(f"Años totales detectados: {len(all_years)} ({all_years[0]}–{all_years[-1]})")
    print(f"Años a generar/actualizar: {sorted(changed_years)}")

    now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M")

    # 3. Procesar solo los años modificados
    for y in sorted(changed_years):
        # Cargar registros de todos los .wlk de ese año
        merged: Dict[Tuple[int, int, int, int, int], list] = {}
        # Primero los TXT (menor prioridad para registros ya confirmados en .wlk)
        if y in txt_records_by_year:
            merged.update(txt_records_by_year[y])
        # Luego los .wlk (fuente oficial de WeatherLink, sobrescribe duplicados).
        # Incluimos también diciembre del año anterior para capturar su registro 24:00
        # (que corresponde al 01/01/YYYY 00:00) y filtramos estrictamente por año calendario.
        wlk_candidates = list(wlk_by_year.get(y, []))
        prev_dec = WLK_DIR / f"{y - 1}-12.wlk"
        if prev_dec.exists():
            wlk_candidates.insert(0, prev_dec)
        for wlk_path in wlk_candidates:
            for key, row in parse_wlk_file(wlk_path).items():
                if key[0] == y:
                    merged[key] = row

        # Si por algún corte de internet había registros previos en el Excel del año
        # que ya no están ni en .wlk ni en downld08/02, preservarlos.
        existing_xlsx = OUT_DIR / f"ema_cerrillos_{y}.xlsx"
        if not args.all and existing_xlsx.exists() and y >= max(all_years) - 1:
            preserved = _load_existing_year_rows(existing_xlsx)
            for key, row in preserved.items():
                if key[0] == y and key not in merged:
                    merged[key] = row

        sorted_keys = sorted(merged.keys())
        hourly_rows = [merged[k] for k in sorted_keys]

        if not hourly_rows:
            continue

        out_xlsx = OUT_DIR / f"ema_cerrillos_{y}.xlsx"
        write_excel_fast(
            out_xlsx,
            sheet_title=f"EMA Cerrillos {y}",
            columns=HOURLY_COLUMNS,
            rows=hourly_rows,
        )

        daily_rows = compute_daily_rows(merged)
        save_daily_cache(y, daily_rows)

        # Detectar intervalos presentes en el año
        intervals = sorted({r[37] for r in hourly_rows if r[37] is not None})
        first_date = hourly_rows[0][0]
        last_date = hourly_rows[-1][0]
        file_size = out_xlsx.stat().st_size

        years_meta[str(y)] = {
            "anio": y,
            "archivo": f"historico/{out_xlsx.name}",
            "registros": len(hourly_rows),
            "dias": len(daily_rows),
            "desde": first_date,
            "hasta": last_date,
            "meses_wlk": len(wlk_by_year.get(y, [])),
            "intervalos_min": intervals,
            "tamano_bytes": file_size,
            "tamano_legible": format_size_mb(file_size),
            "actualizado": now_iso,
        }
        print(
            f"  [{y}] {len(hourly_rows):>6} reg | {len(daily_rows):>3} días | "
            f"{first_date} -> {last_date} | {format_size_mb(file_size)}"
        )

    # 4. Consolidar resumen diario histórico (2006–presente) desde caché liviana
    all_daily_map: Dict[Tuple[int, int, int], list] = {}
    for y in all_years:
        cached = load_daily_cache(y)
        if cached:
            for row in cached:
                all_daily_map[(row[1], row[2], row[3])] = row

    all_daily_rows = [all_daily_map[k] for k in sorted(all_daily_map.keys())]
    daily_xlsx_path = OUT_DIR / DAILY_XLSX_NAME
    write_excel_fast(
        daily_xlsx_path,
        sheet_title="Resumen Diario Histórico",
        columns=DAILY_COLUMNS,
        rows=all_daily_rows,
    )
    daily_size = daily_xlsx_path.stat().st_size
    print(
        f"  [DIARIO] {len(all_daily_rows):>5} días | "
        f"{all_daily_rows[0][0]} -> {all_daily_rows[-1][0]} | {format_size_mb(daily_size)}"
    )

    # 5. Guardar manifest y catálogo historico.json
    manifest["wlk_hashes"] = curr_wlk_hashes
    manifest["txt_hashes"] = curr_txt_hashes
    manifest["years"] = years_meta
    save_manifest(manifest)

    anios_list = [years_meta[str(y)] for y in sorted(all_years, reverse=True) if str(y) in years_meta]
    total_registros = sum(it["registros"] for it in anios_list)
    catalog = {
        "estacion": ESTACION_NOMBRE,
        "actualizado": now_iso,
        "total_anios": len(anios_list),
        "total_dias": len(all_daily_rows),
        "total_registros": total_registros,
        "rango": {
            "desde": all_daily_rows[0][0] if all_daily_rows else "",
            "hasta": all_daily_rows[-1][0] if all_daily_rows else "",
        },
        "resumen_diario": {
            "archivo": f"historico/{DAILY_XLSX_NAME}",
            "dias": len(all_daily_rows),
            "desde": all_daily_rows[0][0] if all_daily_rows else "",
            "hasta": all_daily_rows[-1][0] if all_daily_rows else "",
            "tamano_bytes": daily_size,
            "tamano_legible": format_size_mb(daily_size),
        },
        "anios": anios_list,
    }
    CATALOG_PATH.write_text(json.dumps(catalog, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Catálogo actualizado: {CATALOG_PATH.name} ({len(anios_list)} años, {total_registros} registros).")


def _load_existing_year_rows(xlsx_path: Path) -> Dict[Tuple[int, int, int, int, int], list]:
    """Lee filas existentes de un Excel anual para no perder días ante cortes > 8 días."""
    preserved: Dict[Tuple[int, int, int, int, int], list] = {}
    try:
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        ws = wb.active
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0 or not row or not row[0] or not row[1]:
                continue
            dm = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", str(row[0]).strip())
            tm = re.match(r"^(\d{1,2}):(\d{2})$", str(row[1]).strip())
            if not dm or not tm:
                continue
            key = (int(dm.group(3)), int(dm.group(2)), int(dm.group(1)), int(tm.group(1)), int(tm.group(2)))
            row_list = list(row[:len(HOURLY_COLUMNS)])
            if len(row_list) < len(HOURLY_COLUMNS):
                row_list.extend([None] * (len(HOURLY_COLUMNS) - len(row_list)))
            preserved[key] = row_list
        wb.close()
    except Exception as exc:
        print(f"Aviso: no se pudo leer {xlsx_path.name} para preservación incremental: {exc}")
    return preserved


if __name__ == "__main__":
    main()
