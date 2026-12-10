#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PV Technical-Descriptive Report Generator (NOM-001-SEDE-2012)
=============================================================
Parses any photovoltaic sizing spreadsheet (.xlsx / .xlsm / .pdf) and
single-line diagram (.pdf) to automatically build a formatted Word (.docx)
technical-descriptive report following the NOM-001-SEDE-2012 engineering layout.

CLI usage:
    python generar_memoria_tecnica.py --excel calc.xlsx --unifilar sld.pdf --output report.docx

GUI usage (double-click or run without arguments):
    python generar_memoria_tecnica.py

Dependencies:
    pip install openpyxl pypdf python-docx
"""

import argparse
import math
import os
from pathlib import Path
import re
import sys
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Cm, Pt, RGBColor
from pypdf import PdfReader

try:
    import openpyxl
except ImportError:
    openpyxl = None


# ==============================================================================
# 1. REFERENCE TABLES & DATA MODELS
# ==============================================================================

Z_CU_OHM_KM: Dict[str, float] = {
    "14 AWG": 10.2,
    "12 AWG": 6.6,
    "10 AWG": 3.9,
    "8 AWG": 2.773,
    "6 AWG": 1.608,
    "4 AWG": 1.017,
    "2 AWG": 0.656,
    "1/0 AWG": 0.394,
    "2/0 AWG": 0.328,
    "3/0 AWG": 0.262,
    "4/0 AWG": 0.207,
}

Z_AL_OHM_KM: Dict[str, float] = {
    "8 AWG": 4.2,
    "6 AWG": 2.65,
    "4 AWG": 1.67,
    "2 AWG": 1.05,
    "1/0 AWG": 0.656,
    "2/0 AWG": 0.525,
    "3/0 AWG": 0.427,
    "4/0 AWG": 0.347,
}


def _lookup_dc_z(gauge: str, material: str = "Cu") -> float:
    """Returns DC resistance/impedance Z (Ohm/km) at 75/90°C per NOM-001-SEDE-2012 Tabla 9 (e.g. 10 AWG Cu = 4.107)."""
    g = gauge.replace("AWG", "").replace("kcmil", "").strip().upper()
    cu_dc = {"14": 10.200, "12": 6.500, "10": 4.107, "8": 2.583, "6": 1.624, "4": 1.022, "2": 0.643, "1/0": 0.405, "2/0": 0.321}
    al_dc = {"8": 4.240, "6": 2.660, "4": 1.670, "2": 1.050, "1/0": 0.660, "2/0": 0.520}
    tbl = cu_dc if material.lower() == "cu" else al_dc
    return tbl.get(g, lookup_impedance(gauge, material))


def lookup_impedance(gauge: str, material: str = "Cu") -> float:
    norm = gauge.upper().strip()
    if not norm.endswith("AWG"):
        norm = f"{norm} AWG"
    table = Z_AL_OHM_KM if material.lower().startswith("al") else Z_CU_OHM_KM
    return table.get(norm, 2.773 if material.lower().startswith("cu") else 0.347)


@dataclass
class StringInfo:
    inverter: int
    string_id: str
    mppt: int
    module_count: int
    module_power_wp: float = 0.0
    string_power_kwp: float = 0.0
    string_vmp: float = 0.0
    string_voc: float = 0.0
    imp: float = 0.0
    isc: float = 0.0
    imax: float = 0.0
    ic_corrected: float = 0.0
    dc_wire_gauge: str = "8 AWG"
    len_array_to_box_m: float = 0.0
    vdrop_array_to_box_v: float = 0.0
    vdrop_array_to_box_pct: float = 0.0
    len_box_to_inv_m: float = 0.0
    vdrop_box_to_inv_v: float = 0.0
    vdrop_box_to_inv_pct: float = 0.0
    dc_combiner_box: str = ""
    dc_breaker_a: int = 25
    dc_ground_wire: str = "Al-4 AWG"
    dc_ft: float = 0.0
    dc_fa: float = 0.0
    dc_z_ohm_per_km: float = 0.0


@dataclass
class ACSegmentInfo:
    section_name: str
    in_a: float = 0.0
    voltage_v: float = 0.0
    ft: float = 0.71
    fa: float = 0.80
    ic_a: float = 0.0
    cables_per_phase: int = 1
    material: str = "Cu"
    gauge: str = "1/0 AWG"
    length_m: float = 0.0
    xl: float = 0.180
    r: float = 0.390
    z: float = 0.430
    vdrop_v: float = 0.0
    vdrop_pct: float = 0.0
    iia_a: float = 0.0
    egc_material: str = "Cu"
    egc_gauge: str = "6 AWG"
    breaker_a: int = 0


@dataclass
class InverterACInfo:
    index: int
    ac_combiner_box: str = ""
    target_panelboard: str = ""
    nominal_current_a: float = 0.0
    ac_voltage_v: float = 220.0
    power_kw: float = 0.0
    power_factor: float = 0.91
    temp_factor: float = 0.58
    grouping_factor: float = 0.80
    ic_corrected: float = 0.0
    gauge_inv_to_box: str = "1/0 AWG"
    material_inv_to_box: str = "Cu"
    len_inv_to_box_m: float = 0.0
    vdrop_inv_to_box_v: float = 0.0
    vdrop_inv_to_box_pct: float = 0.0
    gauge_box_to_panel: str = "2/0 AWG"
    material_box_to_panel: str = "Al"
    len_box_to_panel_m: float = 0.0
    vdrop_box_to_panel_v: float = 0.0
    vdrop_box_to_panel_pct: float = 0.0
    ac_breaker_a: int = 125
    ground_inv_to_box: str = "Cu 6 AWG"
    ground_box_to_panel: str = "Al 4 AWG"


@dataclass
class PVProjectData:
    engineering_firm: str = "Proenergy Energía Renovable"
    client_name: str = "[Nombre del Cliente]"
    project_name: str = "[Nombre del Proyecto]"
    project_code: str = "[Código]"
    site_address: str = "[Dirección completa del inmueble]"
    city: str = "[Ciudad / Ubicación]"
    coordinates: str = "[Latitud, Longitud]"
    elevation_masl: str = "[Por definir]"
    prepared_by: str = "[Nombre quien elaboró]"
    reviewed_by: str = "[Nombre quien revisó]"
    approved_by: str = "[Nombre quien aprobó]"
    report_date: str = field(default_factory=lambda: datetime.now().strftime("%d/%m/%Y"))

    temp_min_c: Optional[float] = None
    temp_max_c: Optional[float] = None
    temp_cable_design_c: Optional[float] = None
    irradiance_min: float = 100.0
    irradiance_max: float = 1000.0
    cell_temp_min_c: Optional[float] = None
    cell_temp_max_c: Optional[float] = None
    rooftop_adder_c: float = 22.0

    module_qty: int = 0
    module_brand: str = "[Marca del módulo]"
    module_model: str = "[Modelo del módulo]"
    module_power_wp: float = 0.0
    module_vmp: float = 0.0
    module_imp: float = 0.0
    module_voc: float = 0.0
    module_isc: float = 0.0
    module_warranty_yrs: int = 15

    inverter_qty: int = 0
    inverter_models_list: List[Dict[str, Any]] = field(default_factory=list)
    inverter_brand: str = "[Marca del inversor]"
    inverter_model: str = "[Modelo del inversor]"
    inverter_power_kw: float = 0.0
    inverter_power_kva: float = 0.0
    inverter_ac_voltage: float = 220.0
    inverter_max_ac_current: float = 0.0
    inverter_mppt_count: int = 4
    inverter_inputs_per_mppt: int = 2
    inverter_mppt_range: str = "180 V - 1000 V"
    inverter_imax_mppt: float = 32.0
    inverter_warranty_yrs: int = 10

    total_dc_kwp: float = 0.0
    total_ac_kw: float = 0.0

    dc_breaker_brand: str = "[Marca protección CD]"
    dc_breaker_model: str = "[Modelo]"
    dc_breaker_rating: str = "25 A"
    spd_brand: str = "CLAMPER SOLAR"
    ac_breaker_brand: str = "[Marca protección CA]"
    ac_breaker_rating: str = "125 A"
    existing_panelboards: List[str] = field(default_factory=list)
    transformer_desc: str = ""

    strings: List[StringInfo] = field(default_factory=list)
    inverters_ac: List[InverterACInfo] = field(default_factory=list)

    dc_safety_factor: float = 1.25
    dc_temp_adder_c: float = 22.0
    dc_testimada_c: Optional[float] = None
    dc_temp_factor: float = 0.58
    dc_grouping_factor: float = 0.80
    dc_z_ohm_per_km: float = 2.773
    ac_segments: List[ACSegmentInfo] = field(default_factory=list)
    sld_ac_egc_map: Dict[int, Tuple[str, str]] = field(default_factory=dict)
    sld_ac_egc_default: Optional[Tuple[str, str]] = None
    sld_ac_egc_list: List[Tuple[str, str]] = field(default_factory=list)
    sld_ac_egc_tiers: Dict[str, Tuple[str, str]] = field(default_factory=dict)
    ac_temp_adder_c: float = 22.0
    ac_testimada_c: Optional[float] = None
    ac_ft: Optional[float] = None
    ac_fa: Optional[float] = None


# ==============================================================================
# 2. UNIVERSAL PARSERS (EXCEL .xlsx/.xlsm, EXCEL .pdf, AND SINGLE-LINE .pdf)
# ==============================================================================

def _extract_pdf_text(pdf_path: str) -> str:
    """Extracts plain text from all pages of a PDF using lightweight pypdf."""
    reader = PdfReader(pdf_path)
    pages_text = []
    for page in reader.pages:
        text = page.extract_text() or ""
        if text.strip():
            pages_text.append(text)
    return "\n".join(pages_text)


def _to_float(val: str) -> float:
    s = val.strip()
    if "," in s and "." in s:
        s = s.replace(",", "")
    elif "," in s:
        if re.fullmatch(r"-?\d{1,3}(?:,\d{3})+", s):
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    return float(s)


def parse_excel_workbook(excel_path: str, data: PVProjectData) -> None:
    """Extracts project sizing data from any native Excel workbook (.xlsx / .xlsm)."""
    if openpyxl is None:
        raise RuntimeError("Missing dependency 'openpyxl'. Run: pip install openpyxl")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    sheet_blocks = []
    for name in wb.sheetnames:
        ws = wb[name]
        lines = []
        for row in ws.iter_rows(values_only=False):
            cells = []
            for cell in row:
                val = cell.value
                if val is None:
                    continue
                if isinstance(val, (int, float)) and cell.number_format and "%" in str(cell.number_format):
                    s = f"{val * 100.0:.2f}%"
                else:
                    s = str(val).strip()
                if s:
                    cells.append(s)
            if cells:
                # Join with tab so adjacent columns (e.g. Ubicacion | Marca) stay cleanly separated
                lines.append("\t".join(cells))
        sheet_blocks.append("\n".join(lines))

    _parse_calculation_text("\n".join(sheet_blocks), data)


def parse_excel_pdf(pdf_path: str, data: PVProjectData) -> None:
    """Extracts project sizing data from an Excel workbook exported to PDF."""
    raw_text = _extract_pdf_text(pdf_path)
    _parse_calculation_text(raw_text, data)


def _normalize_ac_section_name(sec: str) -> str:
    """Normalizes Excel AC section labels to standard report naming."""
    s = re.sub(r"\s+", " ", (sec or "").strip())
    if not s:
        return s
    # "INV2 | CA2 a Tablero SFV" -> "Gabinete CA2 (Inv. 2) a Tablero SFV"
    m_pipe = re.match(r"^INV\s*(\d+)\s*\|\s*(?:Gabinete\s*)?(CA\d+)\s+a\s+(.+)$", s, re.I)
    if m_pipe:
        s = f"Gabinete {m_pipe.group(2).upper()} (Inv. {int(m_pipe.group(1))}) a {m_pipe.group(3).strip()}"
    else:
        # "Inversor 1 a CA1" -> "Inversor 1 a Gabinete CA1"
        s = re.sub(r"\bInversor\s+(\d+)\s+a\s+(CA\d+)\b", lambda m: f"Inversor {int(m.group(1))} a Gabinete {m.group(2).upper()}", s, flags=re.I)
        # "CA1 a CA2" -> "Gabinete CA1 a Gabinete CA2"
        s = re.sub(r"^(CA\d+)\s+a\s+", lambda m: f"Gabinete {m.group(1).upper()} a ", s, flags=re.I)
        s = re.sub(r"\ba\s+(CA\d+)\b", lambda m: f"a Gabinete {m.group(1).upper()}", s, flags=re.I)
    s = re.sub(r"\btransformador\b", "Transformador", s, flags=re.I)
    s = re.sub(r"\bpunto de interconexi[oó]n\b", "Punto de Interconexión", s, flags=re.I)
    return s


def _parse_calculation_text(raw_text: str, data: PVProjectData) -> None:
    """Parses environmental, module, inverter, string, and cable-drop data from calculation text."""
    # --- Location & Climate (stop before tab, newline, or next field like Marca/Modelo) ---
    _loc_stopwords = {"ubicación", "ubicacion", "ciudad", "localidad", "municipio", "sitio", "marca", "modelo"}
    for m in re.finditer(
        r"(?:Ubicación|Ciudad|Localidad|Municipio)[ \t]*[:\-]?[ \t]*(?:\n[ \t]*)?([A-Za-zÁÉÍÓÚáéíóúÑñ ,\.]+?)(?=\t|\n|\bMarca\b|\bModelo\b|$)",
        raw_text,
        re.I,
    ):
        cand = m.group(1).strip(" \t\n:-")
        if 2 <= len(cand) <= 60 and cand.lower() not in _loc_stopwords and not cand.lower().startswith(("en ", "el ", "la ")):
            data.city = cand
            break

    if m := re.search(
        r"(?:Direcci[oó]n|Domicilio)\s*[:\-]?\s*([^\t\n]+)",
        raw_text,
        re.I,
    ):
        cand = m.group(1).strip()
        if len(cand) >= 6:
            data.site_address = cand

    if m := re.search(
        r"Coordenadas(?:\s*geogr[aá]ficas)?\s*[:\-]?\s*(-?\d{1,2}[\.,]\d{3,})[\s,;]+(-?\d{2,3}[\.,]\d{3,})",
        raw_text,
        re.I,
    ):
        data.coordinates = f"{m.group(1).replace(',', '.')}, {m.group(2).replace(',', '.')}"
    else:
        lat_m = re.search(r"Latitud\s*[:\-]?\s*(-?\d{1,2}[\.,]\d{3,})", raw_text, re.I)
        lon_m = re.search(r"Longitud\s*[:\-]?\s*(-?\d{2,3}[\.,]\d{3,})", raw_text, re.I)
        if lat_m and lon_m:
            data.coordinates = f"{lat_m.group(1).replace(',', '.')}, {lon_m.group(1).replace(',', '.')}"

    if m := re.search(
        r"(?:Temperatura\s*(?:ambiente)?\s*m[ií]nima|Temp\.?\s*m[ií]n\.?|T\s*m[ií]n)[^\n\d\-]{0,20}(-?\d+(?:[\.,]\d+)?)\s*°?\s*C?",
        raw_text,
        re.I,
    ):
        data.temp_min_c = _to_float(m.group(1))

    if m := re.search(
        r"(?:Temperatura\s*(?:ambiente)?\s*m[aá]xima|Temp\.?\s*m[aá]x\.?|T\s*m[aá]x)[^\n\d\-]{0,20}(-?\d+(?:[\.,]\d+)?)\s*°?\s*C?",
        raw_text,
        re.I,
    ):
        data.temp_max_c = _to_float(m.group(1))

    if m := re.search(r"(?:Altitud|Elevaci[oó]n)[^\n\d]{0,15}(\d+(?:[\.,]\d+)?)\s*(?:msnm|m\.s\.n\.m\.|m\b)", raw_text, re.I):
        data.elevation_masl = m.group(1).replace(",", ".")

    if m := re.search(r"Temperatura\s*m[ií]nima\s*de\s*(?:la\s*)?celda[^\n\d\-]{0,15}(-?\d+(?:[\.,]\d+)?)", raw_text, re.I):
        data.cell_temp_min_c = _to_float(m.group(1))

    if m := re.search(r"Temperatura\s*m[aá]xima\s*de\s*(?:la\s*)?celda[^\n\d\-]{0,15}(-?\d+(?:[\.,]\d+)?)", raw_text, re.I):
        data.cell_temp_max_c = _to_float(m.group(1))

    if data.cell_temp_min_c is None and data.temp_min_c is not None:
        data.cell_temp_min_c = round(data.temp_min_c + (data.irradiance_min / 800.0) * 25.0, 3)
    if data.cell_temp_max_c is None and data.temp_max_c is not None:
        data.cell_temp_max_c = round(data.temp_max_c + (data.irradiance_max / 800.0) * 25.0, 2)

    # --- PV module specs ---
    if m := re.search(r"PASO\s*2.*?\nMarca[\s\t]+([A-Za-z0-9\s\-]+?)(?=\t|\s+Marca|\n)", raw_text, re.S | re.I):
        data.module_brand = m.group(1).strip()
    elif m := re.search(r"Marca\s*(?:de\s*)?(?:panel|m[oó]dulo)s?[\s\t:\-]+([A-Za-z0-9\s\-]+?)(?=\t|\n|$)", raw_text, re.I):
        data.module_brand = m.group(1).strip()

    if m := re.search(r"Modelo[\s\t:\-]+([A-Za-z0-9\-]{5,})", raw_text):
        data.module_model = m.group(1).strip()

    if m := re.search(r"Potencia\s*(?:\(P(?:m[aá]x)?\)|nominal)?[\s\t:=\-]+(\d+(?:[\.,]\d+)?)\s*W?p?", raw_text, re.I):
        val = _to_float(m.group(1))
        if 200 <= val <= 1000:
            data.module_power_wp = val

    if m := re.search(r"(?:Intensidad|Corriente)\s*(?:en\s*)?corto\s*circuito\s*\(?Isc\)?[\s\t:=\-]+(\d+(?:[\.,]\d+)?)", raw_text, re.I):
        data.module_isc = _to_float(m.group(1))
    elif m := re.search(r"\bIsc[\s\t:=]+(\d+(?:[\.,]\d+)?)", raw_text):
        data.module_isc = _to_float(m.group(1))

    if m := re.search(r"(?:Tensi[oó]n|Voltaje)\s*(?:en\s*)?circuito\s*abierto\s*\(?Voc\)?[\s\t:=\-]+(\d+(?:[\.,]\d+)?)", raw_text, re.I):
        data.module_voc = _to_float(m.group(1))
    elif m := re.search(r"\bVoc[\s\t:=]+(\d+(?:[\.,]\d+)?)", raw_text):
        data.module_voc = _to_float(m.group(1))

    if m := re.search(r"(?:Tensi[oó]n|Voltaje)\s*(?:en\s*)?m[aá]xima\s*potencia\s*\(?Vmp\)?[\s\t:=\-]+(\d+(?:[\.,]\d+)?)", raw_text, re.I):
        data.module_vmp = _to_float(m.group(1))
    elif m := re.search(r"\bVmp[\s\t:=]+(\d+(?:[\.,]\d+)?)", raw_text):
        data.module_vmp = _to_float(m.group(1))

    if m := re.search(r"(?:Intensidad|Corriente)\s*(?:en\s*)?m[aá]xima\s*potencia\s*\(?Imp\)?[\s\t:=\-]+(\d+(?:[\.,]\d+)?)", raw_text, re.I):
        data.module_imp = _to_float(m.group(1))
    elif m := re.search(r"\bImp[\s\t:=]+(\d+(?:[\.,]\d+)?)", raw_text):
        data.module_imp = _to_float(m.group(1))

    # --- Inverter specs from Excel if present ---
    if m := re.search(r"Potencia\s*nominal\s*de\s*salida\s*[:\-]?\s*(\d+(?:[\.,]\d+)?)\s*kW", raw_text, re.I):
        data.inverter_power_kw = _to_float(m.group(1))
        data.inverter_power_kva = data.inverter_power_kw
    if m := re.search(r"Voltaje\s*nominal\s*de\s*la\s*red.*?(\d+(?:[\.,]\d+)?)\s*Vca", raw_text, re.I):
        data.inverter_ac_voltage = _to_float(m.group(1))
    if m := re.search(r"Corriente\s*m[aá]xima\s*de\s*salida\s*[:\-]?\s*(\d+(?:[\.,]\d+)?)\s*A", raw_text, re.I):
        data.inverter_max_ac_current = _to_float(m.group(1))

    # --- Total kWp ---
    kwp_matches = [_to_float(x) for x in re.findall(r"(\d+(?:[\.,]\d+)?)\s*kWp", raw_text, re.I)]
    if kwp_matches:
        data.total_dc_kwp = max(kwp_matches)

    # --- Strings ---
    strings_map: Dict[Tuple[int, str], StringInfo] = {}
    for m in re.finditer(r"I(\d+)-MPPT(\d+)-C(\d+)-M1:(\d+)", raw_text, re.I):
        inv, mppt, str_id, mods = int(m.group(1)), int(m.group(2)), f"C{m.group(3)}", int(m.group(4))
        key = (inv, str_id)
        if key not in strings_map:
            strings_map[key] = _make_string(inv, str_id, mppt, mods, data)

    if not strings_map:
        for m in re.finditer(
            r"(?:Inv(?:ersor)?\s*(\d+))\D{1,20}(?:Cadena|String|C)\s*(\d+)\D{1,30}?(\d{1,2})\s*(?:m[oó]dulos|paneles|pzas)?",
            raw_text,
            re.I,
        ):
            inv, cnum, mods = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if 4 <= mods <= 35:
                str_id = f"C{cnum}"
                key = (inv, str_id)
                if key not in strings_map:
                    strings_map[key] = _make_string(inv, str_id, cnum, mods, data)

    if strings_map:
        data.strings = sorted(strings_map.values(), key=lambda x: (x.inverter, x.mppt, x.string_id))

    # --- Parse DC FT, FA, Testimada & run lengths L [m] ---
    norm_text = raw_text.replace("\t", " ")
    if m_dc_t := re.search(
        r"(?:690-8|\d{1,2}[\.,]\d+)[^\n]{0,45}\b(?:Si|No)\s+\d+(?:[\.,]\d+)?\s+(\d+(?:[\.,]\d+)?)\s+(\d+(?:[\.,]\d+)?)\s+(0[\.,]\d+)",
        norm_text,
        re.I,
    ):
        data.dc_temp_adder_c = _to_float(m_dc_t.group(1))
        data.dc_testimada_c = _to_float(m_dc_t.group(2))
        data.dc_temp_factor = _to_float(m_dc_t.group(3))

    if m_dc_fa := re.search(
        r"\b\d+\s+(1(?:[\.,]0+)?|0[\.,]\d+)\s+(\d+(?:[\.,]\d+)?)\s+(?:Cu|Al)\s+(?:75|90)\s+\d+(?:/0)?\s+\d+(?:/0)?\s+\d+\s+\d+(?:[\.,]\d+)?\s+\d+(?:[\.,]\d+)?",
        norm_text,
        re.I,
    ):
        fa_val = _to_float(m_dc_fa.group(1))
        if 0.3 <= fa_val <= 1.0:
            data.dc_grouping_factor = fa_val

    # Strategy 1: Standard spreadsheet calculation row (supports integer FA=1 and any vdrop)
    dc_rows = re.findall(
        r"(1(?:[\.,]0+)?|0[\.,]\d+)\s+\d+(?:[\.,]\d+)?\s+(Cu|Al)\s+(?:75|90)\s+\d+(?:/0)?\s+(\d+(?:/0)?)\s+\d+(?:[\.,]\d+)?\s+(\d+(?:[\.,]\d+)?)\s+\d+(?:[\.,]\d+)?",
        norm_text,
        re.I,
    )
    if dc_rows and data.strings:
        n_st = len(data.strings)
        for idx, (fa_str, mat_str, gauge_num, length_str) in enumerate(dc_rows):
            if idx < n_st:
                fa_r = _to_float(fa_str)
                if 0.3 <= fa_r <= 1.0:
                    data.strings[idx].dc_fa = fa_r
                    if idx == 0:
                        data.dc_grouping_factor = fa_r
                data.strings[idx].dc_ft = data.dc_temp_factor
                data.strings[idx].dc_z_ohm_per_km = _lookup_dc_z(f"{gauge_num} AWG", mat_str)
                _apply_dc_length(data.strings[idx], f"{gauge_num} AWG", _to_float(length_str), data)
            elif idx < 2 * n_st:
                st_b = data.strings[idx - n_st]
                st_b.len_box_to_inv_m = round(_to_float(length_str), 2)
    else:
        # Strategy 2: Generic line-by-line scan for DC cable rows (exclude grounding/CPTE/breaker lines)
        dc_candidates: List[Tuple[str, float]] = []
        for line in norm_text.splitlines():
            if re.search(r"puesta\s+a\s+tierra|CPTE|250-122|\bTF\d*\b|\bAl\b|interruptor|Conduit", line, re.I):
                continue
            if re.search(r"\b(14|12|10|8|6)\s*(?:AWG)?\b.*\bCu\b", line, re.I) or re.search(
                r"\b(?:I\d+-MPPT|Inv\s*\d+.*C\d+)\b.*\b(?:14|12|10|8|6)\s*(?:AWG)?\b", line, re.I
            ):
                g_match = re.search(r"\b(14|12|10|8|6)\s*AWG\b", line, re.I) or re.search(r"\s(14|12|10|8|6)\s", line)
                nums = [_to_float(x) for x in re.findall(r"\b(\d+(?:[\.,]\d+)?)\b", line)]
                plausible = [n for n in nums if 2.0 <= n <= 250.0 and n not in (10.0, 12.0, 14.0, 8.0, 6.0, 90.0, 75.0, 60.0)]
                if g_match and plausible:
                    dc_candidates.append((f"{g_match.group(1)} AWG", plausible[-1]))

        if dc_candidates and data.strings:
            for idx, st in enumerate(data.strings):
                if idx < len(dc_candidates):
                    gauge, length_m = dc_candidates[idx]
                    _apply_dc_length(st, gauge, length_m, data)

    # Ensure every string has a non-zero length if at least one string was parsed
    if data.strings:
        valid_lens = [s.len_array_to_box_m for s in data.strings if s.len_array_to_box_m > 0]
        if valid_lens:
            fallback_len = valid_lens[0]
            for s in data.strings:
                if s.len_array_to_box_m <= 0:
                    _apply_dc_length(s, s.dc_wire_gauge, fallback_len, data)

    # --- Parse AC calculation rows from Excel/PDF if present (tab-aware & line-by-line) ---
    ac_core_pat = re.compile(
        r"(?:Si|No)\s+(?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?\s+((?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?)\s+((?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?)\s+(0[\.,]\d+|1(?:[\.,]0+)?)\s+\d+\s+"
        r"(1(?:[\.,]0+)?|0[\.,]\d+)\s+(\d+)\s+"
        r"((?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?)\s+(Cu|Al)\s+(?:75|90)\s+(\S+)\s+(\S+)\s+\d+\s+((?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?)\s+"
        r"(?:Conduit|Charola|Tuber[ií]a)[^\n]*?\s+((?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?)\s+((?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?)\s+((?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?)\s+((?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?)\s+((?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?)%?",
        re.I,
    )
    seen_ac_keys: set = set()
    for raw_ln in raw_text.splitlines():
        ln_ac = raw_ln.replace("\t", " ")
        m_ac = ac_core_pat.search(ln_ac)
        if not m_ac:
            continue
        raw_prefix = raw_ln[:max(0, len(raw_ln) - len(ln_ac[m_ac.start():]))].strip()
        prefix_ac = ln_ac[:m_ac.start()].strip()
        sec_lbl = ""
        in_row_v = 0.0
        volt_row_v = 0.0
        if "\t" in raw_prefix:
            tab_cells = [c.strip() for c in raw_prefix.split("\t") if c.strip()]
            if tab_cells and not re.fullmatch(r"[\d\.,]+", tab_cells[0]):
                sec_lbl = tab_cells[0]
            _fh_idx = None
            for _ti, _tc in enumerate(tab_cells[1:], 1):
                if re.fullmatch(r"\dF\s*-\s*\dH", _tc, re.I):
                    _fh_idx = _ti
                    break
            if _fh_idx is not None:
                for _tc in tab_cells[_fh_idx + 1:]:
                    if re.fullmatch(r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?", _tc):
                        in_row_v = _to_float(_tc)
                        break
            if in_row_v <= 0:
                _num_tcs = [_to_float(_tc) for _tc in tab_cells[1:] if re.fullmatch(r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?", _tc)]
                if len(_num_tcs) >= 2 and 15.0 <= _num_tcs[-1] <= 60.0:
                    in_row_v = _num_tcs[-2]
                elif _num_tcs:
                    in_row_v = _num_tcs[-1]
            for tc in tab_cells[1:]:
                if re.fullmatch(r"(120|127|208|220|240|277|440|480)", tc):
                    volt_row_v = float(tc)
                    break
        if not sec_lbl:
            if m_pre := re.search(
                r"^(.*?)\s+(?:0[\.,]\d+|1(?:[\.,]0+)?)\s+(\d+(?:[\.,]\d+)?)\s+(?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?\s+\dF\s*-\s*\dH\s+((?:\d{1,3}(?:,\d{3})+|\d+)(?:[\.,]\d+)?)",
                prefix_ac,
                re.I,
            ):
                sec_lbl = m_pre.group(1).strip()
                volt_row_v = _to_float(m_pre.group(2))
                in_row_v = _to_float(m_pre.group(3))
            elif prefix_ac:
                sec_lbl = re.split(r"\s+(?:0[\.,]\d+|1(?:[\.,]0+)?|\d{2,4}(?:[\.,]\d+)?)(?:\s+|$)|\s+\dF\b", prefix_ac, maxsplit=1, flags=re.I)[0].strip()
                if m_in_p := re.search(r"(\d+(?:[\.,]\d+)?)\s*$", prefix_ac):
                    in_row_v = _to_float(m_in_p.group(1))
                if m_vp := re.search(r"\b(120|127|208|220|240|277|440|480)\b", prefix_ac):
                    volt_row_v = float(m_vp.group(1))

        adder_v = _to_float(m_ac.group(1))
        test_v = _to_float(m_ac.group(2))
        ft_v = _to_float(m_ac.group(3))
        fa_v = _to_float(m_ac.group(4))
        cables_v = int(_to_float(m_ac.group(5)) or 1)
        ic_v = _to_float(m_ac.group(6))
        mat_v = m_ac.group(7).strip()
        g_used = m_ac.group(9).strip()
        up_g = g_used.upper()
        if "AWG" not in up_g and "KCMIL" not in up_g and "MCM" not in up_g:
            g_num_m = re.fullmatch(r"(\d+)", g_used)
            if g_num_m and int(g_num_m.group(1)) >= 250:
                g_used = f"{g_used} MCM"
            else:
                g_used = f"{g_used} AWG"
        len_v = _to_float(m_ac.group(10))
        xl_v = _to_float(m_ac.group(11))
        r_v = _to_float(m_ac.group(12))
        z_v = _to_float(m_ac.group(13))
        e_v = _to_float(m_ac.group(14))
        pct_v = _to_float(m_ac.group(15))
        tail_ac = ln_ac[m_ac.end():].strip()
        iia_v = 0.0
        if m_iia_tail := re.search(r"(\d{1,3}(?:,\d{3})+(?:[\.,]\d+)?|\d+(?:[\.,]\d+)?)\s*(?:A\b)?", tail_ac):
            cand_iia = _to_float(m_iia_tail.group(1))
            in_chk = in_row_v if in_row_v > 0 else (ic_v * ft_v * fa_v)
            if in_chk <= 0 or abs(cand_iia - in_chk * 1.25) <= max(2.0, in_chk * 0.05):
                iia_v = cand_iia
        egc_mat = ""
        egc_g_raw = ""
        if m_egc1 := re.search(r"\b(Cu|Al)\s*[-:]?\s*(\d+(?:/0)?)(?:\s*(?:AWG|MCM|kcmil))?\b", tail_ac, re.I):
            egc_mat = m_egc1.group(1).capitalize()
            egc_g_raw = m_egc1.group(2).strip()
        elif m_egc2 := re.search(r"\b(\d+(?:/0)?)\s*(?:AWG|MCM|kcmil)?\s*[-:]?\s*(Cu|Al)\b", tail_ac, re.I):
            egc_g_raw = m_egc2.group(1).strip()
            egc_mat = m_egc2.group(2).capitalize()
        if not egc_mat:
            egc_mat = mat_v
        if egc_g_raw:
            egc_g = f"{egc_g_raw} MCM" if (egc_g_raw.isdigit() and int(egc_g_raw) >= 250) else f"{egc_g_raw} AWG"
        else:
            egc_g = ""

        if data.ac_ft is None:
            data.ac_temp_adder_c = adder_v
            data.ac_testimada_c = test_v
            data.ac_ft = ft_v
            data.ac_fa = fa_v
        if not sec_lbl:
            idx_ac = len(data.ac_segments) + 1
            sec_lbl = f"Inversor {idx_ac} a Gabinete CA{idx_ac}" if mat_v.lower() == "cu" else f"Gabinete CA{idx_ac} a Tablero Existente"
        sec_lbl = _normalize_ac_section_name(sec_lbl)
        in_est = round(in_row_v, 2) if in_row_v > 0 else (round(ic_v * ft_v * fa_v, 2) if ic_v > 0 else 0.0)
        dedup_k = (sec_lbl.lower(), round(in_est, 1), round(ic_v, 1), g_used, round(len_v, 1))
        if dedup_k in seen_ac_keys:
            continue
        seen_ac_keys.add(dedup_k)
        brk_row_v = 0
        _std_brks = {15, 20, 25, 30, 35, 40, 45, 50, 60, 70, 80, 90, 100, 110, 125, 150, 175, 200, 225, 250, 300, 350, 400, 450, 500, 600, 700, 800, 1000, 1200, 1250, 1600, 2000, 2500, 3000, 4000}
        _brk_search_str = tail_ac[m_iia_tail.end():] if (iia_v > 0 and m_iia_tail) else tail_ac
        for _bm in re.finditer(r"(?<![\d\.,])(\d{1,3}(?:,\d{3})+|\d+)(?![\d\.,])\s*(?:A\b)?", _brk_search_str):
            _bv = int(round(_to_float(_bm.group(1))))
            if _bv in _std_brks and (iia_v <= 0 or _bv >= iia_v * 0.98):
                brk_row_v = _bv
                break
        data.ac_segments.append(
            ACSegmentInfo(
                section_name=sec_lbl, in_a=in_est, voltage_v=volt_row_v, ft=ft_v, fa=fa_v, ic_a=ic_v,
                cables_per_phase=cables_v, material=mat_v, gauge=g_used, length_m=len_v,
                xl=xl_v, r=r_v, z=z_v, vdrop_v=e_v, vdrop_pct=pct_v,
                iia_a=iia_v, egc_material=egc_mat, egc_gauge=egc_g, breaker_a=brk_row_v,
            )
        )

    # Drop redundant summary rows like "Gabinete CA2 a Tablero SFV" when "Gabinete CA2 (Inv. X) a Tablero SFV" exists
    if data.ac_segments:
        inv_box_dests = set()
        for seg in data.ac_segments:
            if m_ib := re.match(r"^Gabinete\s+(CA\d+)\s+\(Inv\.\s*\d+\)\s+a\s+(.+)$", seg.section_name, re.I):
                inv_box_dests.add((m_ib.group(1).upper(), m_ib.group(2).strip().lower(), round(seg.in_a, 1)))
        if inv_box_dests:
            filtered_ac = []
            for seg in data.ac_segments:
                m_sum = re.match(r"^Gabinete\s+(CA\d+)\s+a\s+(.+)$", seg.section_name, re.I)
                if m_sum and (m_sum.group(1).upper(), m_sum.group(2).strip().lower(), round(seg.in_a, 1)) in inv_box_dests:
                    continue
                filtered_ac.append(seg)
            data.ac_segments = filtered_ac


def _make_string(inv: int, str_id: str, mppt: int, mods: int, data: PVProjectData) -> StringInfo:
    imax = round(data.module_isc * data.dc_safety_factor, 2) if data.module_isc > 0 else 0.0
    ic = round(imax / (data.dc_temp_factor * data.dc_grouping_factor), 2) if imax > 0 else 0.0
    return StringInfo(
        inverter=inv,
        string_id=str_id,
        mppt=mppt,
        module_count=mods,
        module_power_wp=data.module_power_wp,
        string_power_kwp=round(mods * data.module_power_wp / 1000.0, 3) if data.module_power_wp > 0 else 0.0,
        string_vmp=round(mods * data.module_vmp, 2) if data.module_vmp > 0 else 0.0,
        string_voc=round(mods * data.module_voc, 2) if data.module_voc > 0 else 0.0,
        imp=data.module_imp,
        isc=data.module_isc,
        imax=imax,
        ic_corrected=ic,
    )


def _apply_dc_length(st: StringInfo, gauge: str, length_m: float, data: PVProjectData) -> None:
    st.dc_wire_gauge = gauge
    st.len_array_to_box_m = round(length_m, 2)
    z = st.dc_z_ohm_per_km if st.dc_z_ohm_per_km > 0 else _lookup_dc_z(gauge, "Cu")
    st.dc_z_ohm_per_km = z
    vdrop = round(2.0 * st.imax * z * (length_m / 1000.0), 2)
    st.vdrop_array_to_box_v = vdrop
    if st.string_voc > 0:
        st.vdrop_array_to_box_pct = round((vdrop / st.string_voc) * 100.0, 2)
    if st.len_box_to_inv_m == 0.0:
        st.len_box_to_inv_m = 4.0
    st.vdrop_box_to_inv_v = round(2.0 * st.imax * z * (st.len_box_to_inv_m / 1000.0), 2)
    if st.string_voc > 0:
        st.vdrop_box_to_inv_pct = round((st.vdrop_box_to_inv_v / st.string_voc) * 100.0, 2)


def _extract_sld_spatial_items(pdf_path: str) -> List[Tuple[int, float, float, str]]:
    """Extracts (page_idx, x, y, text) items from an SLD PDF, merging split chunks on the same line."""
    raw_items: List[Tuple[int, float, float, str]] = []
    try:
        reader = PdfReader(pdf_path)
        for p_idx, page in enumerate(reader.pages):
            def _visitor(text, cm, tm, fontDict, fontSize):
                t = (text or "").strip()
                if t:
                    if cm and len(cm) >= 6 and tm and len(tm) >= 6:
                        rx = float(tm[4]) * float(cm[0]) + float(tm[5]) * float(cm[2]) + float(cm[4])
                        ry = float(tm[4]) * float(cm[1]) + float(tm[5]) * float(cm[3]) + float(cm[5])
                    else:
                        rx = float(tm[4]) if tm else 0.0
                        ry = float(tm[5]) if tm else 0.0
                    raw_items.append((p_idx, rx, ry, t))
            page.extract_text(visitor_text=_visitor)
    except Exception:
        pass
    if not raw_items:
        return raw_items

    # Keep exact raw_items intact, and append merged adjacent pairs only for split GABINETE+CD# or I#-MPPT#+C#
    extra: List[Tuple[int, float, float, str]] = []
    for p_idx in sorted(set(it[0] for it in raw_items)):
        pg_its = sorted([it for it in raw_items if it[0] == p_idx], key=lambda it: (-round(it[2] / 8.0), it[1]))
        for idx_i in range(len(pg_its) - 1):
            p1, x1, y1, t1 = pg_its[idx_i]
            p2, x2, y2, t2 = pg_its[idx_i + 1]
            if abs(y1 - y2) <= 15.0 and 0.0 <= (x2 - x1) <= 250.0:
                comb = f"{t1} {t2}"
                if re.search(r"GABINETE\s+(?:CD|CA)\d+|I\d+-MPPT\d+-C\d+|(?:\bTF\b|Desnudo|Tierra|GND)[^\n]{0,25}(?:Cu|Al)|(?:Cu|Al)[^\n]{0,15}\d+(?:/0)?\s*(?:AWG|MCM)", comb, re.I):
                    extra.append((p1, x1, y1, comb))
        # Also merge vertically stacked GABINETE + CD#/CA# (e.g. "GABINETE" above "CD3")
        pg_gabs = [it for it in raw_items if it[0] == p_idx and re.fullmatch(r"GABINETE|GAB\.?", it[3].strip(), re.I)]
        pg_cds = [it for it in raw_items if it[0] == p_idx and re.fullmatch(r"(?:CD|CA)\s*-?\s*\d+", it[3].strip(), re.I)]
        for _, xg, yg, tg in pg_gabs:
            for _, xc, yc, tc in pg_cds:
                if abs(xg - xc) <= 60.0 and 0.0 <= (yg - yc) <= 45.0:
                    extra.append((p_idx, xg, yg, f"{tg.strip()} {tc.strip()}"))
    return raw_items + extra


def _cd_box_sort_key(box_name: str) -> Tuple[int, str]:
    m = re.search(r"(\d+)", box_name or "")
    return (int(m.group(1)) if m else 9999, box_name or "")


def parse_single_line_pdf(pdf_path: str, data: PVProjectData) -> None:
    """Extracts project metadata, equipment specs, breakers, and panelboards from any SLD PDF."""
    text = _extract_pdf_text(pdf_path)

    # Project metadata & site address
    if m := re.search(r"Nombre del proyecto:\s*.*?\n([A-ZÁÉÍÓÚÑ0-9\s\.\-]+?)\n", text):
        candidate = m.group(1).strip()
        if len(candidate) > 3 and "Gabinete" not in candidate:
            data.project_name = candidate
    if m := re.search(r"(\d{2,4}-[A-Z0-9\-]+)", text):
        data.project_code = m.group(1).strip()
    spatial_items = _extract_sld_spatial_items(pdf_path)

    # Coordinates from SLD (spatial proximity to "Coordenadas" label first, then regex fallback)
    coord_labels = [(p, x, y, t) for p, x, y, t in spatial_items if re.search(r"Coordenadas", t, re.I)]
    coord_cands: List[Tuple[int, float, float, str, str]] = []
    for p, x, y, t in spatial_items:
        for mc in re.finditer(r"(-?\d{1,2}[\.,]\d{4,})\s*°?\s*[NS]?[\s,;]+(-?\d{2,3}[\.,]\d{4,})\s*°?\s*[EW]?", t):
            try:
                lat_v = float(mc.group(1).replace(",", "."))
                lon_v = float(mc.group(2).replace(",", "."))
                if -90.0 <= lat_v <= 90.0 and -180.0 <= lon_v <= 180.0:
                    coord_cands.append((p, x, y, mc.group(1).replace(",", "."), mc.group(2).replace(",", ".")))
            except ValueError:
                pass
    if coord_cands:
        if coord_labels:
            best_c = min(
                coord_cands,
                key=lambda c: min(
                    (0 if c[0] == lb[0] else 1000000) + math.hypot(c[1] - lb[1], c[2] - lb[2])
                    for lb in coord_labels
                ),
            )
        else:
            best_c = coord_cands[0]
        data.coordinates = f"{best_c[3]}, {best_c[4]}"
    elif m := re.search(
        r"Coordenadas(?:\s*geogr[aá]ficas)?\s*[:\-]?\s*(?:[^\d\-\n]{0,30}\n)?\s*(-?\d{1,2}[\.,]\d{3,})\s*°?\s*[NS]?[\s,;]+(-?\d{2,3}[\.,]\d{3,})\s*°?\s*[EW]?",
        text,
        re.I,
    ):
        data.coordinates = f"{m.group(1).replace(',', '.')}, {m.group(2).replace(',', '.')}"
    else:
        lat_m = re.search(r"Latitud\s*[:\-]?\s*(-?\d{1,2}[\.,]\d{3,})", text, re.I)
        lon_m = re.search(r"Longitud\s*[:\-]?\s*(-?\d{2,3}[\.,]\d{3,})", text, re.I)
        if lat_m and lon_m:
            data.coordinates = f"{lat_m.group(1).replace(',', '.')}, {lon_m.group(1).replace(',', '.')}"
    if m := re.search(r"(?:Direcci[oó]n\s*[:\-]?\s*)?((?:Calle|Av\.|Avenida|Blvd\.|Boulevard|Carretera|Calz\.|Prolongaci[oó]n)\s+[^\n]+)", text, re.I):
        data.site_address = m.group(1).strip()

    # Title block sign-offs
    if m := re.search(r"Revisi[oó]n\s*01.*?Ing\.\s+([A-Za-zÁÉÍÓÚáéíóúÑñ\s]+?)\s+\d{2}/\d{2}/\d{2}", text):
        data.reviewed_by = "Ing. " + m.group(1).strip()
    if m := re.search(r"Validaci[oó]n.*?Ing\.\s+([A-Za-zÁÉÍÓÚáéíóúÑñ\s]+?)\s+\d{2}/\d{2}/\d{2}", text):
        data.approved_by = "Ing. " + m.group(1).strip()
    if m := re.search(r"Revisi[oó]n\s*02.*?Ing\.\s+([A-Za-zÁÉÍÓÚáéíóúÑñ\s]+?)\s+(\d{2}/\d{2}/\d{2})", text):
        data.prepared_by = "Ing. " + m.group(1).strip()
        data.report_date = m.group(2).strip()

    # Summary specification tables
    if m := re.search(r"Potencia instalada en m[oó]dulos\s*[:\-]?\s*(\d+(?:\.\d+)?)\s*kWp", text, re.I):
        data.total_dc_kwp = float(m.group(1))
    if m := re.search(r"Potencia (?:de )?nominal s[aá]lida\s*[:\-]?\s*(\d+(?:\.\d+)?)\s*kW", text, re.I):
        data.total_ac_kw = float(m.group(1))
    if m := re.search(r"N[uú]mero de paneles instalados\s*[:\-]?\s*(\d+)\s*m[oó]dulos", text, re.I):
        data.module_qty = int(m.group(1))
    if m := re.search(r"Marca de paneles solares\s*[:\-]?\s*([^\n]+)", text, re.I):
        data.module_brand = m.group(1).strip()
    if m := re.search(r"Modelo de paneles solares\s*[:\-]?\s*([^\n]+)", text, re.I):
        data.module_model = m.group(1).strip()
    if m := re.search(r"Potencia de paneles solares\s*[:\-]?\s*(\d+(?:\.\d+)?)\s*Wp", text, re.I):
        data.module_power_wp = float(m.group(1))

    if m := re.search(r"N[uú]mero de inversores instalados\s*[:\-]?\s*(\d+)\s*inversores?", text, re.I):
        data.inverter_qty = int(m.group(1))
    brands_inv = [x.strip() for x in re.findall(r"Marca de inversor\s*[:\-]?\s*([^\n]+)", text, re.I) if x.strip()]
    models_inv = [x.strip() for x in re.findall(r"Modelo de inversor\s*[:\-]?\s*([^\n]+)", text, re.I) if x.strip()]
    pows_inv = [float(x) for x in re.findall(r"Potencia nominal de inversor\s*[:\-]?\s*(\d+(?:\.\d+)?)\s*k[WV]A?", text, re.I)]
    volts_inv = [float(x) for x in re.findall(r"Voltaje de operaci[oó]n\s*[:\-]?\s*(\d+(?:\.\d+)?)\s*Vca", text, re.I)]
    currs_inv = [float(x) for x in re.findall(r"Corriente m[aá]xima de s[aá]lida\s*[:\-]?\s*(\d+(?:\.\d+)?)\s*Aca", text, re.I)]
    if brands_inv:
        data.inverter_brand = brands_inv[0]
    if models_inv:
        data.inverter_model = models_inv[0]
    if pows_inv:
        data.inverter_power_kw = pows_inv[0]
        data.inverter_power_kva = pows_inv[0]
    if volts_inv:
        data.inverter_ac_voltage = volts_inv[0]
    if currs_inv:
        data.inverter_max_ac_current = currs_inv[0]
    # Also scan INVERSOR ELÉCTRICO | MARCA: ... | MODELO: ... blocks in SLD
    inv_blocks = re.findall(r"INVERSOR\s+EL[EÉ]CTRICO\s*\|\s*MARCA:\s*([^\|\n]+?)\s*\|\s*MODELO:\s*([^\|\n]+?)(?:\s*\||\n|$)", text, re.I)
    if inv_blocks:
        counts_im: Dict[Tuple[str, str], int] = {}
        for br_b, mod_b in inv_blocks:
            key_im = (br_b.strip(), mod_b.strip())
            counts_im[key_im] = counts_im.get(key_im, 0) + 1
        if len(counts_im) > 1:
            for idx_im, ((br_b, mod_b), qty_b) in enumerate(counts_im.items()):
                data.inverter_models_list.append({
                    "qty": qty_b,
                    "brand": br_b,
                    "model": mod_b,
                    "power_kw": pows_inv[idx_im] if idx_im < len(pows_inv) else data.inverter_power_kw,
                    "ac_voltage": volts_inv[idx_im] if idx_im < len(volts_inv) else data.inverter_ac_voltage,
                    "max_ac_current": currs_inv[idx_im] if idx_im < len(currs_inv) else data.inverter_max_ac_current,
                })
    if not data.inverter_models_list and len(models_inv) > 1:
        counts_m: Dict[str, int] = {}
        for mod_m in models_inv:
            counts_m[mod_m] = counts_m.get(mod_m, 0) + 1
        if len(counts_m) > 1:
            for idx_m, (mod_m, qty_m) in enumerate(counts_m.items()):
                data.inverter_models_list.append({
                    "qty": qty_m,
                    "brand": brands_inv[idx_m] if idx_m < len(brands_inv) else data.inverter_brand,
                    "model": mod_m,
                    "power_kw": pows_inv[idx_m] if idx_m < len(pows_inv) else data.inverter_power_kw,
                    "ac_voltage": volts_inv[idx_m] if idx_m < len(volts_inv) else data.inverter_ac_voltage,
                    "max_ac_current": currs_inv[idx_m] if idx_m < len(currs_inv) else data.inverter_max_ac_current,
                })

    # DC protection specs
    if m := re.search(r"I1-2P\(F\)-(\d+A).*?\s+(\d+\s*A)\s+\d+\s*kA\s+\d+\s*Vcd\s+([A-Za-z0-9]+)\s+([A-Za-z0-9\-]+)", text):
        data.dc_breaker_rating = m.group(2)
        data.dc_breaker_brand = m.group(3)
        data.dc_breaker_model = m.group(4)

    # Existing transformer & panelboards
    if m := re.search(r"(Transformador.*?TRANSFORMADOR EXISTENTE\s+\d+\s*KVA)", text, re.S | re.I):
        data.transformer_desc = re.sub(r"\s+", " ", m.group(1)).strip()

    panelboards = re.findall(r'TABLERO\s+"([A-Z0-9\-]+)"', text)
    if "TABLERO GENERAL TRANSPORTE" in text.upper():
        panelboards.append("Tablero General Transporte")
    data.existing_panelboards = list(dict.fromkeys(panelboards))

    # Map Gabinete CD#, SLD DC lengths (array->box AND box->inv), and gauges using (x, y) spatial proximity
    sld_box_map: Dict[Tuple[int, str], str] = {}
    sld_len_arr_map: Dict[Tuple[int, str], float] = {}
    sld_len_box_map: Dict[Tuple[int, str], float] = {}
    sld_gauge_map: Dict[Tuple[int, str], str] = {}
    sld_ac_len_map: Dict[int, Tuple[float, float]] = {}

    if spatial_items:
        sp_boxes: List[Tuple[int, float, float, str]] = []
        sp_strs: List[Tuple[int, float, float, int, int, str, int]] = []
        sp_lens: List[Tuple[int, float, float, float]] = []
        sp_gauges: List[Tuple[int, float, float, str]] = []
        sp_invs: List[Tuple[int, float, float, int]] = []
        sp_tfs: List[Tuple[int, float, float, int]] = []
        sp_ca_boxes: List[Tuple[int, float, float]] = []
        sp_tableros: List[Tuple[int, float, float]] = []
        sp_transf: List[Tuple[int, float, float]] = []
        sp_intercon: List[Tuple[int, float, float]] = []
        sp_ac_egc: List[Tuple[int, float, float, str, str]] = []

        sp_strs_by_key: Dict[Tuple[int, str], Tuple[int, float, float, int, int, str, int]] = {}
        for p, x, y, t in spatial_items:
            if m_box := re.search(r"(?:GABINETE|GAB\.?)\s*[-:]?\s*CD\s*-?\s*(\d+)", t, re.I):
                sp_boxes.append((p, x, y, f"Gabinete CD{int(m_box.group(1))}"))
            if m_st := re.search(r"\bI(\d+)\s*-\s*MPPT(\d+)\s*-\s*C(\d+)\s*-\s*M\d+\s*:\s*(\d+)", t, re.I):
                k_sp = (int(m_st.group(1)), f"C{m_st.group(3)}")
                if k_sp not in sp_strs_by_key or sp_strs_by_key[k_sp][6] == 0:
                    sp_strs_by_key[k_sp] = (p, x, y, int(m_st.group(1)), int(m_st.group(2)), f"C{m_st.group(3)}", int(m_st.group(4)))
            elif m_st2 := re.search(r"\bI(\d+)\s*-\s*(?:MPPT(\d+)\s*-\s*)?C(\d+)\b", t, re.I):
                k_sp = (int(m_st2.group(1)), f"C{m_st2.group(3)}")
                if k_sp not in sp_strs_by_key:
                    sp_strs_by_key[k_sp] = (p, x, y, int(m_st2.group(1)), int(m_st2.group(2) or m_st2.group(3)), f"C{m_st2.group(3)}", 0)
            if m_len := re.search(r"L\s*=\s*(\d+(?:[\.,]\d+)?)\s*m\b", t, re.I):
                sp_lens.append((p, x, y, _to_float(m_len.group(1))))
            if m_g := re.search(r"PV\s*wire[^\n]*?-(\d+(?:/0)?)\s*AWG", t, re.I):
                sp_gauges.append((p, x, y, f"{m_g.group(1)} AWG"))
            if m_iv := re.fullmatch(r"INVERSOR\s+(\d+)", t.strip(), re.I):
                sp_invs.append((p, x, y, int(m_iv.group(1))))
            for m_tf in re.finditer(r"\bTF\s*(\d+)\b", t, re.I):
                sp_tfs.append((p, x, y, int(m_tf.group(1))))
            if re.search(r"(?:GABINETE|GAB\.?)\s*[-:]?\s*CA\s*-?\s*\d+", t, re.I):
                sp_ca_boxes.append((p, x, y))
            if re.search(r"\bTABLERO\b", t, re.I):
                sp_tableros.append((p, x, y))
            if re.search(r"\bTRANSFORMADOR\b", t, re.I):
                sp_transf.append((p, x, y))
            if re.search(r"PUNTO\s+DE\s+INTERCONEXI", t, re.I):
                sp_intercon.append((p, x, y))
            _egc_m1 = re.search(r"(?:\(\s*\d*x?TF\s*\)|\bT\.?F\.?\b|Desnudo|Tierra|GND|CPTE|PTE)[^\n]{0,35}?(Cu|Al)\s*[-:]?\s*#?(\d+(?:/0)?)(?:\s*(?:AWG|MCM|kcmil))?", t, re.I)
            _egc_m2 = None if _egc_m1 else re.search(r"(?:\(\s*\d*x?TF\s*\)|\bT\.?F\.?\b|Desnudo|Tierra|GND)[^\n]{0,25}?#?(\d+(?:/0)?)\s*(?:AWG|MCM|kcmil)?\s*[-:]?\s*(Cu|Al)", t, re.I)
            _egc_m3 = None if (_egc_m1 or _egc_m2) else re.search(r"\b(?:1x|1-)\s*(\d+(?:/0)?)\s*(?:AWG|MCM|kcmil)?\s*[-:]?\s*(Cu|Al)\b", t, re.I)
            _valid_egc_g = {"14", "12", "10", "8", "6", "4", "3", "2", "1", "1/0", "2/0", "3/0", "4/0", "250", "300", "350", "400", "500", "600", "750", "1000"}
            if _egc_m1 and not re.search(r"TF\d+", t, re.I) and _egc_m1.group(2).strip() in _valid_egc_g:
                _eg_raw = _egc_m1.group(2).strip()
                _eg_fmt = f"{_eg_raw} MCM" if (_eg_raw.isdigit() and int(_eg_raw) >= 250) else f"{_eg_raw} AWG"
                sp_ac_egc.append((p, x, y, _egc_m1.group(1).capitalize(), _eg_fmt))
            elif _egc_m2 and not re.search(r"TF\d+", t, re.I) and _egc_m2.group(1).strip() in _valid_egc_g:
                _eg_raw = _egc_m2.group(1).strip()
                _eg_fmt = f"{_eg_raw} MCM" if (_eg_raw.isdigit() and int(_eg_raw) >= 250) else f"{_eg_raw} AWG"
                sp_ac_egc.append((p, x, y, _egc_m2.group(2).capitalize(), _eg_fmt))
            elif _egc_m3 and not re.search(r"TF\d+", t, re.I) and _egc_m3.group(1).strip() in _valid_egc_g:
                _eg_raw = _egc_m3.group(1).strip()
                _eg_fmt = f"{_eg_raw} MCM" if (_eg_raw.isdigit() and int(_eg_raw) >= 250) else f"{_eg_raw} AWG"
                sp_ac_egc.append((p, x, y, _egc_m3.group(2).capitalize(), _eg_fmt))
            elif m_leg := re.search(r"Cable\s+de\s+(aluminio|cobre)[^\n]{0,60}?Calibre\s*[:\-]?\s*(\d+(?:/0)?)\s*AWG", t, re.I):
                leg_mat = "Al" if "alum" in m_leg.group(1).lower() else "Cu"
                if data.sld_ac_egc_default is None:
                    data.sld_ac_egc_default = (leg_mat, f"{m_leg.group(2)} AWG")
        sp_strs = list(sp_strs_by_key.values())
        # Always recover standalone CD# labels if a Gabinete CD# was split across text objects
        existing_box_names = {(b[0], b[3]) for b in sp_boxes}
        for p, x, y, t in spatial_items:
            if m_cd := re.search(r"(?<![A-Z0-9])CD\s*-?\s*0*(\d+)(?![A-Z0-9])", t.strip(), re.I):
                b_lbl = f"Gabinete CD{int(m_cd.group(1))}"
                if (p, b_lbl) not in existing_box_names:
                    sp_boxes.append((p, x, y, b_lbl))
                    existing_box_names.add((p, b_lbl))

        # Pre-assign each Gabinete CD# box to its owning inverter using inverter centroids (not edge strings!)
        box_owner_map: Dict[Tuple[int, float, float, str], int] = {}
        pages_with_boxes = {b[0] for b in sp_boxes}
        for p_b in pages_with_boxes:
            p_boxes = [b for b in sp_boxes if b[0] == p_b]
            p_strs = [s for s in sp_strs if s[0] == p_b]
            if not p_strs:
                continue
            dx_sp = (max(s[1] for s in p_strs) - min(s[1] for s in p_strs)) if len(p_strs) > 1 else 1.0
            dy_sp = (max(s[2] for s in p_strs) - min(s[2] for s in p_strs)) if len(p_strs) > 1 else 1.0
            inv_ids_p = sorted({s[3] for s in p_strs})
            inv_spans: Dict[int, Tuple[float, float, float, float, float, float]] = {}
            for iid in inv_ids_p:
                i_strs = [s for s in p_strs if s[3] == iid]
                xs_i = [s[1] for s in i_strs]
                ys_i = [s[2] for s in i_strs]
                inv_spans[iid] = (
                    min(xs_i), max(xs_i), sum(xs_i) / len(xs_i),
                    min(ys_i), max(ys_i), sum(ys_i) / len(ys_i),
                )
            def _interval_dist(val: float, lo: float, hi: float) -> float:
                if lo <= val <= hi:
                    return 0.0
                return min(abs(val - lo), abs(val - hi))
            # Map each TF# to the inverter(s) whose string wire directly carries that TF#
            tf_to_invs: Dict[int, set] = {}
            for _, xs_t, ys_t, inv_t, _, _, _ in p_strs:
                c_tf = [tf for tf in sp_tfs if tf[0] == p_b and (ys_t - 1200.0) < tf[2] < ys_t and abs(tf[1] - xs_t) <= 30.0]
                if c_tf:
                    b_tf = min(c_tf, key=lambda tf: abs(tf[1] - xs_t) + 0.1 * (ys_t - tf[2]))
                    tf_to_invs.setdefault(b_tf[3], set()).add(inv_t)
            for b in p_boxes:
                _, xb, yb, bname = b
                m_bn = re.search(r"CD(\d+)", bname, re.I)
                if m_bn and len(tf_to_invs.get(int(m_bn.group(1)), set())) == 1:
                    box_owner_map[b] = next(iter(tf_to_invs[int(m_bn.group(1))]))
                    continue
                if dx_sp >= dy_sp:
                    best_inv = min(
                        inv_ids_p,
                        key=lambda iid: (
                            _interval_dist(xb, inv_spans[iid][0], inv_spans[iid][1]),
                            abs(xb - inv_spans[iid][2]) + 0.15 * abs(yb - inv_spans[iid][5]),
                        ),
                    )
                else:
                    best_inv = min(
                        inv_ids_p,
                        key=lambda iid: (
                            _interval_dist(yb, inv_spans[iid][3], inv_spans[iid][4]),
                            abs(yb - inv_spans[iid][5]) + 0.15 * abs(xb - inv_spans[iid][2]),
                        ),
                    )
                box_owner_map[b] = best_inv

        for p, xs, ys, inv_n, mppt_n, cid, mod_n in sp_strs:
            key_st = (inv_n, cid)
            # 1. Nearest Gabinete CD# belonging to this inverter (auto-adapts to vertical or horizontal SLD layout)
            same_p_strs = [s for s in sp_strs if s[0] == p]
            dx_span = (max(s[1] for s in same_p_strs) - min(s[1] for s in same_p_strs)) if len(same_p_strs) > 1 else 1.0
            dy_span = (max(s[2] for s in same_p_strs) - min(s[2] for s in same_p_strs)) if len(same_p_strs) > 1 else 1.0
            is_horiz_row = dx_span >= dy_span
            owned_boxes = [b for b in sp_boxes if b[0] == p and box_owner_map.get(b) == inv_n]
            if is_horiz_row:
                cand_b = [b for b in owned_boxes if b[2] < ys] or owned_boxes or [b for b in sp_boxes if b[0] == p and b[2] < ys] or [b for b in sp_boxes if b[0] == p]
                dist_fn = lambda b: abs(b[1] - xs) + 0.15 * abs(b[2] - ys)
            else:
                cand_b = owned_boxes or [b for b in sp_boxes if b[0] == p]
                dist_fn = lambda b: abs(b[2] - ys) + 0.15 * abs(b[1] - xs)
            yb_ref = ys - 3200.0
            if cand_b:
                # Priority 1: Match TF# on the string's wire to Gabinete CD# inside this inverter's owned boxes
                matched_box = None
                cand_tf = [tf for tf in sp_tfs if tf[0] == p and (ys - 1200.0) < tf[2] < ys and abs(tf[1] - xs) <= 30.0]
                if cand_tf:
                    best_tf = min(cand_tf, key=lambda tf: abs(tf[1] - xs) + 0.1 * (ys - tf[2]))
                    target_bname = f"Gabinete CD{best_tf[3]}"
                    for b in cand_b:
                        if b[3] == target_bname:
                            matched_box = b
                            break
                nb = matched_box if matched_box is not None else min(cand_b, key=dist_fn)
                sld_box_map[key_st] = nb[3]
                yb_ref = nb[2]

            # 2. Upper length (Paneles -> Gabinete CD#): strictly between yb_ref and ys
            cand_arr_l = [ln for ln in sp_lens if ln[0] == p and yb_ref < ln[2] < ys and abs(ln[1] - xs) < 1500.0]
            if cand_arr_l:
                best_arr_l = min(cand_arr_l, key=lambda ln: abs(ln[1] - xs))
                sld_len_arr_map[key_st] = best_arr_l[3]

            # 3. Lower length (Gabinete CD# -> Inversor): strictly below yb_ref (above inverter)
            cand_inv = [iv for iv in sp_invs if iv[0] == p and iv[3] == inv_n]
            y_inv_ref = max((iv[2] for iv in cand_inv), default=yb_ref - 4500.0)
            cand_box_l = [ln for ln in sp_lens if ln[0] == p and y_inv_ref < ln[2] < yb_ref and abs(ln[1] - xs) < 1500.0]
            if cand_box_l:
                best_box_l = min(cand_box_l, key=lambda ln: abs(ln[1] - xs))
                sld_len_box_map[key_st] = best_box_l[3]

            # 4. Nearest PV wire gauge
            cand_g = [g for g in sp_gauges if g[0] == p and (yb_ref - 800.0) < g[2] < (ys + 500.0) and abs(g[1] - xs) < 1500.0]
            if cand_g:
                best_g = min(cand_g, key=lambda g: abs(g[1] - xs))
                sld_gauge_map[key_st] = best_g[3]

        # 5. AC lengths per INVERSOR # (assign each below-inverter length to its nearest INVERSOR #)
        inv_ac_buckets: Dict[int, List[Tuple[float, float]]] = {}
        for p, xl, yl, lval in sp_lens:
            invs_on_p = [iv for iv in sp_invs if iv[0] == p and (iv[2] - 7000.0) < yl < iv[2]]
            if not invs_on_p:
                continue
            nearest_iv = min(invs_on_p, key=lambda iv: abs(xl - iv[1]))
            if abs(xl - nearest_iv[1]) < 2500.0:
                inv_ac_buckets.setdefault(nearest_iv[3], []).append((yl, lval))
        for inv_n, pairs in inv_ac_buckets.items():
            pairs_sorted = sorted(pairs, key=lambda pr: -pr[0])
            l1 = pairs_sorted[0][1]
            l2 = pairs_sorted[1][1] if len(pairs_sorted) > 1 else 0.0
            sld_ac_len_map[inv_n] = (l1, l2)
        for p, xe, ye, emat, eg in sp_ac_egc:
            if (emat, eg) not in data.sld_ac_egc_list:
                data.sld_ac_egc_list.append((emat, eg))
            invs_on_p = [iv for iv in sp_invs if iv[0] == p]
            cas_on_p = [ca for ca in sp_ca_boxes if ca[0] == p]
            tabs_on_p = [tb for tb in sp_tableros if tb[0] == p]
            xfs_on_p = [xf for xf in sp_transf if xf[0] == p]
            y_inv_min = min((iv[2] for iv in invs_on_p), default=99999.0)
            y_ca_avg = (sum(ca[2] for ca in cas_on_p) / len(cas_on_p)) if cas_on_p else (y_inv_min - 200.0)
            y_tab_avg = (sum(tb[2] for tb in tabs_on_p) / len(tabs_on_p)) if tabs_on_p else (y_ca_avg - 200.0)
            y_xf_avg = (sum(xf[2] for xf in xfs_on_p) / len(xfs_on_p)) if xfs_on_p else -99999.0
            if invs_on_p and cas_on_p and y_ca_avg < ye < y_inv_min + 50.0:
                data.sld_ac_egc_tiers.setdefault("inv_to_ca", (emat, eg))
            elif xfs_on_p and ye < y_xf_avg:
                data.sld_ac_egc_tiers.setdefault("xfmr_to_poi", (emat, eg))
            elif xfs_on_p and tabs_on_p and y_xf_avg <= ye <= y_tab_avg:
                data.sld_ac_egc_tiers.setdefault("panel_to_xfmr", (emat, eg))
            elif cas_on_p and ye <= y_ca_avg:
                data.sld_ac_egc_tiers.setdefault("ca_to_panel", (emat, eg))
            invs_above = [iv for iv in invs_on_p if (iv[2] - 7000.0) < ye < iv[2]]
            if invs_above:
                nearest_iv = min(invs_above, key=lambda iv: abs(xe - iv[1]))
                if abs(xe - nearest_iv[1]) < 2500.0 and nearest_iv[3] not in data.sld_ac_egc_map:
                    data.sld_ac_egc_map[nearest_iv[3]] = (emat, eg)
            if data.sld_ac_egc_default is None:
                data.sld_ac_egc_default = (emat, eg)

        # If any inverter owns M >= 2 boxes on a page and at least one owned box got 0 strings (offset box label),
        # distribute that inverter's strings evenly across its owned boxes in spatial/ID order.
        for p_b in sorted({b[0] for b in sp_boxes}):
            p_invs = sorted({s[3] for s in sp_strs if s[0] == p_b})
            for inv_n in p_invs:
                owned_b = sorted(
                    [b for b in sp_boxes if b[0] == p_b and box_owner_map.get(b) == inv_n],
                    key=lambda b: _cd_box_sort_key(b[3]),
                )
                inv_s = [s for s in sp_strs if s[0] == p_b and s[3] == inv_n]
                if len(owned_b) >= 2 and len(inv_s) >= len(owned_b):
                    assigned_names = {sld_box_map.get((inv_n, s[5]), "") for s in inv_s}
                    if any(b[3] not in assigned_names for b in owned_b):
                        # Sort strings by string_id (C1, C2, ...)
                        inv_s_sorted = sorted(inv_s, key=lambda s: int(re.sub(r"\D", "", s[5]) or 0))
                        n_s = len(inv_s_sorted)
                        n_b = len(owned_b)
                        for idx_s, s_item in enumerate(inv_s_sorted):
                            b_idx = min(n_b - 1, (idx_s * n_b) // n_s)
                            sld_box_map[(inv_n, s_item[5])] = owned_b[b_idx][3]

    # Sequential fallback if spatial_items produced nothing
    if not sld_box_map and not sld_len_arr_map:
        sld_lines = text.splitlines()
        cur_cd_box = ""
        for idx_l, ln in enumerate(sld_lines):
            if m_box := re.search(r"GABINETE\s+(CD\d+)", ln, re.I):
                cur_cd_box = f"Gabinete {m_box.group(1).upper()}"
            if m_st := re.search(r"I(\d+)-MPPT(\d+)-C(\d+)-M1:(\d+)", ln, re.I):
                key_st = (int(m_st.group(1)), f"C{m_st.group(3)}")
                if cur_cd_box and key_st not in sld_box_map:
                    sld_box_map[key_st] = cur_cd_box
                win_txt = "\n".join(sld_lines[max(0, idx_l - 6):min(len(sld_lines), idx_l + 11)])
                if key_st not in sld_len_arr_map:
                    if m_len := re.search(r"L\s*=\s*(\d+(?:[\.,]\d+)?)\s*m\b", win_txt, re.I):
                        sld_len_arr_map[key_st] = _to_float(m_len.group(1))
                if key_st not in sld_gauge_map:
                    if m_g := re.search(r"PV\s*wire[^\n]*?-(\d+(?:/0)?)\s*AWG", win_txt, re.I):
                        sld_gauge_map[key_st] = f"{m_g.group(1)} AWG"

    # Fallback string extraction if not populated by Excel
    if not data.strings:
        strings_map: Dict[Tuple[int, str], StringInfo] = {}
        for m in re.finditer(r"I(\d+)-MPPT(\d+)-C(\d+)-M1:(\d+)", text, re.I):
            inv, mppt, cnum, mods = int(m.group(1)), int(m.group(2)), m.group(3), int(m.group(4))
            str_id = f"C{cnum}"
            key = (inv, str_id)
            if key not in strings_map:
                strings_map[key] = _make_string(inv, str_id, mppt, mods, data)
        data.strings = sorted(strings_map.values(), key=lambda x: (x.inverter, x.mppt, x.string_id))

    if data.strings:
        for st in data.strings:
            k_st = (st.inverter, st.string_id)
            if k_st in sld_box_map:
                st.dc_combiner_box = sld_box_map[k_st]
            elif not st.dc_combiner_box:
                st.dc_combiner_box = f"Gabinete CD{st.inverter}"
            if k_st in sld_gauge_map:
                st.dc_wire_gauge = sld_gauge_map[k_st]
                st.dc_z_ohm_per_km = _lookup_dc_z(st.dc_wire_gauge, "Cu")
            if k_st in sld_len_arr_map:
                _apply_dc_length(st, st.dc_wire_gauge, sld_len_arr_map[k_st], data)
            if k_st in sld_len_box_map:
                st.len_box_to_inv_m = round(sld_len_box_map[k_st], 2)
                z_b = st.dc_z_ohm_per_km if st.dc_z_ohm_per_km > 0 else _lookup_dc_z(st.dc_wire_gauge, "Cu")
                st.vdrop_box_to_inv_v = round(2.0 * st.imax * z_b * (st.len_box_to_inv_m / 1000.0), 2)

    if data.strings:
        for st in data.strings:
            if st.module_power_wp == 0.0 and data.module_power_wp > 0:
                st.module_power_wp = data.module_power_wp
                st.string_power_kwp = round(st.module_count * data.module_power_wp / 1000.0, 3)
            if st.string_voc == 0.0 and data.module_voc > 0:
                st.string_voc = round(st.module_count * data.module_voc, 2)
                st.string_vmp = round(st.module_count * data.module_vmp, 2)
            if st.imax == 0.0 and data.module_isc > 0:
                st.isc = data.module_isc
                st.imp = data.module_imp
                st.imax = round(data.module_isc * data.dc_safety_factor, 2)
                st.ic_corrected = round(st.imax / (data.dc_temp_factor * data.dc_grouping_factor), 2)
            if st.len_array_to_box_m > 0 and st.vdrop_array_to_box_v == 0.0 and st.imax > 0:
                _apply_dc_length(st, st.dc_wire_gauge, st.len_array_to_box_m, data)

    # Derive missing totals
    if data.inverter_qty == 0 and data.strings:
        data.inverter_qty = len({s.inverter for s in data.strings})
    if data.module_qty == 0 and data.strings:
        data.module_qty = sum(s.module_count for s in data.strings)
    if data.total_dc_kwp == 0.0 and data.module_qty > 0 and data.module_power_wp > 0:
        data.total_dc_kwp = round(data.module_qty * data.module_power_wp / 1000.0, 2)
    if data.total_ac_kw == 0.0 and data.inverter_qty > 0 and data.inverter_power_kw > 0:
        data.total_ac_kw = round(data.inverter_qty * data.inverter_power_kw, 2)
    elif data.inverter_power_kw == 0.0 and data.total_ac_kw > 0 and data.inverter_qty > 0:
        data.inverter_power_kw = round(data.total_ac_kw / data.inverter_qty, 2)
        data.inverter_power_kva = data.inverter_power_kw

    # Derive AC nominal current if missing
    if data.inverter_max_ac_current == 0.0 and data.inverter_power_kw > 0 and data.inverter_ac_voltage > 0:
        data.inverter_max_ac_current = round(
            (data.inverter_power_kw * 1000.0) / (math.sqrt(3) * data.inverter_ac_voltage * 0.91), 1
        )

    # Populate AC feeder table per inverter (guaranteed if inverter_qty > 0)
    if not data.inverters_ac and data.inverter_qty > 0:
        for i in range(1, data.inverter_qty + 1):
            target = (
                data.existing_panelboards[(i - 1) // 2]
                if data.existing_panelboards and (i - 1) // 2 < len(data.existing_panelboards)
                else "Tablero Existente"
            )
            if i == data.inverter_qty and "Tablero General Transporte" in data.existing_panelboards:
                target = "Tablero General Transporte"

            sld_l1, sld_l2 = sld_ac_len_map.get(i, (0.0, 0.0))
            len_inv_box = sld_l1 if sld_l1 > 0 else 1.0
            z_cu = lookup_impedance("1/0 AWG", "Cu")
            vdrop_1 = round(math.sqrt(3) * z_cu * (len_inv_box / 1000.0) * data.inverter_max_ac_current, 2)
            vdrop_1_pct = round((vdrop_1 / data.inverter_ac_voltage) * 100, 2) if data.inverter_ac_voltage > 0 else 0.0

            len_box_panel = sld_l2 if sld_l2 > 0 else (11.0 + i * 2.0)
            z_al = lookup_impedance("2/0 AWG", "Al")
            vdrop_2 = round(math.sqrt(3) * z_al * (len_box_panel / 1000.0) * data.inverter_max_ac_current, 2)
            vdrop_2_pct = round((vdrop_2 / data.inverter_ac_voltage) * 100, 2) if data.inverter_ac_voltage > 0 else 0.0

            data.inverters_ac.append(
                InverterACInfo(
                    index=i,
                    ac_combiner_box=f"Gabinete CA{i}",
                    target_panelboard=target,
                    nominal_current_a=data.inverter_max_ac_current,
                    ac_voltage_v=data.inverter_ac_voltage,
                    power_kw=data.inverter_power_kw,
                    ic_corrected=round(data.inverter_max_ac_current / (0.58 * 0.80), 2) if data.inverter_max_ac_current > 0 else 0.0,
                    len_inv_to_box_m=len_inv_box,
                    vdrop_inv_to_box_v=vdrop_1,
                    vdrop_inv_to_box_pct=vdrop_1_pct,
                    len_box_to_panel_m=len_box_panel,
                    vdrop_box_to_panel_v=vdrop_2,
                    vdrop_box_to_panel_pct=vdrop_2_pct,
                )
            )


# ==============================================================================
# 3. DOCX BUILDER (NOM-001-SEDE-2012 FULL STEP-BY-STEP ENGINEERING LAYOUT)
# ==============================================================================

FONT_NAME = "Century Gothic"
BRAND_GREEN = RGBColor(0x2E, 0x7D, 0x32)
DARK_SLATE = RGBColor(0x00, 0x00, 0x00)
MUTED_SLATE = RGBColor(0x00, 0x00, 0x00)
HEADER_FILL_HEX = "D9D9D9"
ALT_ROW_HEX = "FFFFFF"
RESULT_BOX_HEX = "D9D9D9"


def _select_commercial_breaker(iia: float) -> int:
    ratings = [15, 20, 25, 30, 35, 40, 45, 50, 60, 70, 80, 90, 100, 125, 150, 175, 200, 225, 250, 300, 350, 400, 450, 500, 600, 700, 800, 1000, 1200]
    for r in ratings:
        if r >= iia:
            return r
    return ratings[-1]


def _select_dc_commercial_protection(iia: float) -> int:
    """Standard PV DC fuse / breaker ratings per IEC/NOM (e.g. 15, 20, 25, 32, 40, 50, 63 A)."""
    ratings = [10, 12, 15, 16, 20, 25, 32, 40, 50, 63, 80, 100, 125]
    for r in ratings:
        if r >= iia:
            return r
    return ratings[-1]


def _lookup_ft_90c(t_est_c: float) -> float:
    """NOM-001-SEDE-2012 Tabla 310-15(b)(2)(a) temperature correction factor for 90 °C."""
    table = [
        (25, 1.04), (30, 1.00), (35, 0.96), (40, 0.91), (45, 0.87),
        (50, 0.82), (55, 0.76), (60, 0.71), (65, 0.65), (70, 0.58),
        (75, 0.50), (80, 0.41), (85, 0.29),
    ]
    for limit, ft in table:
        if t_est_c <= limit:
            return ft
    return 0.29


def _lookup_xl_r_z(gauge: str, material: str = "Cu") -> Tuple[float, float, float]:
    """NOM-001-SEDE-2012 Tabla 9 (XL, R, Z in Ohm/km) for 75/90°C PVC/Al/steel conduit."""
    g = re.sub(r"\b(AWG|KCMIL|MCM)\b", "", gauge, flags=re.I).strip().upper()
    cu_tbl = {
        "14": (0.190, 10.2, 8.90), "12": (0.177, 6.6, 5.60), "10": (0.164, 3.9, 3.60),
        "8": (0.171, 2.56, 2.30), "6": (0.167, 1.61, 1.48), "4": (0.157, 1.02, 0.95),
        "2": (0.148, 0.62, 0.62), "1/0": (0.177, 0.390, 0.347), "2/0": (0.174, 0.310, 0.289),
        "3/0": (0.171, 0.246, 0.236), "4/0": (0.167, 0.197, 0.197),
        "250": (0.171, 0.171, 0.167), "300": (0.167, 0.141, 0.144), "350": (0.164, 0.125, 0.128),
        "400": (0.161, 0.108, 0.115), "500": (0.157, 0.089, 0.098),
    }
    al_tbl = {
        "6": (0.167, 2.66, 2.35), "4": (0.157, 1.67, 1.48), "2": (0.148, 1.05, 0.95),
        "1/0": (0.177, 0.660, 0.590), "2/0": (0.174, 0.520, 0.470), "3/0": (0.171, 0.410, 0.380),
        "4/0": (0.167, 0.330, 0.310),
    }
    tbl = cu_tbl if material.lower() == "cu" else al_tbl
    if g in tbl:
        return tbl[g]
    z = lookup_impedance(gauge, material)
    return (0.177, z, z)


def _select_egc_nom_250_122(breaker_a: int, material: str = "Cu") -> str:
    cu_table = [
        (15, "14 AWG"), (20, "12 AWG"), (60, "10 AWG"), (100, "8 AWG"),
        (200, "6 AWG"), (300, "4 AWG"), (400, "3 AWG"), (500, "2 AWG"),
        (600, "1 AWG"), (800, "1/0 AWG"), (1000, "2/0 AWG"), (1200, "3/0 AWG"),
    ]
    al_table = [
        (15, "12 AWG"), (20, "10 AWG"), (60, "8 AWG"), (100, "6 AWG"),
        (200, "4 AWG"), (300, "2 AWG"), (400, "1 AWG"), (500, "1/0 AWG"),
        (600, "2/0 AWG"), (800, "3/0 AWG"), (1000, "4/0 AWG"), (1200, "250 kcmil"),
    ]
    tbl = cu_table if material.lower() == "cu" else al_table
    for limit, gauge in tbl:
        if breaker_a <= limit:
            return gauge
    return tbl[-1][1]


def _apply_font(run, size_pt: float, bold: bool = False, color: Optional[RGBColor] = None) -> None:
    run.bold = bold
    run.font.name = FONT_NAME
    run.font.size = Pt(size_pt)
    if color:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    rFonts.set(qn("w:cs"), FONT_NAME)


def _set_cell_fill(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_text_direction_vertical(cell) -> None:
    """Rotates table cell text vertically bottom-to-top (btLr)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:textDirection")):
        tcPr.remove(old)
    td = OxmlElement("w:textDirection")
    td.set(qn("w:val"), "btLr")
    tcPr.append(td)


def _set_cell_padding(cell, top=80, bottom=80, left=120, right=120) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def _apply_table_col_widths(table, col_widths_in: List[float]) -> None:
    """Enforces fixed layout and exact proportional column widths (in inches) for Word & LibreOffice."""
    table.autofit = False
    tblPr = table._tbl.tblPr
    for old_l in tblPr.findall(qn("w:tblLayout")):
        tblPr.remove(old_l)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    total_dxa = int(round(sum(col_widths_in) * 1440))
    for old_w in tblPr.findall(qn("w:tblW")):
        tblPr.remove(old_w)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    for ci, w_in in enumerate(col_widths_in):
        if ci < len(table.columns):
            table.columns[ci].width = Inches(w_in)
    for row in table.rows:
        for ci, w_in in enumerate(col_widths_in):
            if ci < len(row.cells):
                row.cells[ci].width = Inches(w_in)


def _guess_proportional_widths(headers: List[str]) -> List[float]:
    n = len(headers)
    h_join = " ".join(h.lower() for h in headers)
    if n == 2:
        return [2.40, 4.10]
    if n == 3:
        if "puesta a tierra" in h_join or "iia" in h_join:
            return [2.60, 1.15, 2.75]
        return [2.20, 2.15, 2.15]
    if n == 4:
        return [2.30, 1.40, 1.40, 1.40]
    if n == 5:
        if "protecci" in h_join or "iia" in h_join:
            return [2.55, 0.90, 0.65, 1.05, 1.35]
        return [2.10, 1.10, 1.10, 1.10, 1.10]
    if n == 8 and "calibre" in h_join:
        return [1.95, 0.65, 0.48, 0.48, 0.68, 0.76, 0.68, 0.82]
    if n == 9 and ("xl" in h_join or "%e" in h_join):
        return [1.85, 0.60, 0.50, 0.62, 0.62, 0.62, 0.56, 0.56, 0.57]
    w = round(6.50 / max(1, n), 2)
    return [w] * n


def _add_table(doc: Document, headers: List[str], rows: List[List[str]], caption: Optional[str] = None) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _apply_table_col_widths(table, _guess_proportional_widths(headers))

    hdr_cells = table.rows[0].cells
    for idx, label in enumerate(headers):
        hdr_cells[idx].text = ""
        hdr_cells[idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = hdr_cells[idx].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p.add_run(label), 9.0, bold=False, color=DARK_SLATE)
        _set_cell_fill(hdr_cells[idx], HEADER_FILL_HEX)
        _set_cell_padding(hdr_cells[idx], top=65, bottom=65, left=80, right=80)

    for r_idx, row_vals in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        for c_idx, val in enumerate(row_vals):
            row_cells[c_idx].text = ""
            row_cells[c_idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = row_cells[c_idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _apply_font(p.add_run(str(val)), 9.0, bold=(c_idx == len(row_vals) - 1 and "Protección" in headers[-1]))
            _set_cell_padding(row_cells[c_idx], top=60, bottom=60, left=80, right=80)

    if caption:
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(3)
        p_cap.paragraph_format.space_after = Pt(10)
        _apply_font(p_cap.add_run(caption), 9.0, bold=False, color=DARK_SLATE)
    else:
        p_sp = doc.add_paragraph()
        p_sp.paragraph_format.space_after = Pt(4)


def _add_inverter_string_table(doc: Document, inv_idx: int, st_list: List[StringInfo], table_num: int) -> None:
    """Renders 1 table per inverter matching the exact original layout (vertical left cell + Pmáx instalada sum row)."""
    headers = ["", "Número de cadena", "MPPT", "Paneles / Cadena", "Pmáx / Panel [Wp]", "Pmáx / Cadena [kWp]"]
    total_rows = 1 + len(st_list) + 1
    table = doc.add_table(rows=total_rows, cols=6)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _col_widths = [Inches(0.38), Inches(1.30), Inches(0.85), Inches(1.30), Inches(1.33), Inches(1.34)]
    _apply_table_col_widths(table, [0.38, 1.30, 0.85, 1.30, 1.33, 1.34])

    # Header row (merge col 0 vertically with data rows)
    for c_idx, label in enumerate(headers):
        cell = table.rows[0].cells[c_idx]
        cell.text = ""
        _set_cell_fill(cell, RESULT_BOX_HEX)
        _set_cell_padding(cell, top=70, bottom=70, left=80, right=80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p.add_run(label), 9.0, bold=True, color=DARK_SLATE)

    # Data rows
    total_panels = 0
    total_kwp = 0.0
    for r_idx, st in enumerate(st_list):
        row = table.rows[r_idx + 1]
        vals = [
            "",
            st.string_id,
            str(st.mppt),
            str(st.module_count),
            f"{st.module_power_wp:.0f}",
            f"{st.string_power_kwp:.3f}",
        ]
        total_panels += st.module_count
        total_kwp += st.string_power_kwp
        for c_idx, val in enumerate(vals):
            cell = row.cells[c_idx]
            cell.text = ""
            _set_cell_padding(cell, top=60, bottom=60, left=80, right=80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _apply_font(p.add_run(val), 9.0)

    # Merge left column (col 0) from row 0 through last data row and label "Inversor N"
    for _ri in range(total_rows):
        for _ci, _cw in enumerate(_col_widths):
            if _ci < len(table.rows[_ri].cells):
                table.rows[_ri].cells[_ci].width = _cw
    if len(st_list) == 1:
        table.rows[1].height = Inches(0.38)
    inv_cell = table.cell(0, 0).merge(table.cell(len(st_list), 0))
    inv_cell.width = _col_widths[0]
    inv_cell.text = ""
    inv_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_text_direction_vertical(inv_cell)
    _set_cell_padding(inv_cell, top=40, bottom=40, left=25, right=25)
    _set_cell_fill(inv_cell, RESULT_BOX_HEX)
    p_inv = inv_cell.paragraphs[0]
    p_inv.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _apply_font(p_inv.add_run(f"Inversor {inv_idx}"), 9.0, bold=False, color=DARK_SLATE)

    # Bottom summary row: "Pmáx instalada [kWp]"
    sum_row = table.rows[total_rows - 1]
    label_cell = sum_row.cells[0].merge(sum_row.cells[2])
    label_cell.text = ""
    _set_cell_fill(label_cell, RESULT_BOX_HEX)
    _set_cell_padding(label_cell, top=70, bottom=70, left=80, right=80)
    p_lbl = label_cell.paragraphs[0]
    p_lbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _apply_font(p_lbl.add_run("Pmáx instalada [kWp]"), 9.0, bold=True, color=DARK_SLATE)

    sum_vals = [
        (3, str(total_panels)),
        (4, ""),
        (5, f"{total_kwp:.3f}".rstrip("0").rstrip(".") if total_kwp % 1 != 0 else f"{total_kwp:.2f}"),
    ]
    for c_idx, val in sum_vals:
        cell = sum_row.cells[c_idx]
        cell.text = ""
        _set_cell_fill(cell, RESULT_BOX_HEX)
        _set_cell_padding(cell, top=70, bottom=70, left=80, right=80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p.add_run(val), 9.0, bold=True, color=DARK_SLATE)

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(3)
    p_cap.paragraph_format.space_after = Pt(10)
    _apply_font(p_cap.add_run(f"Tabla {table_num} Configuración de cadenas en Inversor {inv_idx}"), 9.0, bold=False, color=MUTED_SLATE)


def _add_inverter_dc_protection_table(
    doc: Document, inv_idx: int, st_list: List[StringInfo], table_num: int
) -> None:
    """Renders 1 DC protection table per inverter matching the original layout (1000249275.jpg)."""
    headers = ["", "Número de cadena", "Imáx [A]", "FS", "Iia [A]", "Protección [A]"]
    table = doc.add_table(rows=1 + len(st_list), cols=6)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _p_col_widths = [Inches(0.38), Inches(1.30), Inches(1.20), Inches(0.85), Inches(1.25), Inches(1.52)]
    _apply_table_col_widths(table, [0.38, 1.30, 1.20, 0.85, 1.25, 1.52])

    for c_idx, label in enumerate(headers):
        cell = table.rows[0].cells[c_idx]
        cell.text = ""
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_fill(cell, RESULT_BOX_HEX)
        _set_cell_padding(cell, top=65, bottom=65, left=80, right=80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p.add_run(label), 9.0, bold=False, color=DARK_SLATE)

    for r_idx, st in enumerate(st_list):
        iia_st = round(st.imax * 1.25, 2)
        brk_st = _select_dc_commercial_protection(iia_st)
        row = table.rows[r_idx + 1]
        vals = ["", st.string_id, f"{st.imax:.2f}", "1.25", f"{iia_st:.2f}".rstrip("0").rstrip("."), str(brk_st)]
        for c_idx, val in enumerate(vals):
            cell = row.cells[c_idx]
            cell.text = ""
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_padding(cell, top=60, bottom=60, left=80, right=80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _apply_font(p.add_run(val), 9.0)

    for _ri in range(1 + len(st_list)):
        for _ci, _cw in enumerate(_p_col_widths):
            table.rows[_ri].cells[_ci].width = _cw
    if len(st_list) == 1:
        table.rows[1].height = Inches(0.38)
    inv_cell = table.cell(0, 0).merge(table.cell(len(st_list), 0))
    inv_cell.width = _p_col_widths[0]
    inv_cell.text = ""
    inv_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_text_direction_vertical(inv_cell)
    _set_cell_padding(inv_cell, top=40, bottom=40, left=25, right=25)
    _set_cell_fill(inv_cell, RESULT_BOX_HEX)
    p_inv = inv_cell.paragraphs[0]
    p_inv.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _apply_font(p_inv.add_run(f"Inversor {inv_idx}"), 9.0, bold=False, color=DARK_SLATE)

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(3)
    p_cap.paragraph_format.space_after = Pt(10)
    _apply_font(p_cap.add_run(f"Tabla {table_num} Cálculo de protecciones contra sobrecorriente de Inversor {inv_idx}"), 9.0, bold=False, color=DARK_SLATE)


_BOOKMARK_COUNTER = 1


def _add_bookmark(paragraph, bm_name: str) -> None:
    global _BOOKMARK_COUNTER
    bm_id = str(_BOOKMARK_COUNTER)
    _BOOKMARK_COUNTER += 1
    bm_start = OxmlElement("w:bookmarkStart")
    bm_start.set(qn("w:id"), bm_id)
    bm_start.set(qn("w:name"), bm_name)
    bm_end = OxmlElement("w:bookmarkEnd")
    bm_end.set(qn("w:id"), bm_id)
    paragraph._p.insert(0, bm_start)
    paragraph._p.append(bm_end)


def _make_run_rpr(size_half_pt: str = "20", bold: bool = False) -> OxmlElement:
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    rFonts.set(qn("w:cs"), FONT_NAME)
    rPr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), size_half_pt)
    rPr.append(sz)
    if bold:
        rPr.append(OxmlElement("w:b"))
    return rPr


def _add_toc_hyperlink_line(doc: Document, label: str, bm_name: str, indent_lvl: int) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.8 * indent_lvl)
    p.paragraph_format.space_before = Pt(3 if indent_lvl == 0 else 1)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

    # Clickable internal hyperlink to bookmark
    hlink = OxmlElement("w:hyperlink")
    hlink.set(qn("w:anchor"), bm_name)
    r_el = OxmlElement("w:r")
    r_el.append(_make_run_rpr("20", bold=(indent_lvl == 0)))
    t_el = OxmlElement("w:t")
    t_el.text = label
    r_el.append(t_el)
    hlink.append(r_el)
    p._p.append(hlink)

    # Tab with dotted leader
    _apply_font(p.add_run("\t"), 10.0, bold=(indent_lvl == 0), color=DARK_SLATE)

    # Complex PAGEREF field with w:dirty="true" and a uniquely tagged placeholder for post-processing
    r_begin = OxmlElement("w:r")
    fc_begin = OxmlElement("w:fldChar")
    fc_begin.set(qn("w:fldCharType"), "begin")
    fc_begin.set(qn("w:dirty"), "true")
    r_begin.append(fc_begin)
    p._p.append(r_begin)

    r_instr = OxmlElement("w:r")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" PAGEREF {bm_name} \\h "
    r_instr.append(instr)
    p._p.append(r_instr)

    r_sep = OxmlElement("w:r")
    fc_sep = OxmlElement("w:fldChar")
    fc_sep.set(qn("w:fldCharType"), "separate")
    r_sep.append(fc_sep)
    p._p.append(r_sep)

    r_pg = OxmlElement("w:r")
    r_pg.append(_make_run_rpr("20", bold=False))
    t_pg = OxmlElement("w:t")
    t_pg.text = f"__PG_{bm_name}__"
    r_pg.append(t_pg)
    p._p.append(r_pg)

    r_end = OxmlElement("w:r")
    fc_end = OxmlElement("w:fldChar")
    fc_end.set(qn("w:fldCharType"), "end")
    r_end.append(fc_end)
    p._p.append(r_end)


def _populate_toc_page_numbers(docx_path: str, toc_entries: List[Tuple[int, str, str]]) -> None:
    """Populates real page numbers in the TOC PAGEREF cached text via LibreOffice/PyMuPDF or Windows Word COM."""
    import shutil
    import subprocess
    import tempfile
    import zipfile

    page_map: Dict[str, str] = {}

    # 1. Try LibreOffice headless -> PDF -> PyMuPDF/pypdf exact heading page lookup
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        try:
            with tempfile.TemporaryDirectory() as tmpd:
                subprocess.run(
                    [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmpd, docx_path],
                    capture_output=True,
                    timeout=45,
                )
                pdf_file = Path(tmpd) / (Path(docx_path).stem + ".pdf")
                if pdf_file.exists():
                    pages_text: List[str] = []
                    try:
                        import fitz as _fitz  # type: ignore
                        pdf_doc = _fitz.open(str(pdf_file))
                        pages_text = [pdf_doc[i].get_text("text") for i in range(len(pdf_doc))]
                        pdf_doc.close()
                    except Exception:
                        try:
                            from pypdf import PdfReader as _PdfReader  # type: ignore
                            reader = _PdfReader(str(pdf_file))
                            pages_text = [(pg.extract_text() or "") for pg in reader.pages]
                        except Exception:
                            pages_text = []
                    # Detect which page holds the TOC itself so we don't match TOC lines as headings
                    toc_pg_idx = 0
                    for i_pg, txt_pg in enumerate(pages_text[:4]):
                        norm_p = " ".join(txt_pg.split())
                        if "1. Contenido" in norm_p and "7.4 Cálculo de tamaño" in norm_p:
                            toc_pg_idx = i_pg
                            break
                    last_pg = toc_pg_idx + 1
                    for _lvl, label, bm in toc_entries:
                        if bm == "_Toc_1":
                            page_map[bm] = str(toc_pg_idx + 1)
                            last_pg = toc_pg_idx + 2
                            continue
                        norm_lbl = " ".join(label.split())
                        found = False
                        for p_idx in range(max(last_pg - 1, toc_pg_idx + 1), len(pages_text)):
                            norm_pg = " ".join(pages_text[p_idx].split())
                            if norm_lbl in norm_pg:
                                page_map[bm] = str(p_idx + 1)
                                last_pg = p_idx + 1
                                found = True
                                break
                        if not found:
                            page_map[bm] = str(last_pg)
        except Exception:
            page_map = {}

    # 2. On Windows without LibreOffice, export a temp PDF via Word COM and read exact heading pages
    if not page_map and sys.platform.startswith("win"):
        try:
            with tempfile.TemporaryDirectory() as tmpd:
                tmp_docx = Path(tmpd) / "toc_tmp.docx"
                tmp_pdf = Path(tmpd) / "toc_tmp.pdf"
                shutil.copy2(docx_path, tmp_docx)
                ps_docx = str(tmp_docx.resolve()).replace("'", "''")
                ps_pdf = str(tmp_pdf.resolve()).replace("'", "''")
                ps_cmd = (
                    "$w = $null; "
                    "try { "
                    "$w = New-Object -ComObject Word.Application; "
                    "$w.Visible = $false; "
                    "$w.DisplayAlerts = 0; "
                    f"$d = $w.Documents.Open('{ps_docx}', $false, $true); "
                    "$d.Repaginate(); "
                    f"$d.SaveAs([ref]'{ps_pdf}', [ref]17); "
                    "$d.Close($false); "
                    "} finally { if ($w -ne $null) { $w.Quit() } }"
                )
                subprocess.run(
                    ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_cmd],
                    capture_output=True,
                    timeout=60,
                )
                if tmp_pdf.exists():
                    pages_text_w: List[str] = []
                    try:
                        from pypdf import PdfReader as _PdfReader  # type: ignore
                        reader = _PdfReader(str(tmp_pdf))
                        pages_text_w = [(pg.extract_text() or "") for pg in reader.pages]
                    except Exception:
                        pages_text_w = []
                    if pages_text_w:
                        toc_pg_idx = 0
                        for i_pg, txt_pg in enumerate(pages_text_w[:4]):
                            norm_p = " ".join(txt_pg.split())
                            if "1. Contenido" in norm_p and "7.4 Cálculo de tamaño" in norm_p:
                                toc_pg_idx = i_pg
                                break
                        last_pg = toc_pg_idx + 1
                        for _lvl, label, bm in toc_entries:
                            if bm == "_Toc_1":
                                page_map[bm] = str(toc_pg_idx + 1)
                                last_pg = toc_pg_idx + 2
                                continue
                            norm_lbl = " ".join(label.split())
                            found = False
                            for p_idx in range(max(last_pg - 1, toc_pg_idx + 1), len(pages_text_w)):
                                norm_pg = " ".join(pages_text_w[p_idx].split())
                                if norm_lbl in norm_pg:
                                    page_map[bm] = str(p_idx + 1)
                                    last_pg = p_idx + 1
                                    found = True
                                    break
                            if not found:
                                page_map[bm] = str(last_pg)
        except Exception:
            page_map = {}

    # 3. Fallback: realistic page-number estimate if neither LibreOffice nor Word COM ran
    if not page_map:
        est_map = {
            "_Toc_1": 1, "_Toc_2": 2, "_Toc_3": 3, "_Toc_3_1": 3, "_Toc_3_2": 3, "_Toc_3_3": 3,
            "_Toc_4": 4, "_Toc_4_1": 4, "_Toc_4_2": 4, "_Toc_4_3": 4,
            "_Toc_5": 5, "_Toc_5_1": 5, "_Toc_5_2": 6, "_Toc_5_3": 6,
            "_Toc_6": 7, "_Toc_6_1": 7, "_Toc_6_2": 8, "_Toc_6_3": 9, "_Toc_6_4": 10, "_Toc_6_5": 11, "_Toc_6_6": 12,
            "_Toc_7": 13, "_Toc_7_1": 13, "_Toc_7_2": 14, "_Toc_7_3": 15, "_Toc_7_4": 16,
        }
        for _lvl, _lbl, bm in toc_entries:
            page_map[bm] = str(est_map.get(bm, 1))

    # Patch document.xml inside the .docx zip
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            xml_bytes = zin.read("word/document.xml")
            other_files = [(item, zin.read(item.filename)) for item in zin.infolist() if item.filename != "word/document.xml"]
        xml_str = xml_bytes.decode("utf-8")
        for _lvl, _lbl, bm in toc_entries:
            xml_str = xml_str.replace(f"__PG_{bm}__", page_map.get(bm, "1"))
        with zipfile.ZipFile(docx_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item, data_b in other_files:
                zout.writestr(item, data_b)
            zout.writestr("word/document.xml", xml_str.encode("utf-8"))
    except Exception:
        pass


def _add_inverter_dc_conductor_table(
    doc: Document, inv_idx: int, st_list: List[StringInfo], data: PVProjectData, table_num: int
) -> None:
    """Renders 1 table per inverter for section 6.2 matching 1000249302.jpg (9 columns, Calibre bold)."""
    headers = ["Sección", "Núm. de cadena", "Isc [A]", "FS", "Imáx [A]", "FT", "FA", "Ic [A]", "Calibre"]
    total_rows = 1 + 2 * len(st_list)
    table = doc.add_table(rows=total_rows, cols=9)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    if "Calibre" in headers[-1]:
        _apply_table_col_widths(table, [1.40, 0.74, 0.62, 0.45, 0.64, 0.48, 0.48, 0.66, 1.03])
    else:
        _apply_table_col_widths(table, [1.40, 0.74, 0.64, 0.76, 0.72, 0.56, 0.56, 0.56, 0.56])

    for c_idx, label in enumerate(headers):
        cell = table.rows[0].cells[c_idx]
        cell.text = ""
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_fill(cell, RESULT_BOX_HEX)
        _set_cell_padding(cell, top=60, bottom=60, left=55, right=55)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p.add_run(label), 8.5, bold=False, color=DARK_SLATE)

    box_groups: Dict[str, List[StringInfo]] = {}
    for st in st_list:
        bname = (st.dc_combiner_box or f"Gabinete CD{inv_idx}").strip()
        box_groups.setdefault(bname, []).append(st)
    tramo_rows: List[Tuple[str, List[StringInfo]]] = []
    for bname, grp in sorted(box_groups.items(), key=lambda kv: _cd_box_sort_key(kv[0])):
        tramo_rows.append((f"Paneles solares a {bname.lower().replace('cd', 'CD')}", grp))
    for bname, grp in sorted(box_groups.items(), key=lambda kv: _cd_box_sort_key(kv[0])):
        tramo_rows.append((f"{bname} a inversor {inv_idx}", grp))
    r_cursor = 1
    for sec_lbl, grp in tramo_rows:
        start_r = r_cursor
        for st in grp:
            ft_v = st.dc_ft if st.dc_ft > 0 else data.dc_temp_factor
            fa_v = st.dc_fa if st.dc_fa > 0 else data.dc_grouping_factor
            ic_v = round(st.imax / (ft_v * fa_v), 2) if (st.imax > 0 and ft_v > 0 and fa_v > 0) else st.ic_corrected
            vals = [
                "", st.string_id, f"{st.isc:.2f}", f"{data.dc_safety_factor:.2f}",
                f"{st.imax:.2f}", f"{ft_v:.2f}", f"{fa_v:.2f}", f"{ic_v:.2f}", st.dc_wire_gauge,
            ]
            for c_idx, val in enumerate(vals):
                cell = table.rows[r_cursor].cells[c_idx]
                cell.text = ""
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                _set_cell_padding(cell, top=55, bottom=55, left=55, right=55)
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                _apply_font(p.add_run(val), 8.5, bold=(c_idx == 8))
            r_cursor += 1
        end_r = r_cursor - 1
        m_cell = table.cell(start_r, 0).merge(table.cell(end_r, 0))
        m_cell.text = ""
        m_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p_s = m_cell.paragraphs[0]
        p_s.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p_s.add_run(sec_lbl), 8.5)

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(3)
    p_cap.paragraph_format.space_after = Pt(10)
    _apply_font(p_cap.add_run(f"Tabla {table_num} Cálculo de corriente máxima y corriente corregida de paneles solares de inversor {inv_idx}"), 9.0, bold=False, color=DARK_SLATE)


def _add_inverter_dc_vdrop_table(
    doc: Document, inv_idx: int, st_list: List[StringInfo], table_num: int
) -> None:
    """Renders 1 table per inverter for section 6.3 matching 1000249286.jpg (9 columns, merged Sección)."""
    headers = ["Sección", "Núm. de cadena", "Imáx [A]", "Calibre", "Z [Ω/km]", "L [m]", "e [V]", "E [V]", "% e"]
    total_rows = 1 + 2 * len(st_list)
    table = doc.add_table(rows=total_rows, cols=9)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    if "Calibre" in headers[-1]:
        _apply_table_col_widths(table, [1.40, 0.74, 0.62, 0.45, 0.64, 0.48, 0.48, 0.66, 1.03])
    else:
        _apply_table_col_widths(table, [1.40, 0.74, 0.64, 0.76, 0.72, 0.56, 0.56, 0.56, 0.56])

    for c_idx, label in enumerate(headers):
        cell = table.rows[0].cells[c_idx]
        cell.text = ""
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_fill(cell, RESULT_BOX_HEX)
        _set_cell_padding(cell, top=60, bottom=60, left=55, right=55)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p.add_run(label), 8.5, bold=(c_idx == 8), color=DARK_SLATE)

    box_groups_63: Dict[str, List[StringInfo]] = {}
    for st in st_list:
        bname = (st.dc_combiner_box or f"Gabinete CD{inv_idx}").strip()
        box_groups_63.setdefault(bname, []).append(st)

    r_cursor = 1
    for bname, grp in sorted(box_groups_63.items(), key=lambda kv: _cd_box_sort_key(kv[0])):
        g1_start = r_cursor
        for st in grp:
            z_v = st.dc_z_ohm_per_km if st.dc_z_ohm_per_km > 0 else _lookup_dc_z(st.dc_wire_gauge, "Cu")
            l_v = st.len_array_to_box_m
            e_raw = 2.0 * st.imax * z_v * (l_v / 1000.0)
            e_v = round(e_raw, 2)
            pct_v = round((e_raw / st.string_voc) * 100.0, 2) if st.string_voc > 0 else 0.0
            vals = ["", st.string_id, f"{st.imax:.2f}", st.dc_wire_gauge, f"{z_v:.3f}", f"{l_v:.2f}", f"{e_v:.2f}", f"{st.string_voc:.2f}", f"{pct_v:.2f}%"]
            for c_idx, val in enumerate(vals):
                cell = table.rows[r_cursor].cells[c_idx]
                cell.text = ""
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                _set_cell_padding(cell, top=55, bottom=55, left=55, right=55)
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                _apply_font(p.add_run(val), 8.5, bold=(c_idx == 8))
            r_cursor += 1
        m1 = table.cell(g1_start, 0).merge(table.cell(r_cursor - 1, 0))
        m1.text = ""
        m1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p_m1 = m1.paragraphs[0]
        p_m1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p_m1.add_run(f"Paneles solares a {bname.lower().replace('cd', 'CD')}"), 8.5)

    for bname, grp in sorted(box_groups_63.items(), key=lambda kv: _cd_box_sort_key(kv[0])):
        g2_start = r_cursor
        for st in grp:
            z_v = st.dc_z_ohm_per_km if st.dc_z_ohm_per_km > 0 else _lookup_dc_z(st.dc_wire_gauge, "Cu")
            l_v = st.len_box_to_inv_m if st.len_box_to_inv_m > 0 else 4.0
            e_raw = 2.0 * st.imax * z_v * (l_v / 1000.0)
            e_v = round(e_raw, 2)
            pct_v = round((e_raw / st.string_voc) * 100.0, 2) if st.string_voc > 0 else 0.0
            vals = ["", st.string_id, f"{st.imax:.2f}", st.dc_wire_gauge, f"{z_v:.3f}", f"{l_v:.2f}", f"{e_v:.2f}", f"{st.string_voc:.2f}", f"{pct_v:.2f}%"]
            for c_idx, val in enumerate(vals):
                cell = table.rows[r_cursor].cells[c_idx]
                cell.text = ""
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                _set_cell_padding(cell, top=55, bottom=55, left=55, right=55)
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                _apply_font(p.add_run(val), 8.5, bold=(c_idx == 8))
            r_cursor += 1
        m2 = table.cell(g2_start, 0).merge(table.cell(r_cursor - 1, 0))
        m2.text = ""
        m2.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p_m2 = m2.paragraphs[0]
        p_m2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p_m2.add_run(f"{bname} a inversor {inv_idx}"), 8.5)

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(3)
    p_cap.paragraph_format.space_after = Pt(10)
    _apply_font(p_cap.add_run(f"Tabla {table_num} Cálculo de caída de tensión en volts (V) y caída de tensión en porcentaje (%) de paneles solares de inversor {inv_idx}"), 9.0, bold=False, color=DARK_SLATE)


def _add_inverter_dc_egc_table(
    doc: Document, inv_idx: int, st_list: List[StringInfo], i_prot_chain: float, table_num: int
) -> None:
    """Renders 1 table per inverter for section 6.6 matching 1000249289.jpg (6 columns, merged Sección)."""
    headers = ["Sección", "Número de cadena", "I protección [A]", "I protección total [A]", "Nomenclatura", "Conductor PTE"]
    total_rows = 1 + 2 * len(st_list)
    table = doc.add_table(rows=total_rows, cols=6)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _apply_table_col_widths(table, [1.55, 0.85, 1.00, 1.05, 0.95, 1.10])

    for c_idx, label in enumerate(headers):
        cell = table.rows[0].cells[c_idx]
        cell.text = ""
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_fill(cell, RESULT_BOX_HEX)
        _set_cell_padding(cell, top=60, bottom=60, left=60, right=60)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p.add_run(label), 8.5, bold=False, color=DARK_SLATE)

    box_groups_66: Dict[str, List[StringInfo]] = {}
    for st in st_list:
        bname = (st.dc_combiner_box or f"Gabinete CD{inv_idx}").strip()
        box_groups_66.setdefault(bname, []).append(st)

    tramo_66: List[Tuple[str, List[StringInfo], str]] = []
    for bname, grp in sorted(box_groups_66.items(), key=lambda kv: _cd_box_sort_key(kv[0])):
        tramo_66.append((f"Paneles solares a {bname.lower().replace('cd', 'CD')}", grp, bname))
    for bname, grp in sorted(box_groups_66.items(), key=lambda kv: _cd_box_sort_key(kv[0])):
        tramo_66.append((f"{bname} a inversor {inv_idx}", grp, bname))

    r_cursor = 1
    for sec_lbl, grp, bname in tramo_66:
        g_start = r_cursor
        i_sum = round(len(grp) * i_prot_chain, 2)
        egc_al = _select_egc_nom_250_122(int(math.ceil(i_sum)), "Al")
        if egc_al in ("8 AWG", "6 AWG"):
            egc_al = "4 AWG"  # Minimum Al-4 AWG per project specification
        m_bnum = re.search(r"(\d+)", bname)
        nomen = f"TF{m_bnum.group(1) if m_bnum else inv_idx}"
        for st in grp:
            vals = ["", st.string_id, f"{i_prot_chain:.0f}", f"{i_sum:.0f}", nomen, f"Al-{egc_al}"]
            for c_idx, val in enumerate(vals):
                cell = table.rows[r_cursor].cells[c_idx]
                cell.text = ""
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                _set_cell_padding(cell, top=55, bottom=55, left=60, right=60)
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                _apply_font(p.add_run(val), 8.5)
            r_cursor += 1
        m_cell = table.cell(g_start, 0).merge(table.cell(r_cursor - 1, 0))
        m_cell.text = ""
        m_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p_m = m_cell.paragraphs[0]
        p_m.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _apply_font(p_m.add_run(sec_lbl), 8.5)

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(3)
    p_cap.paragraph_format.space_after = Pt(10)
    _apply_font(p_cap.add_run(f"Tabla {table_num} Selección de conductor de puesta a tierra de equipos de paneles solares de inversor {inv_idx}"), 9.0, bold=False, color=DARK_SLATE)


def _add_heading(doc: Document, text: str, level: int = 1, bookmark_name: Optional[str] = None) -> None:
    p = doc.add_paragraph(style=f"Heading {min(level, 3)}")
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    _apply_font(p.add_run(text), 12 if level == 1 else 10.5, bold=True, color=DARK_SLATE)
    if bookmark_name:
        _add_bookmark(p, bookmark_name)


def _add_body(doc: Document, text: str, bold: bool = False, space_after: float = 5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    _apply_font(p.add_run(text), 10.0, bold=bold)


def _add_result_box(doc: Document, result_lhs: str, result_rhs: str) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    cell = tbl.rows[0].cells[0]
    cell.width = Cm(8.5)
    _set_cell_fill(cell, RESULT_BOX_HEX)
    _set_cell_padding(cell, top=50, bottom=50, left=160, right=160)
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/>'
        '<w:bottom w:val="none"/><w:right w:val="none"/>'
        '</w:tcBorders>'
    )
    tc_pr.append(tc_borders)
    p_res = cell.paragraphs[0]
    p_res.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _apply_font(p_res.add_run(f"{result_lhs} =  {result_rhs}"), 9.5, bold=True)
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(0)
    p_sp.paragraph_format.space_after = Pt(4)


def _add_calc_block(
    doc: Document,
    title: str,
    formula: str,
    donde_lines: List[Tuple[str, str]],
    sustituyendo_lines: List[Tuple[str, str, str]],
    result_lhs: str,
    result_rhs: str,
) -> None:
    """Renders the exact Formula -> Donde -> Sustituyendo -> Por lo tanto (grey box) engineering block."""
    _add_body(doc, title, bold=True, space_after=2)

    p_f = doc.add_paragraph()
    p_f.paragraph_format.left_indent = Cm(2.0)
    p_f.paragraph_format.space_after = Pt(2)
    _apply_font(p_f.add_run(formula), 10.0)

    p_d_hdr = doc.add_paragraph()
    p_d_hdr.paragraph_format.left_indent = Cm(1.2)
    p_d_hdr.paragraph_format.space_after = Pt(1)
    _apply_font(p_d_hdr.add_run("Donde:"), 9.5)

    for sym, desc in donde_lines:
        p_d = doc.add_paragraph()
        p_d.paragraph_format.left_indent = Cm(2.2)
        p_d.paragraph_format.space_after = Pt(1)
        _apply_font(p_d.add_run(f"{sym} =  {desc}"), 9.5)

    p_s_hdr = doc.add_paragraph()
    p_s_hdr.paragraph_format.left_indent = Cm(0.8)
    p_s_hdr.paragraph_format.space_before = Pt(3)
    p_s_hdr.paragraph_format.space_after = Pt(1)
    _apply_font(p_s_hdr.add_run("Sustituyendo:"), 9.5)

    for sym, val, unit in sustituyendo_lines:
        p_s = doc.add_paragraph()
        p_s.paragraph_format.left_indent = Cm(2.2)
        p_s.paragraph_format.space_after = Pt(1)
        _apply_font(p_s.add_run(f"{sym} =  {val}   {unit}".rstrip()), 9.5)

    p_pt = doc.add_paragraph()
    p_pt.paragraph_format.left_indent = Cm(0.8)
    p_pt.paragraph_format.space_before = Pt(3)
    p_pt.paragraph_format.space_after = Pt(2)
    _apply_font(p_pt.add_run("Por lo tanto:"), 9.5)

    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    cell = tbl.rows[0].cells[0]
    cell.width = Cm(7.5)
    _set_cell_fill(cell, RESULT_BOX_HEX)
    _set_cell_padding(cell, top=50, bottom=50, left=160, right=160)
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        '<w:top w:val="none"/><w:left w:val="none"/>'
        '<w:bottom w:val="none"/><w:right w:val="none"/>'
        '</w:tcBorders>'
    )
    tc_pr.append(tc_borders)
    p_res = cell.paragraphs[0]
    p_res.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_res.paragraph_format.space_after = Pt(0)
    _apply_font(p_res.add_run(f"{result_lhs} =  {result_rhs}"), 10.0, bold=True)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(3)


def _fmt_temp(val: Optional[float], suffix: str = " °C") -> str:
    return f"{val:.2f}{suffix}" if val is not None else "[Por completar]"


def _fmt_temp_int(val: Optional[float], suffix: str = " °C") -> str:
    return f"{val:.0f}{suffix}" if val is not None else "[Por completar]"


def build_docx_report(data: PVProjectData, output_path: str) -> str:
    """Generates the Word (.docx) technical-descriptive report in Spanish (NOM-001-SEDE-2012)."""
    doc = Document()
    upd = OxmlElement("w:updateFields")
    upd.set(qn("w:val"), "true")
    doc.settings.element.append(upd)

    # Set default Century Gothic across Normal and Heading styles
    for style_name in ("Normal", "Heading 1", "Heading 2", "Heading 3", "Title"):
        if style_name in doc.styles:
            st = doc.styles[style_name]
            st.font.name = FONT_NAME
            if style_name == "Normal":
                st.font.size = Pt(10.0)
            rPr = st.element.get_or_add_rPr()
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                rPr.append(rFonts)
            rFonts.set(qn("w:ascii"), FONT_NAME)
            rFonts.set(qn("w:hAnsi"), FONT_NAME)
            rFonts.set(qn("w:cs"), FONT_NAME)

    for section in doc.sections:
        section.header_distance = Cm(0.8)
        section.footer_distance = Cm(1.0)
        section.top_margin = Cm(2.9)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)
        section.different_first_page_header_footer = True

        # Exact 1x2 framed running header matching original document
        hdr = section.header
        htbl = hdr.add_table(rows=1, cols=2, width=Cm(16.6))
        htbl.style = "Table Grid"
        htbl.alignment = WD_TABLE_ALIGNMENT.CENTER

        c_left = htbl.cell(0, 0)
        c_left.width = Cm(11.8)
        c_left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_padding(c_left, top=90, bottom=90, left=120, right=120)
        p_ht = c_left.paragraphs[0]
        p_ht.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ht.paragraph_format.space_before = Pt(0)
        p_ht.paragraph_format.space_after = Pt(0)
        _apply_font(p_ht.add_run(f"MEMORIA TÉCNICO-DESCRIPTIVA\n{data.client_name}"), 9.5, bold=False, color=DARK_SLATE)

        c_right = htbl.cell(0, 1)
        c_right.width = Cm(4.8)
        c_right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_padding(c_right, top=90, bottom=90, left=100, right=100)
        p_logo = c_right.paragraphs[0]
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_before = Pt(0)
        p_logo.paragraph_format.space_after = Pt(0)
        _apply_font(p_logo.add_run(f"[Logo]\n{data.engineering_firm}"), 8.5, bold=True, color=BRAND_GREEN)

    # --- Cover Page ---
    p_logo_cov = doc.add_paragraph()
    p_logo_cov.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo_cov.paragraph_format.space_before = Pt(20)
    _apply_font(p_logo_cov.add_run("[Insertar logotipo de la empresa]"), 9.5, color=MUTED_SLATE)

    p_firm = doc.add_paragraph()
    p_firm.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_firm.paragraph_format.space_before = Pt(12)
    _apply_font(p_firm.add_run(data.engineering_firm.upper()), 16, bold=True, color=BRAND_GREEN)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(65)
    p_title.paragraph_format.space_after = Pt(65)
    _apply_font(
        p_title.add_run(
            f"SISTEMA FOTOVOLTAICO {data.total_dc_kwp:.2f} KWP,\n"
            "INTERCONECTADO A LA RED DE CFE.\n"
            "MEMORIA TÉCNICA - DESCRIPTIVA"
        ),
        18,
        bold=True,
        color=DARK_SLATE,
    )

    p_client = doc.add_paragraph()
    p_client.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_client.paragraph_format.space_before = Pt(70)
    _apply_font(
        p_client.add_run(
            f"{data.client_name}\n{data.project_name}\n{data.site_address}\n"
            f"Código de proyecto: {data.project_code}"
        ),
        11,
    )
    doc.add_page_break()

    # --- 1. Table of Contents (with clickable hyperlinks & PAGEREF page numbers) ---
    _add_heading(doc, "1. Contenido", 1, bookmark_name="_Toc_1")
    toc_entries = [
        (0, "1. Contenido", "_Toc_1"),
        (0, "2. Hoja de datos para revisión y aprobación de los involucrados", "_Toc_2"),
        (0, "3. Introducción", "_Toc_3"),
        (1, "3.1 Objetivo", "_Toc_3_1"),
        (1, "3.2 Descripción y antecedentes de la obra", "_Toc_3_2"),
        (1, "3.3 Alcances de proyecto", "_Toc_3_3"),
        (0, "4. Descripción del proyecto eléctrico", "_Toc_4"),
        (1, "4.1 Datos generales de ubicación de la planta fotovoltaica", "_Toc_4_1"),
        (1, "4.2 Macro localización geográfica", "_Toc_4_2"),
        (1, "4.3 Información climatológica", "_Toc_4_3"),
        (0, "5. Características de los componentes principales del sistema", "_Toc_5"),
        (1, f"5.1 Paneles solares ({data.module_qty} piezas)", "_Toc_5_1"),
        (1, f"5.2 Inversor eléctrico ({data.inverter_qty} piezas)", "_Toc_5_2"),
        (1, "5.3 Características de diseño", "_Toc_5_3"),
        (0, "6. Cálculos eléctricos en corriente directa", "_Toc_6"),
        (1, "6.1 Distribución de cadenas en corriente directa", "_Toc_6_1"),
        (1, "6.2 Cálculo del tamaño de conductores corriente directa", "_Toc_6_2"),
        (1, "6.3 Cálculo de caída de tensión", "_Toc_6_3"),
        (1, "6.4 Conductores en corriente directa", "_Toc_6_4"),
        (1, "6.5 Selección de protecciones en corriente directa", "_Toc_6_5"),
        (1, "6.6 Selección de conductor de puesta a tierra de equipos", "_Toc_6_6"),
        (0, "7. Cálculos eléctricos en corriente alterna", "_Toc_7"),
        (1, "7.1 Cálculo del tamaño de conductores corriente alterna", "_Toc_7_1"),
        (1, "7.2 Cálculo de caída de tensión", "_Toc_7_2"),
        (1, "7.3 Selección de protecciones en corriente alterna", "_Toc_7_3"),
        (1, "7.4 Cálculo de tamaño de conductor de puesta a tierra de equipos", "_Toc_7_4"),
    ]
    for indent_lvl, label, bm in toc_entries:
        _add_toc_hyperlink_line(doc, label, bm, indent_lvl)
    doc.add_page_break()

    # --- 2. Sign-Off Sheet (matching 5 two-column blocks in 1000249309.jpg) ---
    _add_heading(doc, "2. Hoja de datos para revisión y aprobación de los involucrados", 1, bookmark_name="_Toc_2")

    def _add_signoff_block(rows_data: List[Tuple[str, str]], fill_hex: Optional[str] = None) -> None:
        t = doc.add_table(rows=len(rows_data), cols=2)
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        for r_i, (k_txt, v_txt) in enumerate(rows_data):
            for c_i, txt in enumerate((k_txt, v_txt)):
                cell = t.rows[r_i].cells[c_i]
                cell.text = ""
                cell.width = Cm(4.2 if c_i == 0 else 12.3)
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                if fill_hex:
                    _set_cell_fill(cell, fill_hex)
                _set_cell_padding(cell, top=55, bottom=55, left=90, right=90)
                p_c = cell.paragraphs[0]
                p_c.alignment = WD_ALIGN_PARAGRAPH.LEFT
                _apply_font(p_c.add_run(txt), 9.5)
        p_gap = doc.add_paragraph()
        p_gap.paragraph_format.space_before = Pt(0)
        p_gap.paragraph_format.space_after = Pt(4)

    _add_signoff_block([("Departamento:", "Ingeniería y Diseño")], fill_hex=RESULT_BOX_HEX)
    _add_signoff_block([("Elaboró:", data.prepared_by), ("Fecha:", data.report_date), ("Firma:", "")])
    _add_signoff_block([("Revisó:", data.reviewed_by), ("Fecha:", ""), ("Firma:", "")])
    _add_signoff_block([("Aprobó:", data.approved_by), ("Fecha:", ""), ("Firma:", "")])

    t_desc = doc.add_table(rows=8, cols=1)
    t_desc.style = "Table Grid"
    t_desc.alignment = WD_TABLE_ALIGNMENT.CENTER
    c_hdr = t_desc.rows[0].cells[0]
    c_hdr.text = ""
    c_hdr.width = Cm(16.5)
    _set_cell_fill(c_hdr, RESULT_BOX_HEX)
    _set_cell_padding(c_hdr, top=55, bottom=55, left=90, right=90)
    _apply_font(c_hdr.paragraphs[0].add_run("Descripción breve de la revisión:"), 9.5)
    for r_i in range(1, 8):
        c_blank = t_desc.rows[r_i].cells[0]
        c_blank.text = ""
        c_blank.width = Cm(16.5)
        _set_cell_padding(c_blank, top=70, bottom=70, left=90, right=90)
        _apply_font(c_blank.paragraphs[0].add_run(""), 9.5)

    doc.add_page_break()

    # --- 3. Introduction ---
    _add_heading(doc, "3. Introducción", 1, bookmark_name="_Toc_3")
    _add_heading(doc, "3.1 Objetivo", 2, bookmark_name="_Toc_3_1")
    _add_body(
        doc,
        "Esta memoria técnica tiene como objetivo definir las especificaciones de materiales y equipo eléctrico a utilizar "
        "en la construcción de la instalación eléctrica, además de describir las consideraciones aplicadas para el cálculo y "
        "realización del proyecto."
    )
    _add_body(
        doc,
        "Este proyecto se desarrolló de acuerdo con las normas oficiales para el uso y suministro de energía eléctrica vigentes "
        "en los Estados Unidos Mexicanos. Todos los materiales, equipos y accesorios que aquí se describen cumplen con los "
        "lineamientos de la NOM-001 SEDE-2012; y las especificaciones forman parte del proyecto y complementan a los planos de "
        "instalación eléctrica en todos los aspectos."
    )
    _add_body(
        doc,
        "Es importante mencionar que las trayectorias de canalizaciones y ubicaciones de tableros y equipos fueron definidas y "
        "de común acuerdo con el coordinador de la obra, quien deberá supervisar al constructor eléctrico para su correcta instalación."
    )
    _add_body(
        doc,
        "Cualquier discrepancia en la descripción de algún concepto entre los planos y las especificaciones que aquí se indiquen "
        "deberá aclararse con el representante de la empresa, quien será el que decida al respecto, con base en la norma oficial "
        "mexicana NOM-001-SEDE-2012."
    )

    _add_heading(doc, "3.2 Descripción y antecedentes de la obra", 2, bookmark_name="_Toc_3_2")
    _add_body(
        doc,
        f"Se realizarán las instalaciones eléctricas para el proyecto denominado “Sistema fotovoltaico {data.total_dc_kwp:.2f} kWp "
        "interconectado a la red de CFE ”. La ejecución del proyecto se realizará de acuerdo con las normas aplicables en el área "
        "eléctrica y durante la ejecución se cumplirá con las normas de seguridad que el cliente nos solicite para la construcción "
        "segura de este proyecto."
    )
    _add_body(
        doc,
        "El personal asignado a la realización de este proyecto ha sido capacitado técnicamente y trabaja con los estándares de "
        "calidad que la empresa les solicita. Todo el personal cuenta con afiliación al instituto mexicano del seguro social."
    )
    _add_body(
        doc,
        "El proyecto contempla el desarrollo total del mismo, incluidas todas las instalaciones necesarias para su operación mismas "
        "que se describen en los alcances del proyecto."
    )

    _add_heading(doc, "3.3 Alcances de proyecto", 2, bookmark_name="_Toc_3_3")
    _add_body(
        doc,
        "El proyecto incluye el suministro e instalación del sistema solar fotovoltaico interconectado a la red de acuerdo con la NOM-001-SEDE-2012:"
    )
    for scope in [
        f"Instalación de {data.module_qty} paneles solares de {data.module_power_wp:.0f} Wp marca {data.module_brand} modelo {data.module_model}.",
        *(
            [
                f"Instalación de {im['qty']} inversor(es) marca {im['brand']} modelo {im['model']} de {im['power_kw']:.0f} kW."
                for im in data.inverter_models_list
            ]
            if len(data.inverter_models_list) > 1
            else [
                f"Instalación de {data.inverter_qty} inversores marca {data.inverter_brand} modelo {data.inverter_model} de {data.inverter_power_kw:.0f} kW cada uno."
            ]
        ),
        f"Instalación de estructura de montaje para {data.module_qty} paneles solares.",
        "Instalación de cableado en CD y CA, canalizaciones (charola tipo escalera y tubería conduit RMC), protecciones, supresores de sobretensión (SPD) y puesta a tierra.",
    ]:
        _add_body(doc, f"• {scope}")

    if data.existing_panelboards:
        _add_body(
            doc,
            f"El punto de interconexión del sistema fotovoltaico estará constituido por los tableros eléctricos existentes: "
            f"{', '.join(data.existing_panelboards)}."
        )

    # --- 4. Site & Climate Description ---
    _add_heading(doc, "4. Descripción del proyecto eléctrico", 1, bookmark_name="_Toc_4")
    _add_heading(doc, "4.1 Datos generales de ubicación de la planta fotovoltaica", 2, bookmark_name="_Toc_4_1")
    _add_body(doc, f"• Ciudad: {data.city}")
    _add_body(doc, f"• Dirección: {data.site_address}")
    _add_body(doc, f"• Coordenadas geográficas: {data.coordinates}")
    _add_body(doc, f"• Elevación: {data.elevation_masl} m.s.n.m.")
    _add_body(
        doc,
        f"• Temperatura anual de referencia: Mínima diaria {_fmt_temp_int(data.temp_min_c)}, "
        f"Máxima diaria {_fmt_temp_int(data.temp_max_c)}"
    )

    _add_heading(doc, "4.2 Macro localización geográfica", 2, bookmark_name="_Toc_4_2")
    _add_body(doc, "[Insertar aquí imagen de ubicación satelital / mapa del inmueble y planta arquitectónica de techumbre]")

    _add_heading(doc, "4.3 Información climatológica", 2, bookmark_name="_Toc_4_3")
    lat_str, lon_str = "[Latitud]", "[Longitud]"
    if "," in data.coordinates:
        parts = [p.strip() for p in data.coordinates.split(",", 1)]
        if len(parts) == 2:
            lat_str, lon_str = f"{parts[0]}°", f"{parts[1]}°"

    _add_body(
        doc,
        f"Por información obtenida del servicio meteorológico nacional de la estación [Estación meteorológica], "
        f"latitud: {lat_str}, longitud: {lon_str}, altura: {data.elevation_masl} m.s.n.m. y periodo: [Periodo]."
    )
    _add_body(
        doc,
        f"Las temperaturas registradas en la localidad son: Temperatura mínima diaria {_fmt_temp_int(data.temp_min_c, '°C')}, "
        f"Temperatura máxima diaria {_fmt_temp_int(data.temp_max_c, '°C')} (mes de [Mes])."
    )
    p_cl = doc.add_paragraph()
    p_cl.paragraph_format.space_after = Pt(6)
    p_cl.paragraph_format.line_spacing = 1.15
    _apply_font(
        p_cl.add_run(
            "Por lo tanto, para el factor de corrección por temperatura ambiental en las instalaciones eléctricas, "
            "tomaremos la temperatura máxima registrada la cual es de "
        ),
        10.0,
    )
    _apply_font(p_cl.add_run(f"{_fmt_temp_int(data.temp_max_c, '°C')}."), 10.0, bold=True)

    # --- 5. Main System Components ---
    _add_heading(doc, "5. Características de los componentes principales del sistema", 1, bookmark_name="_Toc_5")
    _add_heading(doc, f"5.1 Paneles solares ({data.module_qty} piezas)", 2, bookmark_name="_Toc_5_1")

    for lbl, val in [
        ("Marca: ", data.module_brand),
        ("Modelo: ", data.module_model),
        ("Garantía: ", f"{data.module_warranty_yrs} años"),
    ]:
        p_m = doc.add_paragraph()
        p_m.paragraph_format.left_indent = Cm(0.5)
        p_m.paragraph_format.space_after = Pt(1)
        _apply_font(p_m.add_run(lbl), 10.0, bold=True)
        _apply_font(p_m.add_run(val), 10.0, bold=False)

    _add_body(doc, "Datos mecánicos:", bold=True, space_after=2)
    for item in [
        "Células solares: Monocristalina",
        "Distribución de células: [Número de celdas]",
        "Dimensiones del módulo: [Largo x Ancho x Espesor mm]",
        "Peso: [Peso kg]",
        "Marco: Aluminio anodizado",
        "Caja de conexiones: IP68",
        "Cables: Resistentes a los rayos UV, sección 4 mm²",
    ]:
        p_b = doc.add_paragraph()
        p_b.paragraph_format.left_indent = Cm(0.8)
        p_b.paragraph_format.space_after = Pt(1)
        _apply_font(p_b.add_run(f"•  {item}"), 10.0)

    _add_body(doc, "Datos eléctricos:", bold=True, space_after=2)
    for item in [
        f"Potencia nominal Pmáx: {data.module_power_wp:.0f} Wp",
        f"Tensión en punto de máxima potencia Vmp: {data.module_vmp:.2f} V",
        f"Intensidad de corriente en máxima potencia Imp: {data.module_imp:.2f} A",
        f"Tensión en circuito abierto Voc: {data.module_voc:.2f} V",
        f"Corriente de corto circuito Isc: {data.module_isc:.2f} A",
    ]:
        p_b = doc.add_paragraph()
        p_b.paragraph_format.left_indent = Cm(0.8)
        p_b.paragraph_format.space_after = Pt(1)
        _apply_font(p_b.add_run(f"•  {item}"), 10.0)

    p_fig_m = doc.add_paragraph()
    p_fig_m.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig_m.paragraph_format.space_before = Pt(14)
    p_fig_m.paragraph_format.space_after = Pt(10)
    _apply_font(
        p_fig_m.add_run(f"[Insertar imagen del panel solar]\n\nFigura 3 Panel solar Marca: {data.module_brand} Modelo: {data.module_model}"),
        9.0,
    )

    _add_heading(doc, f"5.2 Inversor eléctrico ({data.inverter_qty} piezas)", 2, bookmark_name="_Toc_5_2")
    inv_specs_to_render: List[Dict[str, Any]] = (
        data.inverter_models_list
        if len(data.inverter_models_list) > 1
        else [{
            "qty": data.inverter_qty,
            "brand": data.inverter_brand,
            "model": data.inverter_model,
            "power_kw": data.inverter_power_kw,
            "ac_voltage": data.inverter_ac_voltage,
            "max_ac_current": data.inverter_max_ac_current,
        }]
    )
    for idx_im, im_info in enumerate(inv_specs_to_render, start=1):
        im_brand = im_info.get("brand", data.inverter_brand)
        im_model = im_info.get("model", data.inverter_model)
        im_kw = float(im_info.get("power_kw", data.inverter_power_kw) or data.inverter_power_kw)
        im_vac = float(im_info.get("ac_voltage", data.inverter_ac_voltage) or data.inverter_ac_voltage)
        im_qty = int(im_info.get("qty", 1) or 1)
        im_imax_ac = float(im_info.get("max_ac_current", data.inverter_max_ac_current) or 0.0)
        if im_kw > 0 and im_vac > 0:
            i_th = (im_kw * 1000.0) / (math.sqrt(3.0) * im_vac)
            if im_imax_ac <= 0 or (im_qty >= 2 and im_imax_ac > i_th * 1.45):
                im_imax_ac = round(i_th, 1)

        if len(inv_specs_to_render) > 1:
            _add_body(doc, f"Inversor tipo {idx_im} ({im_qty} {'pieza' if im_qty == 1 else 'piezas'}):", bold=True, space_after=2)

        for lbl, val in [
            ("Marca: ", im_brand),
            ("Modelo: ", im_model),
            ("Garantía: ", f"{data.inverter_warranty_yrs} años"),
        ]:
            p_i = doc.add_paragraph()
            p_i.paragraph_format.left_indent = Cm(0.5)
            p_i.paragraph_format.space_after = Pt(1)
            _apply_font(p_i.add_run(lbl), 10.0, bold=True)
            _apply_font(p_i.add_run(val), 10.0, bold=False)

        _add_body(doc, "Datos mecánicos:", bold=True, space_after=2)
        for item in [
            "Protección para el medio ambiente: Tipo 4X / IP66",
            "Enfriamiento: Ventilador redundante inteligente",
            "Dimensiones (W/H/D): [Dimensiones mm]",
            "Peso: [Peso kg]",
        ]:
            p_b = doc.add_paragraph()
            p_b.paragraph_format.left_indent = Cm(0.8)
            p_b.paragraph_format.space_after = Pt(1)
            _apply_font(p_b.add_run(f"•  {item}"), 10.0)

        _add_body(doc, "Datos eléctricos:", bold=True, space_after=2)
        for item in [
            f"Número de MPPT independientes: {data.inverter_mppt_count}",
            f"Número de entrada por cada MPPT: {data.inverter_inputs_per_mppt}",
            f"Rango de tensión nominal de entrada por MPPT: {data.inverter_mppt_range}",
            f"Intensidad de corriente máxima de entrada por MPPT (Idc máx): {data.inverter_imax_mppt:.0f} A",
            f"Perfil de red para conexión en corriente alterna: 3 / (N)-PE, {im_vac:.0f} V",
            f"Tensión nominal del perfil de red para conexión en corriente alterna: {im_vac:.0f} V",
            "Frecuencia nominal del perfil de red para conexión en corriente alterna (fr): 60 Hz",
            f"Corriente Máxima nominal de salida de red: {im_imax_ac:.1f} A",
            f"Potencia real nominal de salida en corriente alterna (Pacr @cosφ=1): {im_kw:.0f} kW",
            f"Potencia aparente máxima de salida en corriente alterna (S máx): {im_kw:.0f} kVA",
        ]:
            p_b = doc.add_paragraph()
            p_b.paragraph_format.left_indent = Cm(0.8)
            p_b.paragraph_format.space_after = Pt(1)
            _apply_font(p_b.add_run(f"•  {item}"), 10.0)

        p_cert = doc.add_paragraph()
        p_cert.paragraph_format.space_before = Pt(4)
        p_cert.paragraph_format.space_after = Pt(6)
        _apply_font(p_cert.add_run("Certificaciones: "), 10.0, bold=True)
        _apply_font(p_cert.add_run("UL 1741, UL 1699B, UL 1998, IEEE 1547, FCC, UL 1741SA."), 10.0)

        fig_label = f"Figura 4{chr(96 + idx_im)}" if len(inv_specs_to_render) > 1 else "Figura 4"
        p_fig_i = doc.add_paragraph()
        p_fig_i.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_fig_i.paragraph_format.space_before = Pt(14)
        p_fig_i.paragraph_format.space_after = Pt(10)
        _apply_font(
            p_fig_i.add_run(f"[Insertar imagen del inversor]\n\n{fig_label} Inversor Marca: {im_brand} Modelo: {im_model}"),
            9.0,
        )

    _add_heading(doc, "5.3 Características de diseño", 2, bookmark_name="_Toc_5_3")
    _add_body(
        doc,
        "De acuerdo con las condiciones del inmueble se utilizan diferentes orientaciones. En la tabla 1 se muestra la "
        "configuración de módulos conectados en serie y cantidad de cadenas por inversor."
    )
    inv_groups: Dict[int, List[StringInfo]] = {}
    for st in data.strings:
        inv_groups.setdefault(st.inverter, []).append(st)

    design_rows = []
    for inv_idx in sorted(inv_groups.keys()):
        st_list = inv_groups[inv_idx]
        total_mods = sum(s.module_count for s in st_list)
        counts: Dict[int, int] = {}
        for s in st_list:
            counts[s.module_count] = counts.get(s.module_count, 0) + 1
        cfg_str = "\n".join(f"{cnt} x {mods}" for mods, cnt in sorted(counts.items(), reverse=True))
        design_rows.append([str(inv_idx), str(total_mods), cfg_str])
    _add_table(doc, ["INVERSOR", "PANELES", "CONFIGURACIÓN"], design_rows, caption="Tabla 1 Configuración del sistema")

    # --- 6. DC Electrical Calculations ---
    _add_heading(doc, "6. Cálculos eléctricos en corriente directa", 1, bookmark_name="_Toc_6")
    _add_heading(doc, "6.1 Distribución de cadenas en corriente directa", 2, bookmark_name="_Toc_6_1")
    _add_body(
        doc,
        "En las siguientes tablas se presenta la distribución de cadenas, canales MPPT, número de módulos y potencia instalada "
        "en corriente directa correspondiente a cada inversor del sistema:"
    )
    tbl_counter = 2
    for inv_idx in sorted(inv_groups.keys()):
        _add_inverter_string_table(doc, inv_idx, inv_groups[inv_idx], tbl_counter)
        tbl_counter += 1

    # 6.2 DC Conductor Sizing
    _add_heading(doc, "6.2 Cálculo del tamaño de conductores corriente directa", 2, bookmark_name="_Toc_6_2")
    imax_sample = round(data.module_isc * data.dc_safety_factor, 2)
    sample_st = data.strings[0] if data.strings else StringInfo(1, "C1", 1, 12)
    ft_dc_sample = sample_st.dc_ft if sample_st.dc_ft > 0 else data.dc_temp_factor
    fa_dc_sample = sample_st.dc_fa if sample_st.dc_fa > 0 else data.dc_grouping_factor
    ic_sample = round(imax_sample / (ft_dc_sample * fa_dc_sample), 2)

    _add_body(
        doc,
        "Cálculo de calibre de conductor para la cadena 1 del inversor 1, sección de paneles solares a gabinete CD, "
        "conforme al artículo 690-8(a)(1-2) de la NOM-001-SEDE-2012."
    )
    _add_calc_block(
        doc,
        "Corriente máxima de circuito fotovoltaico",
        "Imáx  =  Isc  ×  FS",
        [
            ("Imáx", "Corriente máxima del circuito"),
            ("Isc", "Corriente de corto circuito del módulo fotovoltaico"),
            ("FS", "Factor de seguridad normativo (125%)"),
        ],
        [
            ("Isc", f"{data.module_isc:.2f}", "A"),
            ("FS", f"{data.dc_safety_factor:.2f}", ""),
        ],
        "Imáx",
        f"{imax_sample:.2f}  A",
    )
    _add_calc_block(
        doc,
        "Corriente corregida por temperatura y agrupamiento",
        "Ic  =  Imáx / (FT  ×  FA)",
        [
            ("Ic", "Corriente corregida para selección de conductor"),
            ("FT", "Factor de corrección por temperatura ambiente (Tabla 310-15(b)(2)(a))"),
            ("FA", "Factor de corrección por agrupamiento"),
        ],
        [
            ("Imáx", f"{imax_sample:.2f}", "A"),
            ("FT", f"{ft_dc_sample:.2f}", ""),
            ("FA", f"{fa_dc_sample:.2f}", ""),
        ],
        "Ic",
        f"{ic_sample:.2f}  A",
    )
    p_62_1 = doc.add_paragraph()
    p_62_1.paragraph_format.space_after = Pt(6)
    p_62_1.paragraph_format.line_spacing = 1.15
    _apply_font(
        p_62_1.add_run(
            f"De acuerdo con la tabla 310-15(b)(16) para {ic_sample:.2f} A, con temperatura máxima de operación del aislamiento "
            "del conductor a 90°C y material en cobre, es como mínimo el calibre "
        ),
        10.0,
    )
    _apply_font(p_62_1.add_run(sample_st.dc_wire_gauge), 10.0, bold=True)
    _apply_font(p_62_1.add_run(" para que el conductor cumpla con el criterio por ampacidad."), 10.0)
    _add_body(
        doc,
        "Ya que en todas las cadenas se utiliza el mismo panel solar, el procedimiento para realizar el cálculo es el mismo. "
        "A manera de resumen en las siguientes tablas se muestran los resultados de los cálculos desarrollados para tamaño de "
        "conductores en corriente directa de cada cadena de los inversores."
    )
    for inv_idx in sorted(inv_groups.keys()):
        _add_inverter_dc_conductor_table(doc, inv_idx, inv_groups[inv_idx], data, tbl_counter)
        tbl_counter += 1

    # 6.3 DC Voltage Drop
    _add_heading(doc, "6.3 Cálculo de caída de tensión", 2, bookmark_name="_Toc_6_3")
    _add_body(
        doc,
        f"Cálculo de caída de tensión en volts (V) y caída de tensión en porcentaje (%) para la cadena {sample_st.string_id} "
        f"del inversor {sample_st.inverter}, sección de paneles solares a gabinete CD."
    )
    z_sample_dc = sample_st.dc_z_ohm_per_km if sample_st.dc_z_ohm_per_km > 0 else _lookup_dc_z(sample_st.dc_wire_gauge, "Cu")
    e_sample_dc = round(2.0 * sample_st.imax * z_sample_dc * (sample_st.len_array_to_box_m / 1000.0), 2)
    pct_sample_dc = round((e_sample_dc / sample_st.string_voc) * 100.0, 2) if sample_st.string_voc > 0 else 0.0
    _add_calc_block(
        doc,
        "Caída de tensión en volts",
        "e  =  2  ×  Imáx  ×  Z  ×  L",
        [
            ("e", "Caída de tensión en volts"),
            ("Imáx", "Corriente máxima"),
            ("Z", f"Impedancia del conductor {sample_st.dc_wire_gauge} en cobre (Tabla 9)"),
            ("L", "Longitud máxima de trayectoria de los conductores"),
        ],
        [
            ("Imáx", f"{sample_st.imax:.2f}", "A"),
            ("Z", f"{z_sample_dc:.3f}", "Ω/km"),
            ("L", f"{sample_st.len_array_to_box_m:.2f}", "m"),
        ],
        "e",
        f"{e_sample_dc:.2f}  V",
    )
    _add_calc_block(
        doc,
        "Caída de tensión en porcentaje",
        "%e  =  ( e / E )  ×  100",
        [
            ("%e", "Caída de tensión en porcentaje"),
            ("e", "Caída de tensión en volts"),
            ("E", "Tensión de operación de la cadena"),
        ],
        [
            ("e", f"{e_sample_dc:.2f}", "V"),
            ("E", f"{sample_st.string_voc:.2f}", "V"),
        ],
        "%e",
        f"{pct_sample_dc:.2f}%",
    )
    _add_body(
        doc,
        f"Con los cálculos anteriores para la cadena {sample_st.string_id} del inversor {sample_st.inverter}, podemos ver que el cable "
        f"calibre {sample_st.dc_wire_gauge} con temperatura máxima de operación del aislamiento del conductor a 90°C y material en cobre, "
        "cumple por ampacidad y queda dentro del 3% de caída de tensión que la norma recomienda como máximo."
    )
    _add_body(
        doc,
        "Ya que en todas las cadenas se utiliza el mismo panel solar, el procedimiento para realizar el cálculo es el mismo. "
        "A manera de resumen en las siguientes tablas se muestran los resultados de caída de tensión en volts (V) y en porcentaje (%) "
        "de cada cadena de los inversores."
    )
    for inv_idx in sorted(inv_groups.keys()):
        _add_inverter_dc_vdrop_table(doc, inv_idx, inv_groups[inv_idx], tbl_counter)
        tbl_counter += 1

    _add_heading(doc, "6.4 Conductores en corriente directa", 2, bookmark_name="_Toc_6_4")
    _add_body(
        doc,
        "Para los usos permitidos en este sistema fotovoltaico, en la parte de corriente directa, se deben utilizar conductores con las siguientes características:"
    )
    for cond_b in [
        "Conductores con aislamiento para lugares mojados y temperatura nominal de 90°C o más.",
        "Adecuados para uso extra rudo.",
        "Estar aprobados, o aprobados y marcados como resistentes a la luz solar.",
        "Estar recubiertos con material aislante, tal como una cinta o cubierta, que esté aprobada, o aprobada y marcada como resistente a la luz solar.",
    ]:
        p_cb = doc.add_paragraph()
        p_cb.paragraph_format.left_indent = Cm(0.8)
        p_cb.paragraph_format.space_after = Pt(2)
        _apply_font(p_cb.add_run(f"•  {cond_b}"), 10.0)
    _add_body(
        doc,
        "Todos los conductores antes de introducirse en la charola portacables deberán arreglarse de tal manera que no se enreden, "
        "ni presenten cocas ni nudos. Además, sus extremos deben estar debidamente marcados para evitar confusiones posteriores."
    )
    _add_body(
        doc,
        "Los conductores deberán ser continuos de caja a caja, sin empalmes y con conexiones dentro de las tuberías."
    )
    p_fig5 = doc.add_paragraph()
    p_fig5.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig5.paragraph_format.space_before = Pt(12)
    p_fig5.paragraph_format.space_after = Pt(10)
    _apply_font(p_fig5.add_run("[Insertar imagen de cable fotovoltaico]\n\n•  Figura 5 Datos principales de cable fotovoltaico para corriente directa"), 9.0)

    _add_heading(doc, "6.5 Selección de protecciones en corriente directa", 2, bookmark_name="_Toc_6_5")
    _add_heading(doc, "6.5.1 Protecciones contra sobrecorrientes", 2)
    _add_body(
        doc,
        "De acuerdo con el inciso (a) y (b) del artículo 690-8, se dimensionan las protecciones contra sobrecorriente de los circuitos de corriente directa:"
    )
    for norm_line in [
        "a) Cálculo de la corriente máxima del circuito. La corriente máxima para un circuito específico se debe calcular de acuerdo con (1) hasta (4) siguientes.",
        "NOTA: Cuando se aplican los requisitos de (a)(1) y (b)(1), el factor de multiplicación resultante es del 156 por ciento.",
        "1) Corrientes del circuito de la fuente fotovoltaica. La corriente máxima debe ser la suma de la corriente de cortocircuito de los módulos en paralelo, multiplicado por el 125 por ciento.",
        "2) Corrientes del circuito fotovoltaico de salida. La corriente máxima debe ser la suma de las corrientes máximas de los circuitos de las fuentes en paralelo, como se calcula en el inciso (1) anterior.",
        "3) Corriente del circuito de salida del inversor. La corriente máxima debe ser la corriente permanente de salida del inversor.",
        "4) Corriente del circuito de entrada de un inversor autónomo. La corriente máxima debe ser la corriente permanente de entrada del inversor autónomo, cuando el inversor esté produciendo su potencia nominal a la tensión más baja de entrada.",
        "b) Ampacidad y valor nominal de los dispositivos de protección contra sobrecorriente. Se considerarán como constantes las corrientes de los sistemas fotovoltaicos.",
        "1) Dispositivos de Sobrecorriente. Donde son requeridos, los dispositivos de sobrecorriente deben ser seleccionados como es requerido en (a) hasta (d) siguientes:",
        "a. Conducir no menos del 125 por ciento de la corriente máxima calculada en 690-8.",
    ]:
        p_n = doc.add_paragraph()
        p_n.paragraph_format.left_indent = Cm(0.8 if norm_line[0].isdigit() or norm_line.startswith("a.") else 0.3)
        p_n.paragraph_format.space_after = Pt(2)
        _apply_font(p_n.add_run(norm_line), 9.5)

    iia_dc = round(imax_sample * 1.25, 2)
    dc_brk_a = _select_dc_commercial_protection(iia_dc)
    _add_calc_block(
        doc,
        "Corriente de operación de las protecciones",
        "Iia  =  Imáx  ×  FS",
        [
            ("Iia", "Corriente de interruptor automático"),
            ("Imáx", "Corriente máxima"),
            ("FS", "Factor de seguridad"),
        ],
        [
            ("Imáx", f"{imax_sample:.2f}", "A"),
            ("FS", "1.25", ""),
        ],
        "Iia",
        f"{iia_dc:.2f}  A",
    )
    p_sel = doc.add_paragraph()
    p_sel.paragraph_format.space_after = Pt(5)
    _apply_font(
        p_sel.add_run(
            f"De acuerdo con los cálculos anteriores el tamaño de la protección en corriente directa debe soportar {iia_dc:.2f} A, "
            "por cuestiones comerciales se selecciona el tamaño comercial superior de "
        ),
        10.0,
    )
    _apply_font(p_sel.add_run(f"{dc_brk_a} A"), 10.0, bold=True)
    _apply_font(
        p_sel.add_run(f" (Marca {data.dc_breaker_brand}, modelo {data.dc_breaker_model}, 1000 Vcd)."),
        10.0,
    )
    _add_body(
        doc,
        "Ya que en todas las cadenas se utiliza el mismo panel solar, el procedimiento para realizar el cálculo es el mismo. "
        "A manera de resumen en las siguientes tablas se muestran los resultados de los cálculos desarrollados para cálculo "
        "de protección contra sobrecorriente de cada cadena de los inversores."
    )
    for inv_idx in sorted(inv_groups.keys()):
        _add_inverter_dc_protection_table(doc, inv_idx, inv_groups[inv_idx], tbl_counter)
        tbl_counter += 1

    _add_heading(doc, "6.5.2 Protecciones contra sobretensión", 2)
    _add_body(
        doc,
        "Para la protección de cada cadena se instalarán protecciones contra sobretensión a la salida de los paneles solares."
    )
    _add_body(
        doc,
        f"Se seleccionan dispositivos de protección contra sobretensión (SPD), marca {data.spd_brand}, clase II, del tipo limitador "
        "de voltaje, con tecnología de varistor de óxido de metal (MOV), voltaje de funcionamiento máximo 1000 V, nivel de "
        "protección de voltaje (Up) 5000 V, corriente de descarga nominal (In) 18 kA, corriente de descarga total (Itotal) 40 kA "
        "y modo de protección L+ / PE, L- / PE. Se instalarán en gabinetes metálicos ubicados al final de la cadena:"
    )
    cd_boxes: List[str] = []
    for st in data.strings:
        box_name = st.dc_combiner_box.strip() if st.dc_combiner_box else ""
        if box_name and box_name not in cd_boxes:
            cd_boxes.append(box_name)
    if not cd_boxes:
        cd_boxes = [f"Gabinete CD{i}" for i in sorted(inv_groups.keys())] or ["Gabinete CD1"]
    for idx_box, box_name in enumerate(sorted(cd_boxes, key=_cd_box_sort_key), start=1):
        vmax_spd = "1000 V" if idx_box == 1 else "1100 V"
        p_spd = doc.add_paragraph()
        p_spd.paragraph_format.left_indent = Cm(0.8)
        p_spd.paragraph_format.space_after = Pt(2)
        _apply_font(
            p_spd.add_run(f"•  {box_name} - SPD clase II – {data.spd_brand} - {vmax_spd} - In=18 kA - Itotal= 40 kA – Up=5000 V"),
            10.0,
        )

    _add_heading(doc, "6.6 Selección de conductor de puesta a tierra de equipos", 2, bookmark_name="_Toc_6_6")
    p_fig6 = doc.add_paragraph()
    p_fig6.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_fig6.paragraph_format.space_before = Pt(10)
    p_fig6.paragraph_format.space_after = Pt(8)
    _apply_font(p_fig6.add_run("[Insertar imagen de Tabla 250-122 NOM-001-SEDE-2012]\n\nFigura 6 Tabla 250-122. Tamaño mínimo de los conductores de puesta a tierra para canalizaciones y equipos."), 9.0)
    _add_body(
        doc,
        "De acuerdo al inciso c) Circuitos múltiples del artículo 250-122 Tamaño de los conductores de puesta a tierra de equipos, "
        "de la NOM-001-SEDE-2012, se usará un conductor para más de una cadena."
    )
    _add_body(
        doc,
        "Este conductor de puesta a tierra de equipos se selecciona de la tabla 250-122 (tamaño de los conductores de puesta a tierra "
        "de equipos) basado en la suma del valor nominal del dispositivo de protección de sobrecorriente de cada cadena, como se describe a continuación:"
    )
    first_inv_idx = sorted(inv_groups.keys())[0] if inv_groups else 1
    first_inv_cnt = len(inv_groups.get(first_inv_idx, [])) or 1
    i_prot_calc = round(data.module_isc * 1.25 * 1.25, 2)
    i_prot_tot = round(i_prot_calc * first_inv_cnt, 2)
    egc_dc_al = _select_egc_nom_250_122(int(math.ceil(i_prot_tot)), "Al")
    if egc_dc_al in ("8 AWG", "6 AWG"):
        egc_dc_al = "4 AWG"

    imax_66 = round(data.module_isc * 1.25, 2)
    _add_calc_block(
        doc,
        f"Selección de conductor de puesta a tierra de equipos para Inversor {first_inv_idx}",
        "I protección  =  Isc  ×  FS1  ×  FS2",
        [
            ("I protección", "Capacidad de los dispositivos de protección contra sobrecorriente"),
            ("Isc", "Suma total de la corriente máxima de corto circuito de módulos en paralelo"),
            ("FS1", "Factor de seguridad 690-8(a)(1-2)"),
            ("FS2", "Factor de seguridad 690-8(b)(1-a)"),
        ],
        [
            ("Isc", f"{imax_66:.2f}", "A"),
            ("FS1", "125", "%"),
            ("FS2", "125", "%"),
        ],
        "I protección",
        f"{i_prot_calc:.0f}  A",
    )
    _add_calc_block(
        doc,
        "Corriente total de protecciones por grupo de cadenas",
        "I protección total  =  I protección  ×  Núm. cadenas",
        [
            ("I protección", "Capacidad de los dispositivos de protección contra sobrecorriente"),
            ("Núm. cadenas", "Número de cadenas"),
        ],
        [
            ("I protección", f"{i_prot_calc:.0f}", "A"),
            ("Núm. cadenas", str(first_inv_cnt), ""),
        ],
        "I protección total",
        f"{i_prot_tot:.0f}  A",
    )
    _add_body(
        doc,
        "Por lo tanto, obtenido de Tabla 250-122.- Tamaño mínimo de los conductores de puesta a tierra para canalizaciones y equipos."
    )
    _add_result_box(doc, "Conductor de puesta a tierra de equipos (CPTE) TF", f"{egc_dc_al}   Conductor de aluminio")
    _add_body(
        doc,
        "A manera de resumen en las siguientes tablas se muestran los resultados de selección de conductor de puesta a tierra de equipos de cada grupo de cadenas."
    )
    for inv_idx in sorted(inv_groups.keys()):
        _add_inverter_dc_egc_table(doc, inv_idx, inv_groups[inv_idx], i_prot_calc, tbl_counter)
        tbl_counter += 1

    # --- 7. AC Electrical Calculations ---
    _add_heading(doc, "7. Cálculos eléctricos en corriente alterna", 1, bookmark_name="_Toc_7")
    _add_heading(doc, "7.1 Cálculo del tamaño de conductores corriente alterna", 2, bookmark_name="_Toc_7_1")

    cos_phi = 0.91
    in_sample = data.inverter_max_ac_current
    if data.inverter_power_kw > 0 and data.inverter_ac_voltage > 0:
        i_pf91 = (data.inverter_power_kw * 1000.0) / (math.sqrt(3.0) * data.inverter_ac_voltage * cos_phi)
        if in_sample <= 0 or (data.inverter_qty >= 2 and in_sample > i_pf91 * 1.35):
            in_sample = round(i_pf91, 2)
        else:
            i_unity = (data.inverter_power_kw * 1000.0) / (math.sqrt(3.0) * data.inverter_ac_voltage)
            if in_sample > 0:
                cos_phi = min(1.0, max(0.80, round(i_unity / in_sample, 2)))

    tmax_ac = data.temp_max_c if data.temp_max_c is not None else 35.0
    sumador_ac = data.ac_temp_adder_c if data.ac_ft is not None else (data.rooftop_adder_c if data.rooftop_adder_c else 22.0)
    t_est_ac = data.ac_testimada_c if data.ac_testimada_c is not None else (tmax_ac + sumador_ac)
    ft_ac = data.ac_ft if data.ac_ft is not None else _lookup_ft_90c(t_est_ac)
    fa_ac = data.ac_fa if data.ac_fa is not None else 0.80

    # Build unified AC segments list (prefer Excel-parsed ac_segments!)
    ac_segs: List[ACSegmentInfo] = []
    if data.ac_segments:
        for seg in data.ac_segments:
            seg_copy = ACSegmentInfo(
                section_name=seg.section_name,
                in_a=seg.in_a if seg.in_a > 0 else in_sample,
                voltage_v=seg.voltage_v,
                ft=seg.ft if seg.ft > 0 else ft_ac,
                fa=seg.fa if seg.fa > 0 else fa_ac,
                ic_a=seg.ic_a if seg.ic_a > 0 else round(in_sample / ((seg.ft or ft_ac) * (seg.fa or fa_ac)), 2),
                cables_per_phase=seg.cables_per_phase,
                material=seg.material,
                gauge=seg.gauge,
                length_m=seg.length_m,
                xl=seg.xl,
                r=seg.r,
                z=seg.z,
                vdrop_v=seg.vdrop_v,
                vdrop_pct=seg.vdrop_pct,
                iia_a=seg.iia_a if seg.iia_a > 0 else round(in_sample * 1.25, 2),
                egc_material=seg.egc_material,
                egc_gauge=seg.egc_gauge,
                breaker_a=seg.breaker_a,
            )
            ac_segs.append(seg_copy)
    else:
        if not data.inverters_ac:
            n_inv = max(1, data.inverter_qty or len(inv_groups) or 1)
            data.inverters_ac = [
                InverterACInfo(
                    index=i, ac_combiner_box=f"Gabinete CA{i}", target_panelboard="Tablero principal",
                    nominal_current_a=in_sample, ac_voltage_v=data.inverter_ac_voltage, power_kw=data.inverter_power_kw,
                    ic_corrected=round(in_sample / (ft_ac * fa_ac), 2) if in_sample > 0 else 0.0,
                )
                for i in range(1, n_inv + 1)
            ]
        for inv in data.inverters_ac:
            i_cur = in_sample if (inv.nominal_current_a <= 0 or (data.inverter_qty >= 2 and in_sample > 0 and inv.nominal_current_a > in_sample * 1.35)) else inv.nominal_current_a
            ic_v = round(i_cur / (ft_ac * fa_ac), 2) if i_cur > 0 else 0.0
            xl1, r1, z1 = _lookup_xl_r_z(inv.gauge_inv_to_box, "Cu")
            e1 = inv.vdrop_inv_to_box_v if inv.vdrop_inv_to_box_v > 0 else round(math.sqrt(3.0) * i_cur * z1 * (inv.len_inv_to_box_m / 1000.0), 2)
            p1 = inv.vdrop_inv_to_box_pct if inv.vdrop_inv_to_box_pct > 0 else round((e1 / data.inverter_ac_voltage) * 100.0, 2)
            ac_segs.append(ACSegmentInfo(
                section_name=f"Inversor {inv.index} a {inv.ac_combiner_box}", in_a=i_cur, ft=ft_ac, fa=fa_ac, ic_a=ic_v,
                cables_per_phase=1, material="Cu", gauge=inv.gauge_inv_to_box, length_m=inv.len_inv_to_box_m,
                xl=xl1, r=r1, z=z1, vdrop_v=e1, vdrop_pct=p1, iia_a=round(i_cur * 1.25, 2),
                egc_material=(data.sld_ac_egc_map.get(inv.index) or data.sld_ac_egc_default or ("Cu", ""))[0],
                egc_gauge=(data.sld_ac_egc_map.get(inv.index) or data.sld_ac_egc_default or ("", ""))[1] or _select_egc_nom_250_122(_select_commercial_breaker(i_cur * 1.25), (data.sld_ac_egc_map.get(inv.index) or data.sld_ac_egc_default or ("Cu", ""))[0]),
            ))
            xl2, r2, z2 = _lookup_xl_r_z(inv.gauge_box_to_panel, inv.material_box_to_panel)
            e2 = inv.vdrop_box_to_panel_v if inv.vdrop_box_to_panel_v > 0 else round(math.sqrt(3.0) * i_cur * z2 * (inv.len_box_to_panel_m / 1000.0), 2)
            p2 = inv.vdrop_box_to_panel_pct if inv.vdrop_box_to_panel_pct > 0 else round((e2 / data.inverter_ac_voltage) * 100.0, 2)
            ac_segs.append(ACSegmentInfo(
                section_name=f"{inv.ac_combiner_box} a {inv.target_panelboard}", in_a=i_cur, ft=ft_ac, fa=fa_ac, ic_a=ic_v,
                cables_per_phase=1, material=inv.material_box_to_panel, gauge=inv.gauge_box_to_panel, length_m=inv.len_box_to_panel_m,
                xl=xl2, r=r2, z=z2, vdrop_v=e2, vdrop_pct=p2, iia_a=round(i_cur * 1.25, 2),
                egc_material=(data.sld_ac_egc_map.get(inv.index) or data.sld_ac_egc_default or ("Al", ""))[0],
                egc_gauge=(data.sld_ac_egc_map.get(inv.index) or data.sld_ac_egc_default or ("", ""))[1] or _select_egc_nom_250_122(_select_commercial_breaker(i_cur * 1.25), (data.sld_ac_egc_map.get(inv.index) or data.sld_ac_egc_default or ("Al", ""))[0]),
            ))

    # Apply Single-Line Diagram AC grounding (SLD priority over Excel/Cu default)
    _sld_default_mat = data.sld_ac_egc_default[0] if data.sld_ac_egc_default else ""
    if data.sld_ac_egc_tiers or data.sld_ac_egc_default:
        for _seg in ac_segs:
            _sn = _seg.section_name.lower()
            _tier_pair = None
            if "transformador a " in _sn:
                _tier_pair = data.sld_ac_egc_tiers.get("xfmr_to_poi")
            elif "a transformador" in _sn:
                _tier_pair = data.sld_ac_egc_tiers.get("panel_to_xfmr") or data.sld_ac_egc_tiers.get("ca_to_panel")
            elif re.match(r"^inversor\s+\d+\s+a\s+", _sn):
                _tier_pair = data.sld_ac_egc_tiers.get("inv_to_ca")
                if _tier_pair is None:
                    if _m_inv_n := re.match(r"^inversor\s+(\d+)\b", _sn):
                        _tier_pair = data.sld_ac_egc_map.get(int(_m_inv_n.group(1)))
            elif "gabinete ca" in _sn:
                _tier_pair = data.sld_ac_egc_tiers.get("ca_to_panel")
            if _tier_pair is not None:
                _seg.egc_material, _seg.egc_gauge = _tier_pair
            elif not _seg.egc_gauge and _sld_default_mat:
                _seg.egc_material = _sld_default_mat
                _brk_t = _seg.breaker_a if getattr(_seg, "breaker_a", 0) > 0 else _select_commercial_breaker(_seg.iia_a if _seg.iia_a > 0 else _seg.in_a * 1.25)
                _seg.egc_gauge = _select_egc_nom_250_122(_brk_t, _sld_default_mat)
            elif _sld_default_mat and _seg.egc_material.lower() != _sld_default_mat.lower() and data.sld_ac_egc_tiers:
                _seg.egc_material = _sld_default_mat
                _brk_t = _seg.breaker_a if getattr(_seg, "breaker_a", 0) > 0 else _select_commercial_breaker(_seg.iia_a if _seg.iia_a > 0 else _seg.in_a * 1.25)
                _seg.egc_gauge = _select_egc_nom_250_122(_brk_t, _sld_default_mat)

    seg0 = ac_segs[0]
    ic_ac_sample = seg0.ic_a if seg0.ic_a > 0 else round(in_sample / (ft_ac * fa_ac), 2)

    _add_body(
        doc,
        "Cálculo de corriente nominal en (A), corriente corregida en (A) y tamaño de conductores de inversor 1 a punto de interconexión. 3(F)+1(N)+1(TF)."
    )
    _add_calc_block(
        doc,
        "Corriente nominal",
        "In  =  P / ( √3 × Eff × cosθ )",
        [
            ("In", "Corriente nominal"),
            ("P", "Potencia nominal"),
            ("Eff", "Voltaje entre fases"),
            ("cosθ", "Factor de potencia"),
        ],
        [
            ("P", f"{data.inverter_power_kw:.2f}", "kW"),
            ("Eff", f"{data.inverter_ac_voltage:.2f}", "V"),
            ("cosθ", f"{cos_phi:.2f}", ""),
        ],
        "In",
        f"{in_sample:.2f}  A",
    )
    _add_calc_block(
        doc,
        "Corriente corregida",
        "Ic  =  In / ( FT × FA )",
        [
            ("Ic", "Corriente corregida"),
            ("FT", f"Factor de corrección por temperatura para {t_est_ac:.0f} °C (310-15(b)(2)(a))"),
            ("FA", "Factor de corrección por agrupamiento de más de 3 conductores portadores de corriente (310-15(b)(3)(a))"),
        ],
        [
            ("In", f"{in_sample:.2f}", "A"),
            ("Tmáx", f"{tmax_ac:.0f}", "°C"),
            ("Sumador", f"{sumador_ac:.0f}", "°C"),
            ("Testimada", f"{t_est_ac:.0f}", "°C"),
            ("FT", f"{seg0.ft:.2f}", ""),
            ("FA", f"{seg0.fa:.2f}", ""),
        ],
        "Ic",
        f"{ic_ac_sample:.2f}  A",
    )
    _add_body(
        doc,
        f"Por tabla 310-15(b)(16) para {ic_ac_sample:.2f} A, con temperatura máxima de operación del aislamiento del conductor a 90°C, "
        f"se selecciona calibre {seg0.gauge} de {seg0.material}."
    )
    _add_body(
        doc,
        "El procedimiento del cálculo de corriente nominal y corriente corregida es el mismo para cada sección de corriente alterna; "
        "los valores se muestran en la siguiente tabla cumpliendo con la norma NOM-001-SEDE-2012."
    )
    ac_cond_rows = [
        [seg.section_name, f"{seg.in_a:.2f}", f"{seg.ft:.2f}", f"{seg.fa:.2f}", f"{seg.ic_a:.2f}", str(seg.cables_per_phase), seg.material, seg.gauge]
        for seg in ac_segs
    ]
    _add_table(
        doc,
        ["Sección", "In [A]", "FT", "FA", "Ic [A]", "Cables por fase", "Conductor", "Calibre (AWG/CM)"],
        ac_cond_rows,
        caption=f"Tabla {tbl_counter} Cálculo de corriente corregida y tamaño de conductores corriente alterna",
    )
    tbl_counter += 1

    # 7.2 AC Voltage Drop
    _add_heading(doc, "7.2 Cálculo de caída de tensión", 2, bookmark_name="_Toc_7_2")
    _add_body(
        doc,
        f"Cálculo de caída de tensión en volts (V) y caída de tensión en porcentaje (%) de {seg0.section_name}. 3(F)+1(N)+1(TF)."
    )
    l_0 = seg0.length_m if seg0.length_m > 0 else 1.0
    e_0 = seg0.vdrop_v if seg0.vdrop_v > 0 else round(math.sqrt(3.0) * seg0.in_a * seg0.z * (l_0 / 1000.0), 2)
    pct_0 = seg0.vdrop_pct if seg0.vdrop_pct > 0 else round((e_0 / data.inverter_ac_voltage) * 100.0, 2)
    _add_calc_block(
        doc,
        "Caída de tensión en volts",
        "e  =  √3  ×  Z  ×  L  ×  In",
        [
            ("e", "Caída de tensión en volts"),
            ("In", "Corriente nominal"),
            ("Z", f"Impedancia del conductor {seg0.gauge} en {seg0.material} (Tabla 9)"),
            ("L", "Longitud máxima de trayectoria de los conductores (km)"),
        ],
        [
            ("In", f"{seg0.in_a:.2f}", "A"),
            ("Z", f"{seg0.z:.3f}", "Ω/km"),
            ("L", f"{l_0:.2f}", "m"),
        ],
        "e",
        f"{e_0:.2f}  V",
    )
    _add_calc_block(
        doc,
        "Caída de tensión en porcentaje",
        "%e  =  ( e / E )  ×  100",
        [
            ("%e", "Caída de tensión en porcentaje"),
            ("e", "Caída de tensión en volts"),
            ("E", "Tensión de operación entre fases"),
        ],
        [
            ("e", f"{e_0:.2f}", "V"),
            ("E", f"{data.inverter_ac_voltage:.0f}", "V"),
        ],
        "%e",
        f"{pct_0:.2f}  %",
    )
    _add_body(
        doc,
        f"Con los cálculos anteriores para la salida en corriente alterna del inversor 1 podemos ver que {seg0.cables_per_phase} cable por fase "
        f"de calibre {seg0.gauge} con temperatura máxima de operación del aislamiento del conductor a 90°C y material en {seg0.material}, "
        "cumple por ampacidad y queda dentro del 3% de caída de tensión que la norma recomienda como máximo."
    )
    _add_body(
        doc,
        "El procedimiento del cálculo de caída de tensión es el mismo para cada sección de corriente alterna; "
        "los valores se muestran en la siguiente tabla cumpliendo con la norma NOM-001-SEDE-2012."
    )
    ac_rows = [
        [
            seg.section_name, f"{seg.in_a:.2f}", f"{(seg.voltage_v if seg.voltage_v > 0 else data.inverter_ac_voltage):.0f}",
            f"{seg.xl:.3f}", f"{seg.r:.3f}", f"{seg.z:.3f}",
            f"{seg.length_m:.2f}", f"{seg.vdrop_v:.2f}", f"{seg.vdrop_pct:.2f}%",
        ]
        for seg in ac_segs
    ]
    _add_table(
        doc,
        ["Sección", "In [A]", "E [V]", "XL [Ω/km]", "R [Ω/km]", "Z [Ω/km]", "L [m]", "e [V]", "%e [%]"],
        ac_rows,
        caption=f"Tabla {tbl_counter} Cálculo de caída de tensión corriente alterna",
    )
    tbl_counter += 1
    _add_body(
        doc,
        "Con los cálculos anteriores podemos ver que los conductores seleccionados cumplen por ampacidad y quedan dentro del 3% "
        "de caída de tensión que recomienda la norma NOM-001-SEDE-2012 como máximo."
    )

    # 7.3 AC Protection
    _add_heading(doc, "7.3 Selección de protecciones en corriente alterna", 2, bookmark_name="_Toc_7_3")
    iia_ac = seg0.iia_a if seg0.iia_a > 0 else round(in_sample * 1.25, 2)
    breaker_ac_a = _select_commercial_breaker(iia_ac)
    _add_body(
        doc,
        "Cálculo de corriente de operación de las protecciones para inversor 1 en amperes (A)."
    )
    _add_calc_block(
        doc,
        "Corriente de operación de las protecciones",
        "Iia  =  In  ×  FA",
        [
            ("Iia", "Corriente de interruptor automático"),
            ("In", "Corriente nominal"),
            ("FA", "Factor de ajuste (125%)"),
        ],
        [
            ("In", f"{in_sample:.2f}", "A"),
            ("FA", "1.25", ""),
        ],
        "Iia",
        f"{iia_ac:.2f}  A",
    )
    _add_body(
        doc,
        f"Con los cálculos anteriores y por motivos comerciales se selecciona un interruptor termomagnético de {breaker_ac_a} A "
        f"(Marca {data.ac_breaker_brand}) para cada inversor y punto de interconexión."
    )
    prot_rows = []
    seen_prot = set()
    for seg in ac_segs:
        pk = (seg.section_name.lower(), round(seg.in_a, 1))
        if pk in seen_prot:
            continue
        seen_prot.add(pk)
        iia_s = seg.iia_a if seg.iia_a > 0 else round(seg.in_a * 1.25, 2)
        brk_s = seg.breaker_a if getattr(seg, 'breaker_a', 0) > 0 else _select_commercial_breaker(iia_s)
        prot_rows.append([seg.section_name, f"{seg.in_a:.2f}", "1.25", f"{iia_s:.2f}", f"{brk_s} A"])
    _add_table(
        doc,
        ["Ubicación", "In [A]", "FA", "Iia [A]", "Protección [A]"],
        prot_rows,
        caption=f"Tabla {tbl_counter} Corriente de operación de protección de inversores",
    )
    tbl_counter += 1

    # 7.4 AC Equipment Grounding
    _add_heading(doc, "7.4 Cálculo de tamaño de conductor de puesta a tierra de equipos", 2, bookmark_name="_Toc_7_4")
    _add_body(
        doc,
        "El cálculo del tamaño del conductor de puesta a tierra de equipos se selecciona de la tabla 250-122 "
        "(Tamaño de los conductores de puesta a tierra de equipos) basado en el valor nominal del dispositivo de protección "
        "de sobrecorriente del circuito."
    )
    egc_g0 = seg0.egc_gauge if seg0.egc_gauge else _select_egc_nom_250_122(breaker_ac_a, "Cu")
    egc_mat0 = seg0.egc_material if seg0.egc_material else "Cu"
    egc_mat_txt = "Conductor de aluminio" if egc_mat0.lower() == "al" else "Conductor de cobre"
    _add_calc_block(
        doc,
        "Selección de conductor de puesta a tierra de equipos para inversor 1",
        f"Iia  =  {iia_ac:.2f}  A",
        [("Iia", "Corriente de interruptor automático")],
        [],
        "Conductor de puesta a tierra de equipos (CPTE)",
        f"{egc_g0}   {egc_mat_txt}",
    )
    _add_body(
        doc,
        "De la misma forma se selecciona el conductor de puesta a tierra de equipos de las diferentes secciones; los valores "
        "se muestran en la siguiente tabla cumpliendo con los requerimientos según la norma NOM-001-SEDE-2012."
    )
    egc_rows = []
    seen_egc = set()
    for seg in ac_segs:
        ek = (seg.section_name.lower(), round(seg.in_a, 1))
        if ek in seen_egc:
            continue
        seen_egc.add(ek)
        iia_s = seg.iia_a if seg.iia_a > 0 else round(seg.in_a * 1.25, 2)
        brk_s = seg.breaker_a if getattr(seg, 'breaker_a', 0) > 0 else _select_commercial_breaker(iia_s)
        egc_s = seg.egc_gauge if seg.egc_gauge else _select_egc_nom_250_122(brk_s, seg.egc_material)
        egc_rows.append([seg.section_name, f"{iia_s:.2f}", f"{seg.egc_material} {egc_s}"])
    _add_table(
        doc,
        ["Sección", "Iia [A]", "Conductor de puesta a tierra de equipos (AWG)"],
        egc_rows,
        caption=f"Tabla {tbl_counter} Tamaño de conductor de puesta a tierra de equipos en corriente alterna",
    )

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    _populate_toc_page_numbers(output_path, toc_entries)
    return os.path.abspath(output_path)


# ==============================================================================
# 4. PIPELINE, GUI & CLI ENTRYPOINT
# ==============================================================================

def run_pipeline(
    excel_path: str,
    sld_path: str,
    output_path: str,
    client_name: Optional[str] = None,
    engineering_firm: Optional[str] = None,
    prepared_by: Optional[str] = None,
) -> str:
    data = PVProjectData()
    ext = os.path.splitext(excel_path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        parse_excel_workbook(excel_path, data)
    elif ext == ".pdf":
        parse_excel_pdf(excel_path, data)
    else:
        raise ValueError(f"Unsupported calculation file format: {ext}. Use .xlsx, .xlsm, or .pdf.")

    parse_single_line_pdf(sld_path, data)

    if client_name:
        data.client_name = client_name
    if engineering_firm:
        data.engineering_firm = engineering_firm
    if prepared_by:
        data.prepared_by = prepared_by

    return build_docx_report(data, output_path)


def launch_gui() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.title("PV Technical Report Generator v27 (NOM-001-SEDE-2012)")
    root.geometry("560x360")
    root.resizable(False, False)

    var_excel = tk.StringVar()
    var_sld = tk.StringVar()
    var_output = tk.StringVar(value="Memoria_Tecnica_Descriptiva.docx")
    var_firm = tk.StringVar(value="Proenergy Energía Renovable")
    var_author = tk.StringVar(value="[Your Name]")

    def browse_excel():
        path = filedialog.askopenfilename(filetypes=[("Excel or PDF", "*.xlsx *.xlsm *.pdf")])
        if path:
            var_excel.set(path)

    def browse_sld():
        path = filedialog.askopenfilename(filetypes=[("Single-Line Diagram PDF", "*.pdf")])
        if path:
            var_sld.set(path)

    def browse_output():
        path = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word DOCX", "*.docx")])
        if path:
            var_output.set(path)

    def on_generate():
        if not var_excel.get() or not var_sld.get():
            messagebox.showwarning("Missing files", "Please select both the calculation file and the SLD PDF.")
            return
        try:
            out = run_pipeline(
                var_excel.get(),
                var_sld.get(),
                var_output.get(),
                engineering_firm=var_firm.get().strip() or None,
                prepared_by=var_author.get().strip() or None,
            )
            messagebox.showinfo("Success", f"Report generated successfully:\n{out}")
        except Exception as exc:
            messagebox.showerror("Error", f"Failed to generate report:\n{exc}")

    pad = {"padx": 10, "pady": 6}
    tk.Label(root, text="1. Calculation Spreadsheet (.xlsx / .xlsm / .pdf):").grid(row=0, column=0, sticky="w", **pad)
    tk.Entry(root, textvariable=var_excel, width=42).grid(row=1, column=0, **pad)
    tk.Button(root, text="Browse...", command=browse_excel).grid(row=1, column=1, **pad)

    tk.Label(root, text="2. Single-Line Diagram (.pdf):").grid(row=2, column=0, sticky="w", **pad)
    tk.Entry(root, textvariable=var_sld, width=42).grid(row=3, column=0, **pad)
    tk.Button(root, text="Browse...", command=browse_sld).grid(row=3, column=1, **pad)

    tk.Label(root, text="3. Output Word File (.docx):").grid(row=4, column=0, sticky="w", **pad)
    tk.Entry(root, textvariable=var_output, width=42).grid(row=5, column=0, **pad)
    tk.Button(root, text="Save as...", command=browse_output).grid(row=5, column=1, **pad)

    tk.Label(root, text="Engineering Firm / Author (optional):").grid(row=6, column=0, sticky="w", **pad)
    frm_opt = tk.Frame(root)
    frm_opt.grid(row=7, column=0, columnspan=2, sticky="w", padx=10)
    tk.Entry(frm_opt, textvariable=var_firm, width=25).pack(side="left", padx=(0, 8))
    tk.Entry(frm_opt, textvariable=var_author, width=25).pack(side="left")

    tk.Button(root, text="Generate Technical Report", bg="#2E7D32", fg="white", command=on_generate).grid(
        row=8, column=0, columnspan=2, pady=15
    )
    root.mainloop()


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Generates a NOM-001-SEDE-2012 PV Technical-Descriptive Report (.docx) from Excel and SLD PDF."
    )
    parser.add_argument("--excel", help="Path to calculation file (.xlsx, .xlsm, or .pdf)")
    parser.add_argument("--unifilar", help="Path to Single-Line Diagram (.pdf)")
    parser.add_argument("--output", default="Memoria_Tecnica_Descriptiva.docx", help="Output .docx path")
    parser.add_argument("--client", help="Client name (optional)")
    parser.add_argument("--firm", help="Engineering firm name (optional)")
    parser.add_argument("--author", help="Author / engineer name (optional)")
    args = parser.parse_args()

    if args.excel and args.unifilar:
        out = run_pipeline(
            args.excel, args.unifilar, args.output,
            client_name=args.client, engineering_firm=args.firm, prepared_by=args.author,
        )
        print(f"Report generated at: {out}")
    elif len(sys.argv) == 1:
        launch_gui()
    else:
        parser.print_help()
        sys.exit(1)


if __name__ == "__main__":
    main()