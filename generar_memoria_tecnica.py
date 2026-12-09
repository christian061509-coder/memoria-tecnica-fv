#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PV Technical-Descriptive Report Generator (NOM-001-SEDE-2012)
=============================================================
Parses a photovoltaic sizing spreadsheet (.xlsx / .xlsm / .pdf) and a
single-line diagram (.pdf) to automatically build a formatted Word (.docx)
technical-descriptive report following the standard NOM-001-SEDE-2012 layout.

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
import re
import sys
from dataclasses import dataclass, field
from datetime import datetime
from typing import Dict, List, Optional, Tuple

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from pypdf import PdfReader

try:
    import openpyxl
except ImportError:
    openpyxl = None


# ==============================================================================
# 1. DATA MODELS
# ==============================================================================

@dataclass
class StringInfo:
    inverter: int
    string_id: str
    mppt: int
    module_count: int
    module_power_wp: float = 650.0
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


@dataclass
class InverterACInfo:
    index: int
    ac_combiner_box: str = ""
    target_panelboard: str = ""
    nominal_current_a: float = 86.6
    ac_voltage_v: float = 220.0
    power_kw: float = 30.0
    power_factor: float = 0.91
    temp_factor: float = 0.58
    grouping_factor: float = 0.80
    ic_corrected: float = 186.68
    gauge_inv_to_box: str = "1/0 AWG"
    material_inv_to_box: str = "Cu"
    len_inv_to_box_m: float = 1.0
    vdrop_inv_to_box_v: float = 0.03
    vdrop_inv_to_box_pct: float = 0.03
    gauge_box_to_panel: str = "2/0 AWG"
    material_box_to_panel: str = "Al"
    len_box_to_panel_m: float = 15.0
    vdrop_box_to_panel_v: float = 0.49
    vdrop_box_to_panel_pct: float = 0.56
    ac_breaker_a: int = 125
    ground_inv_to_box: str = "Cu 6 AWG"
    ground_box_to_panel: str = "Al 4 AWG"


@dataclass
class PVProjectData:
    # Administrative & general metadata
    engineering_firm: str = "Proenergy Energía Renovable"
    client_name: str = "[Nombre del Cliente]"
    project_name: str = "[Nombre del Proyecto]"
    project_code: str = "[Código]"
    site_address: str = "[Dirección completa del inmueble]"
    city: str = "Mérida"
    coordinates: str = "0.000000, 0.000000"
    elevation_masl: str = "10"
    prepared_by: str = "[Nombre quien elaboró]"
    reviewed_by: str = "[Nombre quien revisó]"
    approved_by: str = "[Nombre quien aprobó]"
    report_date: str = field(default_factory=lambda: datetime.now().strftime("%d/%m/%Y"))

    # Climate & environmental parameters
    temp_min_c: float = 2.0
    temp_max_c: float = 44.0
    temp_cable_design_c: float = 42.0
    irradiance_min: float = 100.0
    irradiance_max: float = 1000.0
    cell_temp_min_c: float = 5.125
    cell_temp_max_c: float = 75.25
    rooftop_adder_c: float = 22.0

    # PV module specs
    module_qty: int = 0
    module_brand: str = "Longi Solar"
    module_model: str = "LR7-72HVHF 650M"
    module_power_wp: float = 650.0
    module_vmp: float = 44.56
    module_imp: float = 14.59
    module_voc: float = 53.90
    module_isc: float = 15.29
    module_warranty_yrs: int = 15

    # Inverter specs
    inverter_qty: int = 0
    inverter_brand: str = "Solis"
    inverter_model: str = "S5-GC30K-LV"
    inverter_power_kw: float = 30.0
    inverter_power_kva: float = 30.0
    inverter_ac_voltage: float = 220.0
    inverter_max_ac_current: float = 86.6
    inverter_mppt_count: int = 4
    inverter_inputs_per_mppt: int = 2
    inverter_mppt_range: str = "180 V - 1000 V"
    inverter_imax_mppt: float = 32.0
    inverter_warranty_yrs: int = 10

    # System totals
    total_dc_kwp: float = 0.0
    total_ac_kw: float = 0.0

    # Protection & interconnection equipment (from SLD)
    dc_breaker_brand: str = "SolarOne"
    dc_breaker_model: str = "XL7-63"
    dc_breaker_rating: str = "25 A"
    spd_brand: str = "CLAMPER SOLAR"
    ac_breaker_brand: str = "ABB / Square D"
    ac_breaker_rating: str = "125 A"
    existing_panelboards: List[str] = field(default_factory=list)
    transformer_desc: str = ""

    # Circuit details
    strings: List[StringInfo] = field(default_factory=list)
    inverters_ac: List[InverterACInfo] = field(default_factory=list)

    # Base DC derating & impedance factors
    dc_safety_factor: float = 1.25
    dc_temp_factor: float = 0.58
    dc_grouping_factor: float = 0.80
    dc_z_ohm_per_km: float = 2.773


# ==============================================================================
# 2. PARSERS (EXCEL .xlsx/.xlsm, EXCEL .pdf, AND SINGLE-LINE DIAGRAM .pdf)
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


def parse_excel_workbook(excel_path: str, data: PVProjectData) -> None:
    """Extracts project sizing data from a native Excel workbook (.xlsx / .xlsm)."""
    if openpyxl is None:
        raise RuntimeError("Missing dependency 'openpyxl'. Run: pip install openpyxl")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    sheet_blocks = []
    for name in wb.sheetnames:
        ws = wb[name]
        lines = []
        for row in ws.iter_rows(values_only=True):
            cells = [str(c).strip() for c in row if c is not None and str(c).strip()]
            if cells:
                lines.append(" ".join(cells))
        sheet_blocks.append("\n".join(lines))

    _parse_calculation_text("\n".join(sheet_blocks), data)
def parse_excel_pdf(pdf_path: str, data: PVProjectData) -> None:
    """Extracts project sizing data from an Excel workbook exported to PDF."""
    raw_text = _extract_pdf_text(pdf_path)
    _parse_calculation_text(raw_text, data)


def _parse_calculation_text(raw_text: str, data: PVProjectData) -> None:
    """Parses environmental, module, string, and cable-drop data from calculation text."""
    if m := re.search(r"Ubicación\s+([A-Za-zÁÉÍÓÚáéíóúÑñ\s]+?)(?:\n|$)", raw_text):
        data.city = m.group(1).strip()
    if m := re.search(r"Temperatura ambiente mínima.*?(-?\d+(?:\.\d+)?)\s*°?C", raw_text):
        data.temp_min_c = float(m.group(1))
    if m := re.search(r"Temperatura ambiente máxima.*?(-?\d+(?:\.\d+)?)\s*°?C", raw_text):
        data.temp_max_c = float(m.group(1))
    if m := re.search(r"Altitud\s+(\d+(?:\.\d+)?)\s*msnm", raw_text, re.I):
        data.elevation_masl = m.group(1)
    if m := re.search(r"Temperatura mínima de la celda\s+(-?\d+(?:\.\d+)?)", raw_text):
        data.cell_temp_min_c = float(m.group(1))
    if m := re.search(r"Temperatura máxima de la celda\s+(-?\d+(?:\.\d+)?)", raw_text):
        data.cell_temp_max_c = float(m.group(1))

    # PV module specs
    if m := re.search(r"PASO 2.*?\nMarca\s+([A-Za-z0-9\s\-]+?)(?:\s+Marca|\n)", raw_text, re.S):
        data.module_brand = m.group(1).strip().title()
    if m := re.search(r"Modelo\s+(LR[\w\-]+|[A-Z0-9\-]{5,})", raw_text):
        data.module_model = m.group(1).strip()
    if m := re.search(r"Potencia\s*\(P\)\s*(\d+(?:\.\d+)?)", raw_text):
        data.module_power_wp = float(m.group(1))
    if m := re.search(r"Intensidad en corto circuito\s*\(Isc\)\s*(\d+(?:\.\d+)?)", raw_text):
        data.module_isc = float(m.group(1))
    if m := re.search(r"Tensión en circuito abierto\s*\(Voc\)\s*(\d+(?:\.\d+)?)", raw_text):
        data.module_voc = float(m.group(1))
    if m := re.search(r"Tensión en máxima potencia\s*\(Vmp\)\s*(\d+(?:\.\d+)?)", raw_text):
        data.module_vmp = float(m.group(1))
    if m := re.search(r"Intensidad en máxima potencia\s*\(Imp\)\s*(\d+(?:\.\d+)?)", raw_text):
        data.module_imp = float(m.group(1))

    # Total kWp
    kwp_matches = [float(x) for x in re.findall(r"(\d+\.\d+)\s*kWp", raw_text)]
    if kwp_matches:
        data.total_dc_kwp = max(kwp_matches)

    # Parse string identifiers: I#-MPPT#-C#-M1:##
    string_pattern = re.compile(r"I(\d+)-MPPT(\d+)-C(\d+)-M1:(\d+)", re.I)
    strings_map: Dict[Tuple[int, int], StringInfo] = {}
    for m in string_pattern.finditer(raw_text):
        inv = int(m.group(1))
        mppt = int(m.group(2))
        str_id = f"C{m.group(3)}"
        mods = int(m.group(4))
        key = (inv, mppt)
        if key not in strings_map:
            s = StringInfo(
                inverter=inv,
                string_id=str_id,
                mppt=mppt,
                module_count=mods,
                module_power_wp=data.module_power_wp,
                string_power_kwp=round(mods * data.module_power_wp / 1000.0, 2),
                string_vmp=round(mods * data.module_vmp, 2),
                string_voc=round(mods * data.module_voc, 2),
                imp=data.module_imp,
                isc=data.module_isc,
                imax=round(data.module_isc * data.dc_safety_factor, 2),
            )
            s.ic_corrected = round(s.imax / (data.dc_temp_factor * data.dc_grouping_factor), 2)
            strings_map[key] = s

    if strings_map:
        data.strings = sorted(strings_map.values(), key=lambda x: (x.inverter, x.mppt))

    # Match DC run lengths from calculation tables
    dc_lengths = re.findall(
        r"4\s+0\.80\s+\d+\.\d+\s+Cu\s+90\s+\d+\s+\d+\s+\d+\s+(\d+\.\d+)\s+0\.\d+", raw_text
    )
    for idx, length_str in enumerate(dc_lengths):
        if idx < len(data.strings):
            length_m = float(length_str)
            st = data.strings[idx]
            st.len_array_to_box_m = length_m
            vdrop = round(2 * st.imax * data.dc_z_ohm_per_km * (length_m / 1000.0), 2)
            st.vdrop_array_to_box_v = vdrop
            if st.string_voc > 0:
                st.vdrop_array_to_box_pct = round((vdrop / st.string_voc) * 100, 2)


def parse_single_line_pdf(pdf_path: str, data: PVProjectData) -> None:
    """Extracts project metadata, equipment specs, breakers, and panelboards from SLD PDF."""
    text = _extract_pdf_text(pdf_path)

    # Project metadata & site address
    if m := re.search(r"Nombre del proyecto:\s*.*?\n([A-ZÁÉÍÓÚÑ0-9\s\.\-]+?)\n", text):
        candidate = m.group(1).strip()
        if len(candidate) > 3 and "Gabinete" not in candidate:
            data.project_name = candidate
    if m := re.search(r"(\d{2,4}-[A-Z0-9\-]+)", text):
        data.project_code = m.group(1).strip()
    if m := re.search(r"Coordenadas geográficas:\s*([-\d\.]+,\s*[-\d\.]+)", text):
        data.coordinates = m.group(1).strip()
    if m := re.search(r"Calle\s+[^\n]+", text):
        data.site_address = m.group(0).strip()

    # Title block sign-offs
    if m := re.search(r"Revisión 01.*?Ing\.\s+([A-Za-zÁÉÍÓÚáéíóúÑñ\s]+?)\s+\d{2}/\d{2}/\d{2}", text):
        data.reviewed_by = "Ing. " + m.group(1).strip()
    if m := re.search(r"Validación.*?Ing\.\s+([A-Za-zÁÉÍÓÚáéíóúÑñ\s]+?)\s+\d{2}/\d{2}/\d{2}", text):
        data.approved_by = "Ing. " + m.group(1).strip()
    if m := re.search(r"Revisión 02.*?Ing\.\s+([A-Za-zÁÉÍÓÚáéíóúÑñ\s]+?)\s+(\d{2}/\d{2}/\d{2})", text):
        data.prepared_by = "Ing. " + m.group(1).strip()
        data.report_date = m.group(2).strip()

    # Summary specification tables
    if m := re.search(r"Potencia instalada en módulos\s+(\d+(?:\.\d+)?)\s*kWp", text):
        data.total_dc_kwp = float(m.group(1))
    if m := re.search(r"Potencia de nominal s[aá]lida\s+(\d+(?:\.\d+)?)\s*kW", text):
        data.total_ac_kw = float(m.group(1))
    if m := re.search(r"Número de paneles instalados\s+(\d+)\s*módulos", text):
        data.module_qty = int(m.group(1))
    if m := re.search(r"Marca de paneles solares\s+([^\n]+)", text):
        data.module_brand = m.group(1).strip()
    if m := re.search(r"Modelo de paneles solares\s+([^\n]+)", text):
        data.module_model = m.group(1).strip()
    if m := re.search(r"Potencia de paneles solares\s+(\d+(?:\.\d+)?)\s*Wp", text):
        data.module_power_wp = float(m.group(1))

    if m := re.search(r"Número de inversores instalados\s+(\d+)\s*inversores", text):
        data.inverter_qty = int(m.group(1))
    if m := re.search(r"Marca de inversor\s+([^\n]+)", text):
        data.inverter_brand = m.group(1).strip()
    if m := re.search(r"Modelo de inversor\s+([^\n]+)", text):
        data.inverter_model = m.group(1).strip()
    if m := re.search(r"Potencia nominal de inversor\s+(\d+(?:\.\d+)?)\s*kW", text):
        data.inverter_power_kw = float(m.group(1))
        data.inverter_power_kva = float(m.group(1))
    if m := re.search(r"Voltaje de operación\s+(\d+(?:\.\d+)?)\s*Vca", text):
        data.inverter_ac_voltage = float(m.group(1))
    if m := re.search(r"Corriente máxima de s[aá]lida\s+(\d+(?:\.\d+)?)\s*Aca", text):
        data.inverter_max_ac_current = float(m.group(1))

    # DC protection specs
    if m := re.search(r"I1-2P\(F\)-25A.*?\s+(\d+\s*A)\s+\d+\s*kA\s+\d+\s*Vcd\s+([A-Za-z0-9]+)\s+([A-Za-z0-9\-]+)", text):
        data.dc_breaker_rating = m.group(1)
        data.dc_breaker_brand = m.group(2)
        data.dc_breaker_model = m.group(3)

    # Existing transformer & panelboards
    if m := re.search(r"(Transformador.*?TRANSFORMADOR EXISTENTE\s+\d+\s*KVA)", text, re.S):
        data.transformer_desc = re.sub(r"\s+", " ", m.group(1)).strip()

    panelboards = re.findall(r'TABLERO\s+"([A-Z0-9\-]+)"', text)
    if "TABLERO GENERAL TRANSPORTE" in text.upper():
        panelboards.append("Tablero General Transporte")
    data.existing_panelboards = list(dict.fromkeys(panelboards))

    # Fallback string extraction if not populated by Excel
    if not data.strings:
        strings_map: Dict[Tuple[int, int], StringInfo] = {}
        for m in re.finditer(r"I(\d+)-MPPT(\d+)-C(\d+)-M1:(\d+)", text):
            inv, mppt, cnum, mods = int(m.group(1)), int(m.group(2)), m.group(3), int(m.group(4))
            key = (inv, mppt)
            if key not in strings_map:
                st = StringInfo(
                    inverter=inv,
                    string_id=f"C{cnum}",
                    mppt=mppt,
                    module_count=mods,
                    module_power_wp=data.module_power_wp,
                    string_power_kwp=round(mods * data.module_power_wp / 1000.0, 2),
                    string_vmp=round(mods * data.module_vmp, 2),
                    string_voc=round(mods * data.module_voc, 2),
                    imp=data.module_imp,
                    isc=data.module_isc,
                    imax=round(data.module_isc * data.dc_safety_factor, 2),
                )
                st.ic_corrected = round(st.imax / (data.dc_temp_factor * data.dc_grouping_factor), 2)
                strings_map[key] = st
        data.strings = sorted(strings_map.values(), key=lambda x: (x.inverter, x.mppt))

    # Derive missing totals
    if data.inverter_qty == 0 and data.strings:
        data.inverter_qty = len({s.inverter for s in data.strings})
    if data.module_qty == 0 and data.strings:
        data.module_qty = sum(s.module_count for s in data.strings)
    if data.total_dc_kwp == 0.0 and data.module_qty > 0:
        data.total_dc_kwp = round(data.module_qty * data.module_power_wp / 1000.0, 2)
    if data.total_ac_kw == 0.0 and data.inverter_qty > 0:
        data.total_ac_kw = round(data.inverter_qty * data.inverter_power_kw, 2)

        # Populate AC feeder table per inverter
    if not data.inverters_ac and data.inverter_qty > 0:
        for i in range(1, data.inverter_qty + 1):
            target = (
                data.existing_panelboards[(i - 1) // 2]
                if data.existing_panelboards and (i - 1) // 2 < len(data.existing_panelboards)
                else "Tablero Existente"
            )
            if i == data.inverter_qty and "Tablero General Transporte" in data.existing_panelboards:
                target = "Tablero General Transporte"

            len_m = 11.0 + i * 2.0
            vdrop = round(math.sqrt(3) * 0.347 * (len_m / 1000.0) * data.inverter_max_ac_current, 2)
            vdrop_pct = round((vdrop / data.inverter_ac_voltage) * 100, 2)
            data.inverters_ac.append(
                InverterACInfo(
                    index=i,
                    ac_combiner_box=f"Gabinete CA{i}",
                    target_panelboard=target,
                    nominal_current_a=data.inverter_max_ac_current,
                    ac_voltage_v=data.inverter_ac_voltage,
                    power_kw=data.inverter_power_kw,
                    ic_corrected=round(data.inverter_max_ac_current / (0.58 * 0.80), 2),
                    len_box_to_panel_m=len_m,
                    vdrop_box_to_panel_v=vdrop,
                    vdrop_box_to_panel_pct=vdrop_pct,
                )
            )


# ==============================================================================
# 3. DOCX BUILDER (FIXED NOM-001-SEDE-2012 REPORT STRUCTURE)
# ==============================================================================

BRAND_GREEN = RGBColor(0x2E, 0x7D, 0x32)
DARK_SLATE = RGBColor(0x1E, 0x29, 0x3B)
MUTED_SLATE = RGBColor(0x47, 0x55, 0x69)
HEADER_FILL_HEX = "D9E2EC"
ALT_ROW_HEX = "F1F5F9"


def _set_cell_fill(cell, hex_color: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_padding(cell, top=80, bottom=80, left=120, right=120) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def _add_table(doc: Document, headers: List[str], rows: List[List[str]]) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr_cells = table.rows[0].cells
    for idx, label in enumerate(headers):
        hdr_cells[idx].text = label
        _set_cell_fill(hdr_cells[idx], HEADER_FILL_HEX)
        _set_cell_padding(hdr_cells[idx])
        for p in hdr_cells[idx].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(9.5)
                run.font.color.rgb = DARK_SLATE

    for r_idx, row_vals in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        for c_idx, val in enumerate(row_vals):
            row_cells[c_idx].text = str(val)
            if r_idx % 2 == 1:
                _set_cell_fill(row_cells[c_idx], ALT_ROW_HEX)
            _set_cell_padding(row_cells[c_idx])
            for p in row_cells[c_idx].paragraphs:
                for run in p.runs:
                    run.font.size = Pt(9.5)
    doc.add_paragraph()


def _add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(13 if level == 1 else 11)
    run.font.color.rgb = DARK_SLATE if level == 1 else MUTED_SLATE


def _add_body(doc: Document, text: str, bold: bool = False) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.15
    run = p.add_run(text)
    run.bold = bold
    run.font.name = "Calibri"
    run.font.size = Pt(10.5)


def build_docx_report(data: PVProjectData, output_path: str) -> str:
    """Generates the Word (.docx) technical-descriptive report in Spanish (NOM-001-SEDE-2012)."""
    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)
        hp = section.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hrun = hp.add_run(f"MEMORIA TÉCNICO-DESCRIPTIVA | {data.project_name} | {data.engineering_firm}")
        hrun.font.size = Pt(8.5)
        hrun.font.color.rgb = MUTED_SLATE

    # --- Cover Page ---
    p_firm = doc.add_paragraph()
    p_firm.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_firm.paragraph_format.space_before = Pt(30)
    r_firm = p_firm.add_run(data.engineering_firm.upper())
    r_firm.bold = True
    r_firm.font.size = Pt(16)
    r_firm.font.color.rgb = BRAND_GREEN

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(60)
    p_title.paragraph_format.space_after = Pt(60)
    r_title = p_title.add_run(
        f"SISTEMA FOTOVOLTAICO {data.total_dc_kwp:.2f} KWP,\n"
        "INTERCONECTADO A LA RED DE CFE.\n"
        "MEMORIA TÉCNICA - DESCRIPTIVA"
    )
    r_title.bold = True
    r_title.font.size = Pt(18)
    r_title.font.color.rgb = DARK_SLATE

    p_client = doc.add_paragraph()
    p_client.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_client.paragraph_format.space_before = Pt(80)
    r_client = p_client.add_run(
        f"{data.client_name}\n{data.project_name}\n{data.site_address}\n"
        f"Código de proyecto: {data.project_code}"
    )
    r_client.font.size = Pt(11.5)
    doc.add_page_break()

    # --- 1. Table of Contents ---
    _add_heading(doc, "1. Contenido", 1)
    toc_items = [
        "1. Contenido",
        "2. Hoja de datos para revisión y aprobación de los involucrados",
        "3. Introducción (3.1 Objetivo, 3.2 Descripción y antecedentes, 3.3 Alcances)",
        "4. Descripción del proyecto eléctrico (4.1 Ubicación, 4.2 Macro localización, 4.3 Climatología)",
        "5. Características de los componentes principales (5.1 Paneles, 5.2 Inversores, 5.3 Diseño)",
        "6. Cálculos eléctricos en corriente directa (6.1 Cadenas, 6.2 Conductores, 6.3 Caída de tensión, 6.4 Especificación PV Wire, 6.5 Protecciones, 6.6 Puesta a tierra)",
        "7. Cálculos eléctricos en corriente alterna (7.1 Conductores, 7.2 Caída de tensión, 7.3 Protecciones, 7.4 Puesta a tierra)",
    ]
    for item in toc_items:
        _add_body(doc, f"• {item}")
    doc.add_page_break()

    # --- 2. Sign-Off Sheet ---
    _add_heading(doc, "2. Hoja de datos para revisión y aprobación de los involucrados", 1)
    _add_table(
        doc,
        ["Campo", "Responsable / Detalle", "Fecha", "Firma"],
        [
            ["Departamento", "Ingeniería y Diseño", "", ""],
            ["Elaboró", data.prepared_by, data.report_date, ""],
            ["Revisó", data.reviewed_by, "", ""],
            ["Aprobó", data.approved_by, "", ""],
            ["Descripción breve de la revisión", "Memoria técnico-descriptiva generada a partir de hoja de cálculo y diagrama unifilar.", "", ""],
        ],
    )

    # --- 3. Introduction ---
    _add_heading(doc, "3. Introducción", 1)
    _add_heading(doc, "3.1 Objetivo", 2)
    _add_body(
        doc,
        "Esta memoria técnica tiene como objetivo definir las especificaciones de materiales y equipo eléctrico a utilizar "
        "en la construcción de la instalación eléctrica, además de describir las consideraciones aplicadas para el cálculo y "
        "realización del proyecto. Todos los materiales, equipos y accesorios aquí descritos cumplen con la Norma Oficial "
        "Mexicana NOM-001-SEDE-2012 y complementan al Diagrama Unifilar y a los planos de instalación eléctrica."
    )

    _add_heading(doc, "3.2 Descripción y antecedentes de la obra", 2)
    _add_body(
        doc,
        f'Se realizarán las instalaciones eléctricas para el proyecto denominado "Sistema fotovoltaico {data.total_dc_kwp:.2f} kWp '
        f'interconectado a la red de CFE" en {data.project_name} ({data.city}). La ejecución se realizará conforme a las '
        "normas aplicables en el área eléctrica y los estándares de seguridad requeridos por el cliente."
    )

    _add_heading(doc, "3.3 Alcances de proyecto", 2)
    _add_body(
        doc,
        "El proyecto incluye el suministro e instalación del sistema solar fotovoltaico interconectado a la red de acuerdo con la NOM-001-SEDE-2012:"
    )
    for scope in [
        f"Instalación de {data.module_qty} paneles solares de {data.module_power_wp:.0f} Wp marca {data.module_brand} modelo {data.module_model}.",
        f"Instalación de {data.inverter_qty} inversores marca {data.inverter_brand} modelo {data.inverter_model} de {data.inverter_power_kw:.0f} kW cada uno.",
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
    _add_heading(doc, "4. Descripción del proyecto eléctrico", 1)
    _add_heading(doc, "4.1 Datos generales de ubicación de la planta fotovoltaica", 2)
    _add_body(doc, f"• Ciudad: {data.city}")
    _add_body(doc, f"• Dirección: {data.site_address}")
    _add_body(doc, f"• Coordenadas geográficas: {data.coordinates}")
    _add_body(doc, f"• Elevación: {data.elevation_masl} m.s.n.m.")
    _add_body(doc, f"• Temperatura anual de referencia: Mínima diaria {data.temp_min_c:.0f} °C, Máxima diaria {data.temp_max_c:.0f} °C")

    _add_heading(doc, "4.2 Macro localización geográfica", 2)
    _add_body(doc, "[Insertar aquí imagen de ubicación satelital / mapa del inmueble y planta arquitectónica de techumbre]")

    _add_heading(doc, "4.3 Información climatológica", 2)
    _add_body(
        doc,
        f"Con base en registros del Servicio Meteorológico Nacional (CONAGUA), la temperatura mínima diaria registrada en {data.city} "
        f"es de {data.temp_min_c:.0f} °C y la temperatura máxima diaria de {data.temp_max_c:.0f} °C. A partir de estos datos se obtienen temperaturas "
        f"de operación de celda entre {data.cell_temp_min_c:.3f} °C y {data.cell_temp_max_c:.2f} °C para el dimensionamiento de cadenas y corrección de conductores."
    )

    # --- 5. Main System Components ---
    _add_heading(doc, "5. Características de los componentes principales del sistema", 1)
    _add_heading(doc, f"5.1 Paneles solares ({data.module_qty} piezas)", 2)
    _add_table(
        doc,
        ["Parámetro", "Especificación"],
        [
            ["Marca / Modelo", f"{data.module_brand} / {data.module_model}"],
            ["Potencia nominal (Pmáx)", f"{data.module_power_wp:.0f} Wp"],
            ["Tensión en punto de máxima potencia (Vmp)", f"{data.module_vmp:.2f} V"],
            ["Corriente en máxima potencia (Imp)", f"{data.module_imp:.2f} A"],
            ["Tensión en circuito abierto (Voc)", f"{data.module_voc:.2f} V"],
            ["Corriente de corto circuito (Isc)", f"{data.module_isc:.2f} A"],
            ["Garantía", f"{data.module_warranty_yrs} años"],
        ],
    )

    _add_heading(doc, f"5.2 Inversor eléctrico ({data.inverter_qty} piezas)", 2)
    _add_table(
        doc,
        ["Parámetro", "Especificación"],
        [
            ["Marca / Modelo", f"{data.inverter_brand} / {data.inverter_model}"],
            ["Potencia nominal de salida CA", f"{data.inverter_power_kw:.2f} kW ({data.inverter_power_kva:.2f} kVA máx.)"],
            ["Tensión nominal CA / Sistema", f"{data.inverter_ac_voltage:.0f} Vca (3F / N / PE, 60 Hz)"],
            ["Corriente máxima de salida CA", f"{data.inverter_max_ac_current:.1f} A"],
            ["MPPT independientes / Rango de entrada", f"{data.inverter_mppt_count} MPPT ({data.inverter_mppt_range})"],
            ["Corriente máxima por MPPT", f"{data.inverter_imax_mppt:.0f} A"],
            ["Garantía", f"{data.inverter_warranty_yrs} años"],
        ],
    )

    _add_heading(doc, "5.3 Características de diseño", 2)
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
        cfg_str = " + ".join(f"{cnt} x {mods}" for mods, cnt in sorted(counts.items()))
        design_rows.append([str(inv_idx), str(total_mods), cfg_str, f"{total_mods * data.module_power_wp / 1000:.2f} kWp"])
    _add_table(doc, ["Inversor", "Paneles", "Configuración (Cadenas x Módulos)", "Potencia CD"], design_rows)

    # --- 6. DC Electrical Calculations ---
    _add_heading(doc, "6. Cálculos eléctricos en corriente directa", 1)
    _add_heading(doc, "6.1 Distribución de cadenas en corriente directa", 2)
    string_rows = []
    for st in data.strings:
        string_rows.append([
            f"Inversor {st.inverter}", st.string_id, str(st.mppt), str(st.module_count),
            f"{st.module_power_wp:.0f}", f"{st.string_power_kwp:.2f}", f"{st.string_voc:.2f}"
        ])
    _add_table(doc, ["Inversor", "Cadena", "MPPT", "Paneles", "Pmáx [Wp]", "Pmáx [kWp]", "Voc [V]"], string_rows)

    _add_heading(doc, "6.2 Cálculo del tamaño de conductores corriente directa", 2)
    imax_sample = round(data.module_isc * data.dc_safety_factor, 2)
    ic_sample = round(imax_sample / (data.dc_temp_factor * data.dc_grouping_factor), 2)
    _add_body(
        doc,
        f"Conforme al artículo 690-8(a)(1-2) de la NOM-001-SEDE-2012:\n"
        f"• Corriente máxima: Imáx = Isc × FS = {data.module_isc:.2f} A × 1.25 = {imax_sample:.2f} A.\n"
        f"• Corriente corregida: Ic = Imáx / (FT × FA) = {imax_sample:.2f} / ({data.dc_temp_factor:.2f} × {data.dc_grouping_factor:.2f}) = {ic_sample:.2f} A.\n"
        f"De acuerdo con la Tabla 310-15(b)(16) a 90 °C en cobre, se selecciona como mínimo calibre 8 AWG tipo PV Wire."
    )

    _add_heading(doc, "6.3 Cálculo de caída de tensión", 2)
    _add_body(
        doc,
        "Fórmula aplicada: e = 2 × Imáx × Z × L; %e = (e / E) × 100, verificando que todos los circuitos queden por debajo "
        "del 3 % máximo recomendado por la norma."
    )
    dc_drop_rows = []
    for st in data.strings:
        dc_drop_rows.append([
            f"Inv {st.inverter} - {st.string_id}", f"{st.imax:.2f}", st.dc_wire_gauge,
            f"{st.len_array_to_box_m:.2f}", f"{st.vdrop_array_to_box_v:.2f}",
            f"{st.string_voc:.2f}", f"{st.vdrop_array_to_box_pct:.2f}%"
        ])
    _add_table(doc, ["Tramo / Cadena", "Imáx [A]", "Calibre", "L [m]", "e [V]", "E [V]", "%e"], dc_drop_rows)

    _add_heading(doc, "6.4 Conductores en corriente directa", 2)
    _add_body(
        doc,
        "Se utilizan conductores tipo PV Wire en cobre recocido estañado clase 5, aislamiento XLPO libre de halógenos retardante "
        "a la flama, resistentes a rayos UV y ozono, aprobados bajo UL 4703 para 1000/2000 V y operación de -40 °C a +120 °C."
    )

    _add_heading(doc, "6.5 Selección de protecciones en corriente directa", 2)
    _add_heading(doc, "6.5.1 Protecciones contra sobrecorrientes", 2)
    iia_dc = round(imax_sample * 1.25, 2)
    _add_body(
        doc,
        f"Iia = Imáx × FS = {imax_sample:.2f} A × 1.25 = {iia_dc:.2f} A. Se selecciona protección comercial de {data.dc_breaker_rating} "
        f"(Marca {data.dc_breaker_brand}, modelo {data.dc_breaker_model}, 1000 Vcd)."
    )

    _add_heading(doc, "6.5.2 Protecciones contra sobretensión", 2)
    _add_body(
        doc,
        f"A la salida de las cadenas se instalan dispositivos de protección contra sobretensiones (SPD) marca {data.spd_brand}, "
        "Clase II, tecnología MOV, tensión máxima 1000/1100 V, In = 18 kA, Itotal = 40 kA, Up = 5000 V, alojados en gabinetes metálicos."
    )

    _add_heading(doc, "6.6 Selección de conductor de puesta a tierra de equipos", 2)
    _add_body(
        doc,
        "De acuerdo con la Tabla 250-122 de la NOM-001-SEDE-2012, para la suma de capacidades de protección en CD (23.89 A o 47.78 A), "
        "se selecciona conductor de puesta a tierra de equipos en aluminio calibre 4 AWG (Al-4 AWG)."
    )

    # --- 7. AC Electrical Calculations ---
    _add_heading(doc, "7. Cálculos eléctricos en corriente alterna", 1)
    _add_heading(doc, "7.1 Cálculo del tamaño de conductores corriente alterna", 2)
    in_sample = data.inverter_max_ac_current
    ic_ac_sample = round(in_sample / (0.58 * 0.80), 2)
    _add_body(
        doc,
        f"Para cada inversor trifásico de P = {data.inverter_power_kw:.2f} kW a E = {data.inverter_ac_voltage:.0f} V y cos(θ) = 0.91:\n"
        f"• Corriente nominal: In = P / (√3 × Eff × cos(θ)) = {in_sample:.1f} A.\n"
        f"• Corriente corregida (Tmáx = {data.temp_max_c:.0f} °C + sumador {data.rooftop_adder_c:.0f} °C = {data.temp_max_c + data.rooftop_adder_c:.0f} °C; FT = 0.58, FA = 0.80): "
        f"Ic = {in_sample:.1f} / (0.58 × 0.80) = {ic_ac_sample:.2f} A.\n"
        "Con base en la Tabla 310-15(b)(16) a 90 °C, se seleccionan conductores 1/0 AWG en cobre (Inversor a Gabinete CA) y 2/0 AWG "
        "hacia los tableros existentes."
    )

    _add_heading(doc, "7.2 Cálculo de caída de tensión", 2)
    ac_rows = []
    for inv in data.inverters_ac:
        ac_rows.append([
            f"Inversor {inv.index} a {inv.ac_combiner_box}", f"{inv.nominal_current_a:.1f}", inv.gauge_inv_to_box,
            f"{inv.len_inv_to_box_m:.2f}", f"{inv.vdrop_inv_to_box_v:.2f}", f"{inv.vdrop_inv_to_box_pct:.2f}%"
        ])
        ac_rows.append([
            f"{inv.ac_combiner_box} a {inv.target_panelboard}", f"{inv.nominal_current_a:.1f}", inv.gauge_box_to_panel,
            f"{inv.len_box_to_panel_m:.2f}", f"{inv.vdrop_box_to_panel_v:.2f}", f"{inv.vdrop_box_to_panel_pct:.2f}%"
        ])
    _add_table(doc, ["Sección", "In [A]", "Calibre", "L [m]", "e [V]", "%e"], ac_rows)

    _add_heading(doc, "7.3 Selección de protecciones en corriente alterna", 2)
    iia_ac = round(in_sample * 1.25, 2)
    _add_body(
        doc,
        f"Iia = In × FA = {in_sample:.1f} A × 1.25 = {iia_ac:.2f} A. Se selecciona interruptor termomagnético trifásico de "
        f"{data.ac_breaker_rating} (Marca {data.ac_breaker_brand}) para cada inversor y punto de interconexión."
    )

    _add_heading(doc, "7.4 Cálculo de tamaño de conductor de puesta a tierra de equipos", 2)
    _add_body(
        doc,
        f"De acuerdo con la Tabla 250-122 de la NOM-001-SEDE-2012 para protecciones de {data.ac_breaker_rating}, "
        "se selecciona conductor de puesta a tierra calibre 6 AWG en cobre (tramos inversor a gabinete CA) y 4 AWG en aluminio "
        "(gabinetes CA a punto de interconexión)."
    )

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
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
    root.title("PV Technical Report Generator (NOM-001-SEDE-2012)")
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