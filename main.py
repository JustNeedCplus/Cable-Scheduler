"""Cable Schedule — Auto-size & manage power/control cables for projects.

Parses Electrical Load Lists (same format as VSD MTO), auto-sizes cables
per AS/NZS 3008 / IEC 60364, tracks routes, derating, and generates cable schedules.

Do not commit real project load lists or exported schedules (see .gitignore).
"""

import json
import os
import csv
import math
import uuid
import webview
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from copy import deepcopy


# ═══════════════════════════════════════════════════════════════════
# AS/NZS 3008 Cable Data — Current-Carrying Capacity Tables
# ═══════════════════════════════════════════════════════════════════

# Cu XLPE/PVC 3-phase cables — current (A) at 40°C ambient, single circuit
# Key = cross-section mm², Value = (in_conduit, on_tray, in_ground, in_air_free)
CABLE_CCC_CU_XLPE = {
    1.5:   (17,   21,   24,   23),
    2.5:   (23,   29,   32,   31),
    4:     (31,   38,   42,   41),
    6:     (40,   49,   54,   53),
    10:    (54,   68,   73,   73),
    16:    (73,   91,   97,   97),
    25:    (97,   119,  125,  129),
    35:    (120,  148,  152,  158),
    50:    (145,  180,  183,  192),
    70:    (183,  232,  228,  246),
    95:    (222,  282,  275,  298),
    120:   (257,  328,  316,  346),
    150:   (290,  371,  356,  392),
    185:   (331,  424,  404,  447),
    240:   (385,  500,  467,  526),
    300:   (440,  576,  530,  605),
    400:   (510,  656,  600,  694),
    500:   (590,  749,  000,  792),
    630:   (680,  855,  000,  912),
}

# Standard cable sizes (mm²) — low voltage
LV_CABLE_SIZES = [1.5, 2.5, 4, 6, 10, 16, 25, 35, 50, 70, 95, 120, 150, 185, 240, 300, 400, 500, 630]

# MV cable sizes (mm²) — medium voltage
MV_CABLE_SIZES = [25, 35, 50, 70, 95, 120, 150, 185, 240, 300, 400, 500, 630]

# Temperature derating factors (AS/NZS 3008 Table 27)
# Key = ambient temp °C, Value = factor
TEMP_DERATING = {
    25: 1.15, 30: 1.10, 35: 1.05, 40: 1.00, 45: 0.95, 50: 0.89,
    55: 0.84, 60: 0.77, 65: 0.71, 70: 0.63, 75: 0.55, 80: 0.45,
}

# Grouping derating factors (AS/NZS 3008 Table 22 — approximate)
# Key = number of circuits grouped, Value = factor
GROUPING_DERATING = {
    1: 1.00, 2: 0.80, 3: 0.70, 4: 0.65, 5: 0.60,
    6: 0.57, 7: 0.54, 8: 0.52, 9: 0.50, 10: 0.48,
    12: 0.45, 15: 0.41, 18: 0.38, 20: 0.37, 24: 0.35,
}

# Soil thermal resistivity derating (ground installation)
# Key = soil resistivity (°C·m/W), Value = factor
SOIL_DERATING = {
    0.7: 1.12, 1.0: 1.00, 1.2: 0.94, 1.5: 0.86, 2.0: 0.76, 2.5: 0.69, 3.0: 0.63,
}

# Depth of burial derating
# Key = depth (m), Value = factor
BURIAL_DERATING = {
    0.5: 1.00, 0.8: 0.97, 1.0: 0.95, 1.2: 0.93, 1.5: 0.91, 2.0: 0.87,
}

# Cable voltage drop (mV/A/m) — approximate for Cu XLPE 3-phase
# Key = mm², Value = (mV/A/m at 0.8 PF)
CABLE_VD = {
    1.5: 27.1, 2.5: 16.3, 4: 10.2, 6: 6.84, 10: 4.11,
    16: 2.58, 25: 1.65, 35: 1.19, 50: 0.869, 70: 0.627,
    95: 0.472, 120: 0.381, 150: 0.313, 185: 0.259,
    240: 0.207, 300: 0.172, 400: 0.143, 500: 0.120, 630: 0.102,
}

# Cable outer diameter (mm) — 3/C+E Cu XLPE (approximate)
CABLE_OD = {
    1.5: 12, 2.5: 13, 4: 14, 6: 15, 10: 18, 16: 21,
    25: 25, 35: 28, 50: 32, 70: 37, 95: 43, 120: 48,
    150: 52, 185: 58, 240: 65, 300: 72, 400: 82, 500: 92, 630: 104,
}

# Cable weight (kg/m) — 3/C+E Cu XLPE (approximate)
CABLE_WEIGHT = {
    1.5: 0.18, 2.5: 0.24, 4: 0.34, 6: 0.46, 10: 0.72, 16: 1.08,
    25: 1.56, 35: 2.12, 50: 2.90, 70: 4.08, 95: 5.50, 120: 6.90,
    150: 8.20, 185: 10.2, 240: 13.2, 300: 16.2, 400: 20.5, 500: 25.5, 630: 32.0,
}

# Budget cost per metre (AUD) — Cu XLPE 3/C+E
CABLE_COST = {
    1.5: 3.50, 2.5: 4.20, 4: 5.80, 6: 7.50, 10: 11.50, 16: 16.50,
    25: 24.00, 35: 33.00, 50: 45.00, 70: 62.00, 95: 85.00, 120: 108.00,
    150: 132.00, 185: 165.00, 240: 215.00, 300: 270.00, 400: 350.00,
    500: 440.00, 630: 560.00,
}

# Installation methods
INSTALL_METHODS = [
    "Enclosed (conduit/trunking)",
    "Cable tray (touching)",
    "Cable tray (spaced)",
    "Direct buried",
    "In air (free)",
]

# Map install method to CCC column index
INSTALL_METHOD_IDX = {
    "Enclosed (conduit/trunking)": 0,
    "Cable tray (touching)": 1,
    "Cable tray (spaced)": 1,
    "Direct buried": 2,
    "In air (free)": 3,
}

# Cable types
CABLE_TYPES = ["Power", "Control", "Instrument", "Data/Comms", "Earthing"]

# Cable construction
CABLE_INSULATION = ["XLPE/PVC", "PVC/PVC", "EPR/CSP", "XLPE/LSZH", "LSZH/LSZH"]

# Conductor material
CONDUCTOR_MATERIAL = ["Copper", "Aluminium"]

# Number of cores
CORE_CONFIGS = ["1C", "2C", "3C", "3C+E", "4C", "4C+E", "5C", "7C", "12C", "19C", "27C"]


def _safe_float(val, default=0.0):
    if val is None:
        return default
    try:
        s = str(val).strip().replace(",", "")
        for suffix in ("kw", "kW", "KW", "Kw", "mw", "MW", "a", "A", "v", "V", "m", "M"):
            s = s.replace(suffix, "")
        return float(s.strip()) if s.strip() else default
    except (ValueError, TypeError):
        return default


def _safe_int(val, default=0):
    if val is None:
        return default
    try:
        s = str(val).strip().replace(",", "")
        for suffix in ("v", "V"):
            s = s.replace(suffix, "")
        return int(float(s.strip())) if s.strip() else default
    except (ValueError, TypeError):
        return default


def _safe_str(val, default=""):
    if val is None:
        return default
    return str(val).strip()


# ═══════════════════════════════════════════════════════════════════
# Cable Sizing Engine
# ═══════════════════════════════════════════════════════════════════

def calculate_flc(kw, voltage, pf=0.85, eff=0.92, phases=3):
    """Calculate full-load current from motor kW rating."""
    if kw <= 0 or voltage <= 0:
        return 0
    if phases == 3:
        return (kw * 1000) / (math.sqrt(3) * voltage * pf * eff)
    else:
        return (kw * 1000) / (voltage * pf * eff)


def get_derating_factor(ambient_temp=40, num_grouped=1, install_method="Cable tray (spaced)",
                        soil_resistivity=1.0, burial_depth=0.5):
    """Calculate combined derating factor."""
    # Temperature
    temp_factor = 1.0
    for t in sorted(TEMP_DERATING.keys()):
        if ambient_temp <= t:
            temp_factor = TEMP_DERATING[t]
            break
    else:
        temp_factor = 0.45  # worst case

    # Grouping
    group_factor = 1.0
    for n in sorted(GROUPING_DERATING.keys()):
        if num_grouped <= n:
            group_factor = GROUPING_DERATING[n]
            break
    else:
        group_factor = 0.35

    # Soil (only for buried cables)
    soil_factor = 1.0
    if install_method == "Direct buried":
        for sr in sorted(SOIL_DERATING.keys()):
            if soil_resistivity <= sr:
                soil_factor = SOIL_DERATING[sr]
                break
        else:
            soil_factor = 0.63

        for d in sorted(BURIAL_DERATING.keys()):
            if burial_depth <= d:
                soil_factor *= BURIAL_DERATING[d]
                break

    return round(temp_factor * group_factor * soil_factor, 3)


def size_cable(current_a, voltage, length_m, install_method="Cable tray (spaced)",
               derating_factor=1.0, max_vd_percent=5.0, is_mv=False):
    """Select minimum cable size based on current capacity and voltage drop.

    Returns dict with cable_mm2, ccc_derated, vd_percent, vd_ok, ccc_ok.
    """
    sizes = MV_CABLE_SIZES if is_mv else LV_CABLE_SIZES
    method_idx = INSTALL_METHOD_IDX.get(install_method, 1)

    for mm2 in sizes:
        if mm2 not in CABLE_CCC_CU_XLPE:
            continue
        ccc_raw = CABLE_CCC_CU_XLPE[mm2][method_idx]
        if ccc_raw == 0:
            continue
        ccc_derated = ccc_raw * derating_factor

        if ccc_derated < current_a:
            continue

        # Check voltage drop
        vd_mva_m = CABLE_VD.get(mm2, 999)
        vd_volts = (vd_mva_m * current_a * length_m) / 1000
        if voltage > 0:
            vd_percent = (vd_volts / voltage) * 100
        else:
            vd_percent = 0

        ccc_ok = ccc_derated >= current_a
        vd_ok = vd_percent <= max_vd_percent

        if ccc_ok and vd_ok:
            return {
                "cable_mm2": mm2,
                "ccc_raw": ccc_raw,
                "ccc_derated": round(ccc_derated, 1),
                "vd_volts": round(vd_volts, 2),
                "vd_percent": round(vd_percent, 2),
                "ccc_ok": True,
                "vd_ok": True,
            }

    # If nothing passes VD, return largest size
    if sizes:
        mm2 = sizes[-1]
        ccc_raw = CABLE_CCC_CU_XLPE.get(mm2, (0, 0, 0, 0))[method_idx]
        ccc_derated = ccc_raw * derating_factor
        vd_mva_m = CABLE_VD.get(mm2, 999)
        vd_volts = (vd_mva_m * current_a * length_m) / 1000
        vd_percent = (vd_volts / voltage) * 100 if voltage > 0 else 0
        return {
            "cable_mm2": mm2,
            "ccc_raw": ccc_raw,
            "ccc_derated": round(ccc_derated, 1),
            "vd_volts": round(vd_volts, 2),
            "vd_percent": round(vd_percent, 2),
            "ccc_ok": ccc_derated >= current_a,
            "vd_ok": vd_percent <= max_vd_percent,
        }

    return None


# ═══════════════════════════════════════════════════════════════════
# API Class
# ═══════════════════════════════════════════════════════════════════

class Api:
    def __init__(self):
        self.window = None
        self.current_file = None
        self.cables = []
        self.next_id = 1
        self.project_info = {}
        self.previous_data = None  # For revision comparison

        # Project defaults
        self.defaults = {
            "voltage_lv": 415,
            "voltage_mv": 11000,
            "ambient_temp": 40,
            "max_vd_percent": 5.0,
            "install_method": "Cable tray (spaced)",
            "conductor": "Copper",
            "insulation": "XLPE/PVC",
            "soil_resistivity": 1.0,
            "burial_depth": 0.5,
        }

    # ── Import EL List ──────────────────────────────────────

    def import_el_list(self):
        """Import electrical load list from Excel file."""
        result = self.window.create_file_dialog(
            webview.OPEN_DIALOG,
            allow_multiple=False,
            file_types=('Excel Files (*.xlsx;*.xls)', 'All Files (*.*)')
        )
        if not result:
            return json.dumps({"status": "cancelled"})

        filepath = result if isinstance(result, str) else result[0]
        if not filepath:
            return json.dumps({"status": "cancelled"})

        try:
            # Store for revision comparison
            if self.cables:
                self.previous_data = deepcopy(self.cables)

            wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
            self.current_file = filepath
            self.cables = []
            self.next_id = 1
            self.project_info = {"source_file": os.path.basename(filepath)}

            # Try to parse cover page
            self._parse_cover(wb)

            # Parse equipment sheets
            sheet_summary = []
            for ws_name in wb.sheetnames:
                ws = wb[ws_name]
                skip_names = ("cover", "constant", "module", "total load",
                              "weg", "teco", "rebuild", "don't print", "ancillary")
                if any(s in ws_name.lower() for s in skip_names):
                    sheet_summary.append({
                        "name": ws_name, "type": "Reference", "items": 0,
                    })
                    continue

                col_map, header_row = self._find_col_map(ws)
                if not col_map:
                    sheet_summary.append({
                        "name": ws_name, "type": "Skipped (no headers)", "items": 0,
                    })
                    continue

                items = self._extract_rows(ws, col_map, header_row, ws_name)
                self.cables.extend(items)
                sheet_summary.append({
                    "name": ws_name, "type": "Equipment", "items": len(items),
                })

            wb.close()

            # Auto-size all cables
            for cable in self.cables:
                self._auto_size(cable)

            return json.dumps({
                "status": "ok",
                "items": self.cables,
                "project_info": self.project_info,
                "sheet_summary": sheet_summary,
                "total": len(self.cables),
            })

        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def _parse_cover(self, wb):
        """Try to extract project info from Cover Page."""
        for ws_name in wb.sheetnames:
            if "cover" in ws_name.lower():
                ws = wb[ws_name]
                for row in ws.iter_rows(min_row=1, max_row=30, max_col=10, values_only=False):
                    for cell in row:
                        val = _safe_str(cell.value)
                        val_lower = val.lower()
                        if any(kw in val_lower for kw in ("project name", "project title", "client")):
                            # Next cell or cell to right might have the value
                            right_cell = ws.cell(row=cell.row, column=cell.column + 1)
                            if right_cell.value:
                                self.project_info["project_name"] = _safe_str(right_cell.value)
                        if "project no" in val_lower or "project number" in val_lower:
                            right_cell = ws.cell(row=cell.row, column=cell.column + 1)
                            if right_cell.value:
                                self.project_info["project_number"] = _safe_str(right_cell.value)
                        if "document" in val_lower and ("no" in val_lower or "id" in val_lower):
                            right_cell = ws.cell(row=cell.row, column=cell.column + 1)
                            if right_cell.value:
                                self.project_info["document_id"] = _safe_str(right_cell.value)
                break

    def _find_col_map(self, ws):
        """Auto-detect column headers in worksheet."""
        col_map = {}
        header_row = 0

        # Keywords to look for
        keywords = {
            "tag": ("tag no", "tag number", "tag", "equipment tag", "item no", "item tag", "cable label", "cable no", "item"),
            "description": ("description", "desc", "equipment description", "load description"),
            "area": ("area", "process area", "plant area", "location", "zone"),
            "switchboard": ("switchboard", "swb", "mcc", "board", "source", "fed from",
                           "supply", "supply board"),
            "voltage": ("voltage", "volt", "v", "supply voltage", "rated voltage"),
            "motor_kw": ("motor kw", "kw", "rated kw", "power", "nameplate",
                        "nameplate power", "rated power", "motor power", "load kw"),
            "motor_current": ("current", "flc", "full load current", "rated current",
                             "motor current", "motor fla", "fla"),
            "pf": ("pf", "power factor", "cos", "cos phi"),
            "drive_type": ("drive type", "starter", "starter type", "start method",
                          "starting", "drive"),
            "cable_length": ("cable length", "route length", "length", "cable route",
                            "distance", "cable run"),
            "cable_from": ("from", "cable from", "origin", "source"),
            "cable_to": ("to", "cable to", "destination", "load"),
            "cable_route": ("route", "cable route", "route id", "routing"),
        }

        for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=15, values_only=False), 1):
            cells_text = [_safe_str(c.value).lower() for c in row]
            matches = 0
            for field, kws in keywords.items():
                for col_idx, cell_text in enumerate(cells_text):
                    if any(kw == cell_text or kw in cell_text for kw in kws):
                        if field not in col_map:
                            col_map[field] = col_idx
                            matches += 1
                        break

            if matches >= 3:  # Need at least 3 header matches
                header_row = row_idx
                break

        if not col_map:
            return None, 0

        return col_map, header_row

    def _extract_rows(self, ws, col_map, header_row, sheet_name):
        """Extract cable items from worksheet rows."""
        items = []

        for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, values_only=False):
            cells = [c.value for c in row]

            def gv(key, default=""):
                idx = col_map.get(key)
                if idx is None or idx >= len(cells):
                    return default
                val = cells[idx]
                return val if val is not None else default

            tag = _safe_str(gv("tag"))
            if not tag:
                continue

            description = _safe_str(gv("description"))
            voltage = _safe_int(gv("voltage"), self.defaults["voltage_lv"])
            motor_kw = _safe_float(gv("motor_kw"))
            motor_current = _safe_float(gv("motor_current"))
            pf = _safe_float(gv("pf"), 0.85)
            cable_length = _safe_float(gv("cable_length"), 50)
            drive_type = _safe_str(gv("drive_type"))
            area = _safe_str(gv("area"))
            switchboard = _safe_str(gv("switchboard"))
            cable_from = _safe_str(gv("cable_from"))
            cable_to = _safe_str(gv("cable_to"))
            cable_route = _safe_str(gv("cable_route"))

            if not tag:
                continue

            # Calculate FLC if not provided
            if motor_current <= 0 and motor_kw > 0:
                motor_current = calculate_flc(motor_kw, voltage, pf)

            if pf <= 0 or pf > 1:
                pf = 0.85

            is_mv = voltage > 1000

            cable_id = f"C-{self.next_id:04d}"
            item = {
                "id": self.next_id,
                "cable_id": cable_id,
                "tag": tag,
                "description": description,
                "area": area,
                "switchboard": switchboard,
                "cable_from": cable_from or switchboard,
                "cable_to": cable_to or tag,
                "cable_route": cable_route,
                "voltage": voltage,
                "is_mv": is_mv,
                "motor_kw": round(motor_kw, 2),
                "motor_current": round(motor_current, 1),
                "pf": round(pf, 2),
                "drive_type": drive_type,
                "cable_type": "Power",
                "cores": "3C+E" if not is_mv else "3C",
                "conductor": self.defaults["conductor"],
                "insulation": self.defaults["insulation"],
                "cable_mm2": 0,
                "cable_length": round(cable_length, 1) if cable_length else 50,
                "install_method": self.defaults["install_method"],
                "num_grouped": 1,
                "ambient_temp": self.defaults["ambient_temp"],
                "derating_factor": 1.0,
                "ccc_raw": 0,
                "ccc_derated": 0,
                "vd_percent": 0,
                "vd_ok": True,
                "ccc_ok": True,
                "cable_od": 0,
                "cable_weight_per_m": 0,
                "total_weight": 0,
                "cost_per_m": 0,
                "total_cost": 0,
                "notes": "",
                "source_sheet": sheet_name,
                "selected": False,
            }
            items.append(item)
            self.next_id += 1

        return items

    def _auto_size(self, cable):
        """Auto-select cable size for an item."""
        derating = get_derating_factor(
            cable["ambient_temp"],
            cable["num_grouped"],
            cable["install_method"],
            self.defaults.get("soil_resistivity", 1.0),
            self.defaults.get("burial_depth", 0.5),
        )
        cable["derating_factor"] = derating

        result = size_cable(
            cable["motor_current"],
            cable["voltage"],
            cable["cable_length"],
            cable["install_method"],
            derating,
            self.defaults["max_vd_percent"],
            cable["is_mv"],
        )

        if result:
            cable["cable_mm2"] = result["cable_mm2"]
            cable["ccc_raw"] = result["ccc_raw"]
            cable["ccc_derated"] = result["ccc_derated"]
            cable["vd_percent"] = result["vd_percent"]
            cable["vd_ok"] = result["vd_ok"]
            cable["ccc_ok"] = result["ccc_ok"]
            cable["cable_od"] = CABLE_OD.get(result["cable_mm2"], 0)
            cable["cable_weight_per_m"] = CABLE_WEIGHT.get(result["cable_mm2"], 0)
            cable["total_weight"] = round(
                cable["cable_weight_per_m"] * cable["cable_length"], 1)
            cable["cost_per_m"] = CABLE_COST.get(result["cable_mm2"], 0)
            cable["total_cost"] = round(
                cable["cost_per_m"] * cable["cable_length"], 0)

    # ── Item CRUD ────────────────────────────────────────────

    def update_item(self, item_id, field, value):
        """Update a single field on a cable item."""
        try:
            item = next((c for c in self.cables if c["id"] == item_id), None)
            if not item:
                return json.dumps({"status": "error", "message": f"Item {item_id} not found"})

            # Type conversion
            float_fields = ("motor_kw", "motor_current", "pf", "cable_length",
                           "ambient_temp", "cable_mm2")
            int_fields = ("voltage", "num_grouped")

            if field in float_fields:
                value = _safe_float(value)
            elif field in int_fields:
                value = _safe_int(value)

            item[field] = value

            # Recalculate if relevant field changed
            recalc_fields = ("motor_kw", "motor_current", "voltage", "pf",
                            "cable_length", "install_method", "num_grouped",
                            "ambient_temp")
            if field in recalc_fields:
                if field == "motor_kw" and item["motor_kw"] > 0:
                    item["motor_current"] = round(
                        calculate_flc(item["motor_kw"], item["voltage"], item["pf"]), 1)
                item["is_mv"] = item["voltage"] > 1000
                self._auto_size(item)

            # Manual cable size override
            if field == "cable_mm2":
                mm2 = _safe_float(value)
                if mm2 in CABLE_CCC_CU_XLPE:
                    method_idx = INSTALL_METHOD_IDX.get(item["install_method"], 1)
                    ccc_raw = CABLE_CCC_CU_XLPE[mm2][method_idx]
                    item["ccc_raw"] = ccc_raw
                    item["ccc_derated"] = round(ccc_raw * item["derating_factor"], 1)
                    item["ccc_ok"] = item["ccc_derated"] >= item["motor_current"]
                    vd_mva_m = CABLE_VD.get(mm2, 999)
                    vd_volts = (vd_mva_m * item["motor_current"] * item["cable_length"]) / 1000
                    item["vd_percent"] = round((vd_volts / item["voltage"]) * 100, 2) if item["voltage"] > 0 else 0
                    item["vd_ok"] = item["vd_percent"] <= self.defaults["max_vd_percent"]
                    item["cable_od"] = CABLE_OD.get(mm2, 0)
                    item["cable_weight_per_m"] = CABLE_WEIGHT.get(mm2, 0)
                    item["total_weight"] = round(item["cable_weight_per_m"] * item["cable_length"], 1)
                    item["cost_per_m"] = CABLE_COST.get(mm2, 0)
                    item["total_cost"] = round(item["cost_per_m"] * item["cable_length"], 0)

            return json.dumps({"status": "ok", "item": item})

        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def add_item(self):
        """Add a blank cable entry."""
        cable_id = f"C-{self.next_id:04d}"
        item = {
            "id": self.next_id,
            "cable_id": cable_id,
            "tag": f"NEW-{self.next_id:04d}",
            "description": "",
            "area": "",
            "switchboard": "",
            "cable_from": "",
            "cable_to": "",
            "cable_route": "",
            "voltage": self.defaults["voltage_lv"],
            "is_mv": False,
            "motor_kw": 0,
            "motor_current": 0,
            "pf": 0.85,
            "drive_type": "DOL",
            "cable_type": "Power",
            "cores": "3C+E",
            "conductor": self.defaults["conductor"],
            "insulation": self.defaults["insulation"],
            "cable_mm2": 2.5,
            "cable_length": 50,
            "install_method": self.defaults["install_method"],
            "num_grouped": 1,
            "ambient_temp": self.defaults["ambient_temp"],
            "derating_factor": 1.0,
            "ccc_raw": 0, "ccc_derated": 0,
            "vd_percent": 0, "vd_ok": True, "ccc_ok": True,
            "cable_od": 0, "cable_weight_per_m": 0, "total_weight": 0,
            "cost_per_m": 0, "total_cost": 0,
            "notes": "", "source_sheet": "Manual",
            "selected": False,
        }
        self.cables.append(item)
        self.next_id += 1
        return json.dumps({"status": "ok", "items": self.cables})

    def delete_items(self, ids_json):
        """Delete selected cable items."""
        try:
            ids = json.loads(ids_json) if isinstance(ids_json, str) else ids_json
            self.cables = [c for c in self.cables if c["id"] not in ids]
            return json.dumps({"status": "ok", "items": self.cables})
        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def bulk_update(self, ids_json, field, value):
        """Bulk update a field on multiple items."""
        try:
            ids = json.loads(ids_json) if isinstance(ids_json, str) else ids_json
            for cable in self.cables:
                if cable["id"] in ids:
                    if field in ("cable_length", "ambient_temp"):
                        cable[field] = _safe_float(value)
                    elif field in ("num_grouped", "voltage"):
                        cable[field] = _safe_int(value)
                    else:
                        cable[field] = value
                    if field in ("install_method", "num_grouped", "ambient_temp",
                                "voltage", "cable_length"):
                        if field == "voltage":
                            cable["is_mv"] = cable["voltage"] > 1000
                            cable["motor_current"] = round(
                                calculate_flc(cable["motor_kw"], cable["voltage"], cable["pf"]), 1)
                        self._auto_size(cable)
            return json.dumps({"status": "ok", "items": self.cables})
        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def resize_all(self):
        """Recalculate cable sizes for all items."""
        for cable in self.cables:
            if cable["motor_kw"] > 0 and cable["motor_current"] <= 0:
                cable["motor_current"] = round(
                    calculate_flc(cable["motor_kw"], cable["voltage"], cable["pf"]), 1)
            self._auto_size(cable)
        return json.dumps({"status": "ok", "items": self.cables})

    # ── Summary & Analysis ──────────────────────────────────

    def get_summary(self):
        """Return project summary statistics."""
        if not self.cables:
            return json.dumps({"status": "ok", "summary": {}})

        total = len(self.cables)
        lv = sum(1 for c in self.cables if not c["is_mv"])
        mv = sum(1 for c in self.cables if c["is_mv"])
        total_length = sum(c["cable_length"] for c in self.cables)
        total_weight = sum(c["total_weight"] for c in self.cables)
        total_cost = sum(c["total_cost"] for c in self.cables)
        vd_fails = sum(1 for c in self.cables if not c["vd_ok"])
        ccc_fails = sum(1 for c in self.cables if not c["ccc_ok"])

        # By area
        by_area = {}
        for c in self.cables:
            area = c["area"] or "Unassigned"
            if area not in by_area:
                by_area[area] = {"count": 0, "length": 0, "weight": 0, "cost": 0}
            by_area[area]["count"] += 1
            by_area[area]["length"] += c["cable_length"]
            by_area[area]["weight"] += c["total_weight"]
            by_area[area]["cost"] += c["total_cost"]

        # By size
        by_size = {}
        for c in self.cables:
            sz = f"{c['cable_mm2']}mm²"
            if sz not in by_size:
                by_size[sz] = {"count": 0, "total_length": 0, "total_cost": 0}
            by_size[sz]["count"] += 1
            by_size[sz]["total_length"] += c["cable_length"]
            by_size[sz]["total_cost"] += c["total_cost"]

        # By switchboard
        by_swb = {}
        for c in self.cables:
            swb = c["switchboard"] or "Unassigned"
            if swb not in by_swb:
                by_swb[swb] = {"count": 0, "total_kw": 0, "max_current": 0}
            by_swb[swb]["count"] += 1
            by_swb[swb]["total_kw"] += c["motor_kw"]
            by_swb[swb]["max_current"] = max(by_swb[swb]["max_current"], c["motor_current"])

        # Drum schedule (total length per size rounded up to standard drum lengths)
        drum_schedule = {}
        for c in self.cables:
            sz = c["cable_mm2"]
            if sz not in drum_schedule:
                drum_schedule[sz] = 0
            drum_schedule[sz] += c["cable_length"]

        # Round up to standard drum lengths (100m, 500m, 1000m)
        for sz in drum_schedule:
            length = drum_schedule[sz]
            if length <= 100:
                drums = f"1 × 100m drum"
            elif length <= 500:
                n = math.ceil(length / 100)
                drums = f"{n} × 100m drums"
            elif length <= 1000:
                n = math.ceil(length / 500)
                drums = f"{n} × 500m drums"
            else:
                n = math.ceil(length / 1000)
                drums = f"{n} × 1000m drums"
            drum_schedule[sz] = {
                "total_m": round(length, 1),
                "drums": drums,
                "cost_per_m": CABLE_COST.get(sz, 0),
                "total_cost": round(length * CABLE_COST.get(sz, 0), 0),
            }

        summary = {
            "total_cables": total,
            "lv_count": lv,
            "mv_count": mv,
            "total_length_m": round(total_length, 1),
            "total_length_km": round(total_length / 1000, 2),
            "total_weight_kg": round(total_weight, 1),
            "total_weight_t": round(total_weight / 1000, 2),
            "total_cost": round(total_cost, 0),
            "vd_violations": vd_fails,
            "ccc_violations": ccc_fails,
            "by_area": by_area,
            "by_size": by_size,
            "by_switchboard": by_swb,
            "drum_schedule": {f"{k}mm²": v for k, v in sorted(drum_schedule.items())},
        }

        return json.dumps({"status": "ok", "summary": summary})

    def get_vd_analysis(self):
        """Return voltage drop analysis for all cables."""
        results = []
        for c in self.cables:
            results.append({
                "cable_id": c["cable_id"],
                "tag": c["tag"],
                "voltage": c["voltage"],
                "current": c["motor_current"],
                "length": c["cable_length"],
                "cable_mm2": c["cable_mm2"],
                "vd_percent": c["vd_percent"],
                "vd_ok": c["vd_ok"],
                "max_vd": self.defaults["max_vd_percent"],
            })
        return json.dumps({"status": "ok", "results": results})

    def get_standards_data(self):
        """Return AS/NZS 3008 reference tables for Standards tab."""
        ccc_table = []
        for mm2, vals in sorted(CABLE_CCC_CU_XLPE.items()):
            ccc_table.append({
                "mm2": mm2,
                "conduit": vals[0],
                "tray": vals[1],
                "buried": vals[2],
                "air": vals[3],
                "vd_mvam": CABLE_VD.get(mm2, 0),
                "od_mm": CABLE_OD.get(mm2, 0),
                "weight_kgm": CABLE_WEIGHT.get(mm2, 0),
                "cost_m": CABLE_COST.get(mm2, 0),
            })
        return json.dumps({
            "status": "ok",
            "ccc_table": ccc_table,
            "temp_derating": [{"temp": k, "factor": v}
                             for k, v in sorted(TEMP_DERATING.items())],
            "group_derating": [{"circuits": k, "factor": v}
                              for k, v in sorted(GROUPING_DERATING.items())],
            "install_methods": INSTALL_METHODS,
            "cable_sizes": LV_CABLE_SIZES,
        })

    def update_defaults(self, defaults_json):
        """Update project defaults and re-size all cables."""
        try:
            new_defaults = json.loads(defaults_json) if isinstance(defaults_json, str) else defaults_json
            for k, v in new_defaults.items():
                if k in self.defaults:
                    if k in ("ambient_temp", "max_vd_percent", "soil_resistivity", "burial_depth"):
                        self.defaults[k] = _safe_float(v)
                    elif k in ("voltage_lv", "voltage_mv"):
                        self.defaults[k] = _safe_int(v)
                    else:
                        self.defaults[k] = v
            # Re-size all
            for cable in self.cables:
                self._auto_size(cable)
            return json.dumps({"status": "ok", "items": self.cables, "defaults": self.defaults})
        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def get_defaults(self):
        """Return current project defaults."""
        return json.dumps({"status": "ok", "defaults": self.defaults})

    # ── Duplicate Detection ─────────────────────────────────

    def get_duplicates(self):
        """Find duplicate cable tags."""
        tag_count = {}
        for c in self.cables:
            tag_count.setdefault(c["tag"], []).append(c["id"])
        dupes = {tag: ids for tag, ids in tag_count.items() if len(ids) > 1}
        return json.dumps({"status": "ok", "duplicates": dupes})

    # ── Export ──────────────────────────────────────────────

    def export_csv(self):
        """Export cable schedule as CSV."""
        result = self.window.create_file_dialog(
            webview.SAVE_DIALOG,
            save_filename="Cable_Schedule.csv",
            file_types=('CSV Files (*.csv)', 'All Files (*.*)')
        )
        if not result:
            return json.dumps({"status": "cancelled"})
        filepath = result if isinstance(result, str) else result[0]
        if not filepath:
            return json.dumps({"status": "cancelled"})

        try:
            headers = [
                "Item", "Cable ID", "Tag", "Description", "Area", "From", "To",
                "Route", "Voltage (V)", "Motor kW", "FLC (A)", "PF", "Drive Type",
                "Cable Type", "Cores", "Size (mm²)", "Length (m)",
                "Install Method", "Derating", "CCC Raw (A)", "CCC Derated (A)",
                "VD (%)", "VD OK", "CCC OK",
                "OD (mm)", "Weight (kg/m)", "Total Weight (kg)",
                "Cost/m ($)", "Total Cost ($)", "Notes",
            ]
            with open(filepath, "w", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(headers)
                for i, c in enumerate(self.cables, 1):
                    writer.writerow([
                        i, c["cable_id"], c["tag"], c["description"], c["area"],
                        c["cable_from"], c["cable_to"], c["cable_route"],
                        c["voltage"], c["motor_kw"], c["motor_current"], c["pf"],
                        c["drive_type"], c["cable_type"], c["cores"], c["cable_mm2"],
                        c["cable_length"], c["install_method"],
                        c["derating_factor"], c["ccc_raw"], c["ccc_derated"],
                        c["vd_percent"], "Yes" if c["vd_ok"] else "NO",
                        "Yes" if c["ccc_ok"] else "NO",
                        c["cable_od"], c["cable_weight_per_m"], c["total_weight"],
                        c["cost_per_m"], c["total_cost"], c["notes"],
                    ])
            return json.dumps({"status": "ok", "path": filepath})
        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def export_excel(self):
        """Export cable schedule as formatted Excel workbook."""
        result = self.window.create_file_dialog(
            webview.SAVE_DIALOG,
            save_filename="Cable_Schedule.xlsx",
            file_types=('Excel Files (*.xlsx)', 'All Files (*.*)')
        )
        if not result:
            return json.dumps({"status": "cancelled"})
        filepath = result if isinstance(result, str) else result[0]
        if not filepath:
            return json.dumps({"status": "cancelled"})

        try:
            wb = openpyxl.Workbook()
            # ── Sheet 1: Cable Schedule ──
            ws = wb.active
            ws.title = "Cable Schedule"

            header_fill = PatternFill("solid", fgColor="1F4E79")
            header_font = Font(name="Tahoma", size=9, bold=True, color="FFFFFF")
            data_font = Font(name="Tahoma", size=9)
            alt_fill = PatternFill("solid", fgColor="D6E4F0")
            fail_fill = PatternFill("solid", fgColor="FFC7CE")
            thin_border = Border(
                left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"), bottom=Side(style="thin"))

            headers = [
                "Item", "Cable ID", "Tag", "Description", "Area", "From", "To",
                "Voltage (V)", "Motor kW", "FLC (A)", "PF", "Drive Type",
                "Cores", "Size (mm²)", "Length (m)", "Install Method",
                "Derating", "CCC Derated (A)", "VD (%)", "VD OK", "CCC OK",
                "OD (mm)", "Weight (kg)", "Cost/m ($)", "Total Cost ($)", "Notes",
            ]

            for col, h in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=h)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", wrap_text=True)
                cell.border = thin_border

            for i, c in enumerate(self.cables, 1):
                row_data = [
                    i, c["cable_id"], c["tag"], c["description"], c["area"],
                    c["cable_from"], c["cable_to"], c["voltage"],
                    c["motor_kw"], c["motor_current"], c["pf"], c["drive_type"],
                    c["cores"], c["cable_mm2"], c["cable_length"], c["install_method"],
                    c["derating_factor"], c["ccc_derated"], c["vd_percent"],
                    "Yes" if c["vd_ok"] else "FAIL",
                    "Yes" if c["ccc_ok"] else "FAIL",
                    c["cable_od"], c["total_weight"],
                    c["cost_per_m"], c["total_cost"], c["notes"],
                ]
                for col, val in enumerate(row_data, 1):
                    cell = ws.cell(row=i + 1, column=col, value=val)
                    cell.font = data_font
                    cell.border = thin_border
                    if i % 2 == 0:
                        cell.fill = alt_fill
                    # Highlight failures
                    if col == 20 and not c["vd_ok"]:
                        cell.fill = fail_fill
                    if col == 21 and not c["ccc_ok"]:
                        cell.fill = fail_fill

            # Auto-width
            for col in range(1, len(headers) + 1):
                max_len = len(str(headers[col - 1]))
                for row in range(2, min(len(self.cables) + 2, 50)):
                    cell_val = ws.cell(row=row, column=col).value
                    if cell_val:
                        max_len = max(max_len, len(str(cell_val)))
                ws.column_dimensions[get_column_letter(col)].width = min(max_len + 2, 30)

            ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(self.cables) + 1}"
            ws.freeze_panes = "A2"

            # ── Sheet 2: Summary ──
            ws2 = wb.create_sheet("Summary")
            summary = json.loads(self.get_summary())["summary"]

            ws2.cell(row=1, column=1, value="Cable Schedule Summary").font = Font(
                name="Tahoma", size=14, bold=True, color="1F4E79")

            row = 3
            stats = [
                ("Total Cables", summary.get("total_cables", 0)),
                ("LV Cables", summary.get("lv_count", 0)),
                ("MV Cables", summary.get("mv_count", 0)),
                ("Total Length (m)", summary.get("total_length_m", 0)),
                ("Total Length (km)", summary.get("total_length_km", 0)),
                ("Total Weight (kg)", summary.get("total_weight_kg", 0)),
                ("Total Weight (t)", summary.get("total_weight_t", 0)),
                ("Budget Cost ($)", f"${summary.get('total_cost', 0):,.0f}"),
                ("VD Violations", summary.get("vd_violations", 0)),
                ("CCC Violations", summary.get("ccc_violations", 0)),
            ]
            for label, val in stats:
                ws2.cell(row=row, column=1, value=label).font = Font(
                    name="Tahoma", size=10, bold=True)
                ws2.cell(row=row, column=2, value=val).font = data_font
                row += 1

            # By size breakdown
            row += 2
            ws2.cell(row=row, column=1, value="By Cable Size").font = Font(
                name="Tahoma", size=12, bold=True, color="1F4E79")
            row += 1
            for h_col, h_text in enumerate(["Size", "Qty", "Total Length (m)", "Total Cost ($)"], 1):
                cell = ws2.cell(row=row, column=h_col, value=h_text)
                cell.fill = header_fill
                cell.font = header_font
                cell.border = thin_border
            row += 1
            for sz, data in sorted(summary.get("by_size", {}).items()):
                ws2.cell(row=row, column=1, value=sz).font = data_font
                ws2.cell(row=row, column=2, value=data["count"]).font = data_font
                ws2.cell(row=row, column=3, value=round(data["total_length"], 1)).font = data_font
                ws2.cell(row=row, column=4, value=f"${data['total_cost']:,.0f}").font = data_font
                for col in range(1, 5):
                    ws2.cell(row=row, column=col).border = thin_border
                row += 1

            wb.save(filepath)
            return json.dumps({"status": "ok", "path": filepath})

        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    def export_html_report(self):
        """Export printable HTML report."""
        result = self.window.create_file_dialog(
            webview.SAVE_DIALOG,
            save_filename="Cable_Schedule_Report.html",
            file_types=('HTML Files (*.html)', 'All Files (*.*)')
        )
        if not result:
            return json.dumps({"status": "cancelled"})
        filepath = result if isinstance(result, str) else result[0]
        if not filepath:
            return json.dumps({"status": "cancelled"})

        try:
            summary = json.loads(self.get_summary())["summary"]

            html = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<title>Cable Schedule Report</title>
<style>
body {{ font-family: Tahoma, Arial, sans-serif; font-size: 9pt; margin: 20px; }}
h1 {{ color: #1F4E79; border-bottom: 2px solid #1F4E79; padding-bottom: 4px; }}
h2 {{ color: #2E6EA6; margin-top: 20px; }}
.stats {{ display: flex; gap: 15px; flex-wrap: wrap; margin: 10px 0; }}
.stat {{ background: #E8F0FE; border: 1px solid #B0C4DE; padding: 8px 14px; border-radius: 4px; }}
.stat b {{ font-size: 16pt; color: #1F4E79; display: block; }}
table {{ border-collapse: collapse; width: 100%; margin: 10px 0; font-size: 8pt; }}
th {{ background: #1F4E79; color: white; padding: 4px 6px; text-align: center; }}
td {{ border: 1px solid #ccc; padding: 3px 6px; }}
tr:nth-child(even) {{ background: #f0f4f8; }}
.fail {{ background: #ffc7ce; font-weight: bold; }}
@media print {{ .no-print {{ display:none; }} body {{ margin: 0; }} }}
</style></head><body>
<h1>Cable Schedule Report</h1>
<p><b>Project:</b> {self.project_info.get('project_name', 'N/A')} &nbsp;|&nbsp;
<b>Doc:</b> {self.project_info.get('document_id', 'N/A')} &nbsp;|&nbsp;
<b>Source:</b> {self.project_info.get('source_file', 'N/A')}</p>

<div class="stats">
<div class="stat"><b>{summary.get('total_cables', 0)}</b>Total Cables</div>
<div class="stat"><b>{summary.get('total_length_km', 0):.1f} km</b>Total Length</div>
<div class="stat"><b>{summary.get('total_weight_t', 0):.1f} t</b>Total Weight</div>
<div class="stat"><b>${summary.get('total_cost', 0):,.0f}</b>Budget Cost</div>
<div class="stat"><b>{summary.get('vd_violations', 0)}</b>VD Violations</div>
</div>

<h2>Cable Schedule</h2>
<table>
<tr><th>#</th><th>Cable ID</th><th>Tag</th><th>Description</th><th>From</th><th>To</th>
<th>V</th><th>kW</th><th>FLC(A)</th><th>Cores</th><th>mm²</th><th>Length(m)</th>
<th>VD(%)</th><th>Cost($)</th><th>Notes</th></tr>
"""
            for i, c in enumerate(self.cables, 1):
                vd_class = ' class="fail"' if not c["vd_ok"] else ""
                html += f"""<tr><td>{i}</td><td>{c['cable_id']}</td><td>{c['tag']}</td>
<td>{c['description'][:40]}</td><td>{c['cable_from']}</td><td>{c['cable_to']}</td>
<td>{c['voltage']}</td><td>{c['motor_kw']}</td><td>{c['motor_current']}</td>
<td>{c['cores']}</td><td>{c['cable_mm2']}</td><td>{c['cable_length']}</td>
<td{vd_class}>{c['vd_percent']}</td><td>${c['total_cost']:,.0f}</td>
<td>{c['notes']}</td></tr>\n"""

            html += """</table>
<p style="color: #888; font-size: 7pt; margin-top: 20px;">
Generated by Cable Schedule. Cable sizing per AS/NZS 3008. Budget costs are estimates only.</p>
</body></html>"""

            with open(filepath, "w") as f:
                f.write(html)

            return json.dumps({"status": "ok", "path": filepath})

        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})

    # ── Cable Sizing Calculator (standalone) ────────────────

    def calculate_cable(self, current_a, voltage, length_m, install_method,
                        ambient_temp, num_grouped, max_vd_percent):
        """Standalone cable sizing calculator."""
        try:
            current_a = _safe_float(current_a)
            voltage = _safe_int(voltage)
            length_m = _safe_float(length_m)
            ambient_temp = _safe_float(ambient_temp, 40)
            num_grouped = _safe_int(num_grouped, 1)
            max_vd_percent = _safe_float(max_vd_percent, 5.0)

            derating = get_derating_factor(ambient_temp, num_grouped, install_method)
            is_mv = voltage > 1000
            result = size_cable(current_a, voltage, length_m, install_method,
                               derating, max_vd_percent, is_mv)
            if result:
                result["derating_factor"] = derating
                result["od_mm"] = CABLE_OD.get(result["cable_mm2"], 0)
                result["weight_kgm"] = CABLE_WEIGHT.get(result["cable_mm2"], 0)
                result["cost_m"] = CABLE_COST.get(result["cable_mm2"], 0)
                result["total_cost"] = round(result["cost_m"] * length_m, 0)
                return json.dumps({"status": "ok", "result": result})
            return json.dumps({"status": "error", "message": "No suitable cable size found"})
        except Exception as e:
            return json.dumps({"status": "error", "message": str(e)})


# ═══════════════════════════════════════════════════════════════════
# Application Entry Point
# ═══════════════════════════════════════════════════════════════════

def run():
    api = Api()
    html_path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "CableScheduleBuilder.html")
    window = webview.create_window(
        "Cable Schedule — AS/NZS 3008",
        url=html_path,
        js_api=api,
        width=1500,
        height=950,
        min_size=(1100, 700),
    )
    api.window = window
    webview.start(debug=False)


if __name__ == "__main__":
    run()
