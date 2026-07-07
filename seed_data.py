"""
Master data seed script.

Generates all Excel master files and 208 historical designs following
engineering rules. Run once to populate data/ directory.

Usage:
    python seed_data.py
"""

from __future__ import annotations

import random
from pathlib import Path

import numpy as np
import pandas as pd

from tube_master_data import MATERIAL_RATE_PER_KG, TUBE_MASTER_DATA, TUBE_PROGRESSION

DATA_DIR = Path(__file__).resolve().parent / "data"

PIPE_RANGES = [
    "70-120", "80-130", "80-155", "80-169", "90-169", "90-183",
    "100-183", "100-198", "110-198", "120-230", "130-248",
    "80-169", "90-183", "100-169", "110-183", "120-198",
]

MAST_TYPES = [
    "Standard Pneumatic", "Heavy Duty", "Export Mast",
    "Vehicle Mount", "Ground Mount", "Communication",
]

MOUNT_TYPES = ["Ground", "Vehicle", "Trailer"]
GUYED_TYPES = ["Guyed", "Unguyed"]


def seed_engineering_rules() -> None:
    df = pd.DataFrame([
        {"rule_key": "top_space_default", "rule_value": 80, "rule_text": None,
         "description": "Default top space in mm"},
        {"rule_key": "top_space_minimum", "rule_value": 30, "rule_text": None,
         "description": "Minimum allowable top space in mm"},
        {"rule_key": "gc_lc_od_threshold", "rule_value": 120, "rule_text": None,
         "description": "OD threshold for GC+LC multiplier selection"},
        {"rule_key": "gc_lc_multiplier_small_od", "rule_value": 55, "rule_text": None,
         "description": "GC+LC multiplier when max OD <= threshold"},
        {"rule_key": "gc_lc_multiplier_large_od", "rule_value": 60, "rule_text": None,
         "description": "GC+LC multiplier when max OD > threshold"},
        {"rule_key": "gc_lc_export_multiplier", "rule_value": 76, "rule_text": None,
         "description": "GC+LC multiplier for export masts"},
        {"rule_key": "export_mast_identifier", "rule_value": 0, "rule_text": "export",
         "description": "Text identifier for export mast type"},
        {"rule_key": "margin_percent", "rule_value": 15, "rule_text": None,
         "description": "Profit margin percentage"},
        {"rule_key": "gst_percent", "rule_value": 18, "rule_text": None,
         "description": "GST percentage"},
        {"rule_key": "head_load_top_section_max_eh_mm", "rule_value": 21000, "rule_text": None,
         "description": "Max erected height (mm) for head-load top section table (21 m)"},
    ])
    df.to_excel(DATA_DIR / "engineering_rules.xlsx", index=False)


def seed_scoring_weights() -> None:
    df = pd.DataFrame([
        {"parameter": "erected_height", "weight": 1.0,
         "description": "Weight for erected height difference"},
        {"parameter": "head_load", "weight": 1.0,
         "description": "Weight for head load difference"},
        {"parameter": "retracted_height", "weight": 1.0,
         "description": "Weight for retracted height difference"},
    ])
    df.to_excel(DATA_DIR / "scoring_weights.xlsx", index=False)


def seed_tube_progression() -> None:
    df = pd.DataFrame([
        {"sequence_order": i + 1, "od": od}
        for i, od in enumerate(TUBE_PROGRESSION)
    ])
    df.to_excel(DATA_DIR / "tube_progression.xlsx", index=False)


def seed_tube_master() -> None:
    rows = []
    for od in TUBE_PROGRESSION:
        id_mm, area, weight, factor = TUBE_MASTER_DATA[od]
        tube_rate = round(MATERIAL_RATE_PER_KG * factor, 2)
        rows.append({
            "OD": od,
            "ID": id_mm,
            "Area mm2": area,
            "Weight kg/m": weight,
            "Rate Factor": factor,
            "Tube Rate": tube_rate,
        })
    pd.DataFrame(rows).to_excel(DATA_DIR / "tube_master.xlsx", index=False)


def seed_component_master() -> None:
    components_config = [
        ("Piston", 1.0, 1.8),
        ("Guide Collar", 1.0, 0.55),
        ("Guide Key", 1.0, 0.35),
        ("Duster", 1.0, 0.45),
        ("Rubber Washer", 1.0, 0.25),
        ("Locking Collar", 2.0, 0.35),
        ("Thumb Screw", 2.0, 0.15),
        ("SS Ring", 1.0, 0.30),
        ("Retainer Plate", 1.0, 0.40),
    ]
    rows = []
    for comp, qty_mult, rate_factor in components_config:
        for od in TUBE_PROGRESSION:
            base = od * 12
            rows.append({
                "Component Name": comp,
                "OD Min": od,
                "OD Max": od,
                "Unit Rate": round(base * rate_factor, 2),
                "Unit": "Nos",
                "Per Section": 1,
                "Quantity Multiplier": qty_mult,
                "Applies Per Section": 1,
            })
    pd.DataFrame(rows).to_excel(DATA_DIR / "component_master.xlsx", index=False)


def seed_accessory_master() -> None:
    """Standard accessories included in every mast BOM."""
    accessories = [
        ("Air Seals", 450, "Set", 1, 0, 0, 1, "per_section"),
        ("Cable Strapping Strip", 85, "Nos", 0, 0, 4, 1, "base_plus_per_section"),
        ("Foot Rest", 1800, "Nos", 1, 0, 0, 0, "fixed"),
        ("Guy Rope", 650, "Set", 1, 0, 0, 0, "fixed"),
    ]
    df = pd.DataFrame([
        {
            "Accessory Name": n, "Unit Rate": r, "Unit": u, "Default Qty": d,
            "Scale By Sections": s, "Base Qty": b, "Qty Per Section": ps, "Qty Rule": rule,
        }
        for n, r, u, d, s, b, ps, rule in accessories
    ])
    df.to_excel(DATA_DIR / "accessory_master.xlsx", index=False)


def seed_additional_accessory_master() -> None:
    """Optional accessories — included only when customer/sales requests them."""
    items = [
        ("Compressor", 18000),
        ("Lightning Arrestor", 12000),
        ("Earthing kit", 12000),
        ("Adapters & Bracket", 20000),
        ("Guy Controller", 70000),
        ("Pneumatic Controller", 35000),
    ]
    df = pd.DataFrame([
        {"Accessory Name": n, "Unit Rate": r, "Unit": "Nos"}
        for n, r in items
    ])
    df.to_excel(DATA_DIR / "additional_accessory_master.xlsx", index=False)


def seed_packing_master() -> None:
    df = pd.DataFrame([
        {"Category": "Packing", "Rate": 2.5, "Rate Type": "percent",
         "Description": "Packing cost as % of material+accessory"},
        {"Category": "Production", "Rate": 3500, "Rate Type": "per_section",
         "Description": "Production cost per section"},
        {"Category": "Finishing", "Rate": 3.0, "Rate Type": "percent",
         "Description": "Finishing/painting cost"},
        {"Category": "Freight", "Rate": 1.5, "Rate Type": "percent",
         "Description": "Freight and logistics"},
    ])
    df.to_excel(DATA_DIR / "packing_master.xlsx", index=False)


def _parse_range(pipe_range: str) -> tuple[int, int]:
    parts = pipe_range.split("-")
    return int(parts[0]), int(parts[1])


def _gc_lc(sections: int, pipe_range: str, is_export: bool) -> float:
    if sections <= 1:
        return 0.0
    if is_export:
        return (sections - 1) * 76
    _, max_od = _parse_range(pipe_range)
    mult = 55 if max_od <= 120 else 60
    return (sections - 1) * mult


def seed_head_load_top_section() -> None:
    """Head load -> top section mapping for masts up to 21 m."""
    rows = [
        (20, 60, "0-20 Kg"),
        (30, 70, "30 Kg"),
        (40, 80, "40 Kg"),
        (50, 90, "50 Kg"),
        (60, 90, "60 Kg"),
        (70, 100, "70 Kg"),
        (80, 100, "80 Kg"),
        (90, 100, "90 Kg"),
        (100, 100, "100 Kg"),
        (110, 110, "110 Kg"),
        (120, 110, "120 Kg"),
        (130, 120, "130 Kg"),
        (140, 120, "140 Kg"),
        (150, 130, "150 Kg"),
        (160, 130, "160 Kg"),
        (170, 130, "170 Kg"),
        (180, 130, "180 Kg"),
    ]
    df = pd.DataFrame([
        {
            "Head Load Max (Kg)": hl,
            "Top Section OD (mm)": od,
            "Max EH (mm)": 21000,
            "Description": desc,
        }
        for hl, od, desc in rows
    ])
    df.to_excel(DATA_DIR / "head_load_top_section.xlsx", index=False)


def seed_historical_database(count: int = 208) -> None:
    """Generate historical designs with calculated engineering fields."""
    random.seed(42)
    np.random.seed(42)
    rows = []

    for i in range(count):
        sections = random.choice([3, 4, 5, 6, 7, 8])
        pipe_range = random.choice(PIPE_RANGES)
        min_od, max_od = _parse_range(pipe_range)
        is_export = random.random() < 0.12
        mast_type = "Export Mast" if is_export else random.choice(MAST_TYPES)

        base_plate = random.choice([40, 50, 60, 70, 80])
        top_space = random.choice([80, 80, 80, 60, 50, 40])
        lapp = random.choice([120, 130, 140, 150, 160])

        retracted_height = random.randint(800, 2200)
        gc_lc = _gc_lc(sections, pipe_range, is_export)
        section_length = retracted_height - base_plate - top_space - gc_lc
        if section_length < 200:
            section_length = 200 + random.randint(0, 100)
            retracted_height = int(section_length + base_plate + top_space + gc_lc)

        effective_length = section_length - lapp
        erected_height = effective_length * sections + top_space + base_plate
        head_load = round(random.uniform(5, 150), 1)
        wind_area = round(random.uniform(0.5, 8.0), 2)
        wind_speed = random.choice([100, 120, 150, 160, 180])

        # Estimate historical price from tube sizes
        tubes_in_range = [od for od in TUBE_PROGRESSION if min_od <= od <= max_od][:sections]
        tube_cost = sum(od * 85 for od in tubes_in_range)
        historical_price = round(tube_cost * 3.5 + random.uniform(15000, 45000), 2)

        rows.append({
            "Type": f"Type-{chr(65 + i % 26)}{i // 26 or ''}",
            "Base Plate": base_plate,
            "Top Space": top_space,
            "Sections": sections,
            "GC+LC Height": gc_lc,
            "Retracted Height": retracted_height,
            "Section Length": round(section_length, 2),
            "LAPP": lapp,
            "Effective Length": round(effective_length, 2),
            "Erected Height": round(erected_height, 2),
            "Pipe Size": pipe_range,
            "Pipe Range": pipe_range,
            "Head Load": head_load,
            "Wind Area": wind_area,
            "Wind Speed": wind_speed,
            "Guyed/Unguyed": random.choice(GUYED_TYPES),
            "Ground/Vehicle": random.choice(MOUNT_TYPES),
            "Mast Type": mast_type,
            "Historical Price": historical_price,
            "Mast Details": f"{sections}-section {mast_type}, {pipe_range} mm",
        })

    pd.DataFrame(rows).to_excel(DATA_DIR / "historical_database.xlsx", index=False)
    print(f"Generated {count} historical designs")


def main() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    seed_engineering_rules()
    seed_scoring_weights()
    seed_tube_progression()
    seed_tube_master()
    seed_component_master()
    seed_accessory_master()
    seed_additional_accessory_master()
    seed_packing_master()
    seed_head_load_top_section()
    seed_historical_database(208)
    print(f"All master data files created in {DATA_DIR}")


if __name__ == "__main__":
    main()
