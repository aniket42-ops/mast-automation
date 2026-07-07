"""
Excel cell reference constants and formula builders for linked workbook.
"""

from __future__ import annotations

CUST = {
    "eh": "Customer_Input!$B$4",
    "rh": "Customer_Input!$B$5",
    "hl": "Customer_Input!$B$6",
    "wa": "Customer_Input!$B$7",
    "ws": "Customer_Input!$B$8",
    "gu": "Customer_Input!$B$9",
    "gv": "Customer_Input!$B$10",
    "mt": "Customer_Input!$B$11",
}

# First row for optional additional accessories on Customer_Input (set at workbook build)
ADDITIONAL_ACC_CUST_START = 13

COST = {
    "material": "Costing!$B$4",
    "accessory": "Costing!$B$5",
    "additional_accessory": "Costing!$B$6",
    "cost_base": "Costing!$B$7",
    "subtotal": "Costing!$B$12",
    "pre_gst": "Costing!$B$14",
    "final_price": "Costing!$B$16",
}

HIST = {
    "id": "A",
    "type": "B",
    "base_plate": "C",
    "top_space": "D",
    "sections": "E",
    "retracted_height": "G",
    "lapp": "I",
    "erected_height": "K",
    "pipe_range": "M",
    "head_load": "N",
    "score": "V",
}

LOOKUP = {
    "match_index": "Lookup_Engine!$B$3",
    "match_score": "Lookup_Engine!$B$4",
    "selected_id": "Lookup_Engine!$B$5",
    "sections": "Lookup_Engine!$B$6",
    "base_plate": "Lookup_Engine!$B$7",
    "top_space": "Lookup_Engine!$B$8",
    "lapp": "Lookup_Engine!$B$9",
    "pipe_range": "Lookup_Engine!$B$10",
    "hist_eh": "Lookup_Engine!$B$11",
    "hist_rh": "Lookup_Engine!$B$12",
    "hist_hl": "Lookup_Engine!$B$13",
    "hist_type": "Lookup_Engine!$B$14",
    "pipe_min_od": "Lookup_Engine!$B$15",
    "pipe_max_od": "Lookup_Engine!$B$16",
}

DESIGN = {
    "sections": "Design_Calculator!$B$5",
    "top_section": "Design_Calculator!$B$6",
    "planned_max_od": "Design_Calculator!$B$7",
    "rh": "Design_Calculator!$B$8",
    "base_plate": "Design_Calculator!$B$9",
    "top_space": "Design_Calculator!$B$10",
    "gc_mult": "Design_Calculator!$B$11",
    "gc_lc": "Design_Calculator!$B$12",
    "lapp": "Design_Calculator!$B$13",
    "section_length": "Design_Calculator!$B$14",
    "effective_length": "Design_Calculator!$B$15",
    "erected_height": "Design_Calculator!$B$16",
}

MAX_SECTIONS = 16


def get_per_section_components_from_db(db) -> list[tuple[str, float]]:
    """Load per-section component names and qty multipliers from component_master."""
    seen: dict[str, float] = {}
    for comp in db.get_components():
        if int(comp.get("applies_per_section") or 0):
            name = str(comp["component_name"])
            mult = float(comp.get("quantity_multiplier") or 1)
            if name not in seen:
                seen[name] = mult
    order = [
        "Piston", "Guide Collar", "Guide Key", "Duster", "Rubber Washer",
        "Locking Collar", "Thumb Screw", "SS Ring", "Retainer Plate",
    ]
    result = [(n, seen[n]) for n in order if n in seen]
    for n, m in seen.items():
        if n not in order:
            result.append((n, m))
    return result


def additional_accessory_cust_cell(row: int) -> str:
    return f"Customer_Input!$B${row}"


def rows_per_section(db) -> int:
    return 1 + len(get_per_section_components_from_db(db))

# Engineering_Rules value column (row 3 = first rule)
RULE = {
    "top_space_default": "Engineering_Rules!$C$3",
    "top_space_minimum": "Engineering_Rules!$C$4",
    "gc_lc_od_threshold": "Engineering_Rules!$C$5",
    "gc_lc_small": "Engineering_Rules!$C$6",
    "gc_lc_large": "Engineering_Rules!$C$7",
    "gc_lc_export": "Engineering_Rules!$C$8",
    "margin_pct": "Engineering_Rules!$C$9",
    "gst_pct": "Engineering_Rules!$C$10",
    "head_load_max_eh": "Engineering_Rules!$C$11",
}


def head_load_top_section_formula(
    hl_cell: str,
    eh_cell: str,
    max_eh_cell: str,
    table_rows: list[dict],
) -> str:
    """
    IFS formula matching Python head-load top section lookup.

    Uses smallest head_load_max threshold that is >= customer head load.
    """
    sorted_rows = sorted(table_rows, key=lambda r: float(r["head_load_max"]))
    parts: list[str] = []
    for row in sorted_rows:
        hl_max = int(float(row["head_load_max"]))
        top_od = int(float(row["top_section_od"]))
        parts.append(f"{hl_cell}<={hl_max}")
        parts.append(str(top_od))
    last_od = int(float(sorted_rows[-1]["top_section_od"]))
    parts.append("TRUE")
    parts.append(str(last_od))
    return f'=IF({eh_cell}<={max_eh_cell},IFS({",".join(parts)}),"")'


def planned_max_tube_od_formula(
    top_section_cell: str,
    sections_cell: str,
    fallback_max_cell: str,
    prog_last_row: int = 16,
) -> str:
    """Largest tube OD in planned sequence (for GC+LC when using head-load table)."""
    return (
        f'=IF({top_section_cell}<>"",'
        f"IFERROR(INDEX(Tube_Progression!$B$2:$B${prog_last_row},"
        f"MATCH({top_section_cell},Tube_Progression!$B$2:$B${prog_last_row},0)"
        f"+{sections_cell}-1),{fallback_max_cell}),{fallback_max_cell})"
    )


def hist_range(col: str, first_row: int, last_row: int) -> str:
    return f"Historical_DB!${col}${first_row}:${col}${last_row}"


def hist_score_row_formula(row: int) -> str:
    """Score for one historical row."""
    return (
        f"=ABS(Historical_DB!K{row}-{CUST['eh']})"
        f"+ABS(Historical_DB!N{row}-{CUST['hl']})"
        f"+ABS(Historical_DB!G{row}-{CUST['rh']})"
    )


def hist_index_formula(first_row: int, last_row: int) -> str:
    scores = hist_range(HIST["score"], first_row, last_row)
    return f"=MATCH(MIN({scores}),{scores},0)"


def hist_lookup(col: str, index_cell: str, first_row: int, last_row: int) -> str:
    col_range = hist_range(col, first_row, last_row)
    return f"=IFERROR(INDEX({col_range},{index_cell}),\"\")"


def pipe_min_formula(pipe_cell: str) -> str:
    return (
        f'=IF(ISNUMBER(FIND("-",{pipe_cell})),'
        f"VALUE(LEFT({pipe_cell},FIND(\"-\",{pipe_cell})-1)),"
        f"VALUE({pipe_cell}))"
    )


def pipe_max_formula(pipe_cell: str) -> str:
    return (
        f'=IF(ISNUMBER(FIND("-",{pipe_cell})),'
        f'VALUE(TRIM(RIGHT(SUBSTITUTE({pipe_cell},"-",REPT(" ",99)),99))),'
        f"VALUE({pipe_cell}))"
    )


def gc_multiplier_formula(
    max_od_cell: str,
    threshold_cell: str,
    small_cell: str,
    large_cell: str,
    export_cell: str,
) -> str:
    return (
        f'=IF(OR(ISNUMBER(SEARCH("export",LOWER({CUST["mt"]}))),'
        f'ISNUMBER(SEARCH("export",LOWER({LOOKUP["hist_type"]})))),'
        f"{export_cell},"
        f"IF({max_od_cell}<={threshold_cell},{small_cell},{large_cell}))"
    )
