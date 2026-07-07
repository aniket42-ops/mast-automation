"""
Excel workbook generator — fully linked live workbook.

Change values on Customer_Input and every sheet recalculates:
  Historical match -> Design -> Tubes -> BOM -> Costing -> Quotation
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

from database import Database
from excel_formulas import (
    ADDITIONAL_ACC_CUST_START,
    COST,
    CUST,
    DESIGN,
    HIST,
    LOOKUP,
    MAX_SECTIONS,
    additional_accessory_cust_cell,
    get_per_section_components_from_db,
    rows_per_section,
    RULE,
    gc_multiplier_formula,
    head_load_top_section_formula,
    hist_index_formula,
    hist_lookup,
    hist_score_row_formula,
    pipe_max_formula,
    pipe_min_formula,
    planned_max_tube_od_formula,
)
from models import (
    BOMLineItem,
    CostBreakdown,
    CustomerInput,
    DesignCalculation,
    HistoricalDesign,
)


class ExcelGenerator:
    """Generates a fully formula-linked Excel engineering workbook."""

    HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
    INPUT_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    FORMULA_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

    HIST_FIRST = 2

    def __init__(self, db: Database) -> None:
        self._db = db
        self._hist_last = self.HIST_FIRST
        self._prog_last = 2 + len(db.get_tube_progression())
        self._add_acc_cust_rows: dict[str, int] = {}

    def _head_load_formula(self) -> str:
        rows = self._db.get_head_load_top_section_table()
        if not rows:
            return '=""'
        return head_load_top_section_formula(
            CUST["hl"], CUST["eh"], RULE["head_load_max_eh"], rows
        )

    def generate(
        self,
        customer: CustomerInput,
        historical: HistoricalDesign,
        design: DesignCalculation,
        bom: list[BOMLineItem],
        cost: CostBreakdown,
        tech_spec: dict[str, Any],
        quotation: dict[str, Any],
        output_path: Path | str,
    ) -> Path:
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)

        if not self._db.get_head_load_top_section_table():
            self._db.import_all_from_excel()

        wb = Workbook()
        wb.remove(wb.active)

        # Order matters — downstream sheets reference upstream formulas
        self._write_customer_input(wb, customer)
        self._write_engineering_rules(wb)
        self._write_rates(wb)
        self._write_packing_master(wb)
        self._write_head_load_top_section(wb)
        self._write_tube_progression(wb)
        self._write_historical_db(wb)
        self._write_lookup_engine(wb)
        self._write_design_calculator(wb)
        self._write_tube_master(wb)
        self._write_component_master(wb)
        self._write_accessory_master(wb)
        self._write_additional_accessory_master(wb)
        self._write_tube_generator(wb)
        self._write_bom_generator(wb)
        self._write_costing(wb)
        self._write_technical_spec(wb)
        self._write_quotation(wb, quotation)
        self._define_names(wb)
        try:
            wb.calculation.fullCalcOnLoad = True
        except Exception:
            pass
        wb.save(output_path)
        return output_path

    # ------------------------------------------------------------------ helpers

    def _style_header(self, ws, row: int, cols: int) -> None:
        for c in range(1, cols + 1):
            cell = ws.cell(row=row, column=c)
            cell.fill = self.HEADER_FILL
            cell.font = self.HEADER_FONT

    def _formula_cell(self, ws, row: int, col: int, formula: str):
        cell = ws.cell(row=row, column=col, value=formula)
        cell.fill = self.FORMULA_FILL
        return cell

    def _input_cell(self, ws, row: int, col: int, value):
        cell = ws.cell(row=row, column=col, value=value)
        cell.fill = self.INPUT_FILL
        return cell

    def _auto_width(self, ws) -> None:
        for col in ws.columns:
            letter = col[0].column_letter
            width = min(max(len(str(c.value or "")) for c in col) + 3, 12)
            ws.column_dimensions[letter].width = min(width, 55)

    @property
    def _hist_scores(self) -> str:
        return f"Historical_DB!${HIST['score']}${self.HIST_FIRST}:${HIST['score']}${self._hist_last}"

    @property
    def _match_idx(self) -> str:
        return LOOKUP["match_index"]

    # ------------------------------------------------------------------ sheets

    def _write_customer_input(self, wb: Workbook, customer: CustomerInput) -> None:
        ws = wb.create_sheet("Customer_Input", 0)
        ws["A1"] = "CUSTOMER INPUT — Edit yellow cells to recalculate entire workbook"
        ws["A1"].font = Font(bold=True, size=13)
        ws["A2"] = "All other sheets update automatically when you change values below."
        fields = [
            ("Erected Height (mm)", customer.erected_height),
            ("Retracted Height (mm)", customer.retracted_height),
            ("Head Load (kg)", customer.head_load),
            ("Wind Area (sq.m)", customer.wind_area),
            ("Wind Speed (km/h)", customer.wind_speed),
            ("Guyed / Unguyed", customer.guyed_unguyed),
            ("Mount Type (Ground/Vehicle)", customer.ground_vehicle),
            ("Mast Type", customer.mast_type),
        ]
        ws.cell(row=3, column=1, value="Parameter")
        ws.cell(row=3, column=2, value="Value")
        self._style_header(ws, 3, 2)
        for i, (label, val) in enumerate(fields, start=4):
            ws.cell(row=i, column=1, value=label)
            self._input_cell(ws, i, 2, val)

        add_row = ADDITIONAL_ACC_CUST_START
        ws.cell(row=add_row - 1, column=1, value="ADDITIONAL ACCESSORIES (Optional — enter 1 to include)")
        ws.cell(row=add_row - 1, column=1).font = Font(bold=True, size=11)
        self._add_acc_cust_rows = {}
        for acc in self._db.get_additional_accessories():
            name = str(acc["accessory_name"])
            qty = customer.additional_accessories.get(name, 0)
            ws.cell(row=add_row, column=1, value=name)
            self._input_cell(ws, add_row, 2, qty)
            self._add_acc_cust_rows[name] = add_row
            add_row += 1

        self._auto_width(ws)

    def _write_engineering_rules(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Engineering_Rules")
        ws["A1"] = "ENGINEERING RULES (from master — edit to change calculations)"
        ws["A1"].font = Font(bold=True, size=12)
        rules = [
            ("top_space_default", "Top Space Default (mm)"),
            ("top_space_minimum", "Top Space Minimum (mm)"),
            ("gc_lc_od_threshold", "GC+LC OD Threshold (mm)"),
            ("gc_lc_multiplier_small_od", "GC+LC Multiplier (OD ≤ threshold)"),
            ("gc_lc_multiplier_large_od", "GC+LC Multiplier (OD > threshold)"),
            ("gc_lc_export_multiplier", "GC+LC Export Multiplier"),
            ("margin_percent", "Margin %"),
            ("gst_percent", "GST %"),
            ("head_load_top_section_max_eh_mm", "Head Load Table Max EH (mm) — 21 m"),
        ]
        ws.append(["Rule Key", "Description", "Value"])
        self._style_header(ws, 2, 3)
        for i, (key, desc) in enumerate(rules, start=3):
            ws.cell(row=i, column=1, value=key)
            ws.cell(row=i, column=2, value=desc)
            try:
                ws.cell(row=i, column=3, value=self._db.get_rule(key))
            except KeyError:
                ws.cell(row=i, column=3, value=0)
        self._auto_width(ws)

    def _write_rates(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Rates")
        ws["A1"] = "RATES (linked to Engineering_Rules)"
        ws["A1"].font = Font(bold=True, size=12)
        ws["A3"] = "Rate"
        ws["B3"] = "Value"
        self._style_header(ws, 3, 2)
        ws["A4"] = "Margin %"
        self._formula_cell(ws, 4, 2, f"={RULE['margin_pct']}")
        ws["A5"] = "GST %"
        self._formula_cell(ws, 5, 2, f"={RULE['gst_pct']}")
        self._auto_width(ws)

    def _write_packing_master(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Packing_Master")
        ws.append(["Category", "Rate", "Rate Type", "Description"])
        self._style_header(ws, 1, 4)
        for cat in ("Packing", "Production", "Finishing", "Freight"):
            r = self._db.get_packing_rates().get(cat, {})
            ws.append([cat, r.get("rate", 0), r.get("rate_type", ""), r.get("description", "")])
        self._auto_width(ws)

    def _write_head_load_top_section(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Head_Load_Top_Section")
        ws["A1"] = "HEAD LOAD -> TOP SECTION (Upto 21 m Mast)"
        ws["A1"].font = Font(bold=True, size=12)
        ws["A2"] = "Used by IFS lookup — smallest Head Load Max >= customer head load"
        ws.cell(row=3, column=1, value="Head Load Max (Kg)")
        ws.cell(row=3, column=2, value="Top Section OD (mm)")
        ws.cell(row=3, column=3, value="Max EH (mm)")
        ws.cell(row=3, column=4, value="Description")
        self._style_header(ws, 3, 4)
        for i, row in enumerate(self._db.get_head_load_top_section_table(), start=4):
            ws.cell(row=i, column=1, value=row["head_load_max"])
            ws.cell(row=i, column=2, value=row["top_section_od"])
            ws.cell(row=i, column=3, value=row["max_eh_mm"])
            ws.cell(row=i, column=4, value=row.get("description", ""))
        self._auto_width(ws)

    def _write_tube_progression(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Tube_Progression")
        ws.append(["Sequence", "OD (mm)", "In Range", "Seq In Range"])
        self._style_header(ws, 1, 4)
        for i, od in enumerate(self._db.get_tube_progression(), start=2):
            row = i
            ws.cell(row=row, column=1, value=i - 1)
            ws.cell(row=row, column=2, value=od)
            self._formula_cell(
                ws, row, 3,
                f"=IF(AND(B{row}>={LOOKUP['pipe_min_od']},B{row}<={LOOKUP['pipe_max_od']}),1,0)",
            )
            self._formula_cell(
                ws, row, 4,
                f'=IF(C{row}=0,"",SUM($C$2:C{row}))',
            )
        self._auto_width(ws)

    def _write_historical_db(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Historical_DB")
        records = self._db.get_all_historical_designs()
        if not records:
            return
        df = pd.DataFrame(records)
        cols = list(df.columns)
        cols.append("match_score")
        ws.append(cols)
        self._style_header(ws, 1, len(cols))
        score_col = len(cols)
        for r, row in enumerate(df.itertuples(index=False), start=2):
            for c, val in enumerate(row, start=1):
                ws.cell(row=r, column=c, value=val)
            self._formula_cell(ws, r, score_col, hist_score_row_formula(r))
            self._hist_last = r
        ws.cell(row=1, column=score_col, value="match_score")
        self._auto_width(ws)

    def _write_lookup_engine(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Lookup_Engine")
        ws["A1"] = "LOOKUP ENGINE — Auto-selects best historical design"
        ws["A1"].font = Font(bold=True, size=12)
        ws["A2"] = "Score = ABS(EH diff) + ABS(Head Load diff) + ABS(RH diff)"
        ws["A3"] = "Match Index"
        self._formula_cell(ws, 3, 2, hist_index_formula(self.HIST_FIRST, self._hist_last))

        idx = self._match_idx
        fr = self.HIST_FIRST

        fields = [
            (4, "Match Score", f"=INDEX({self._hist_scores},{idx})"),
            (5, "Selected Design ID", hist_lookup(HIST["id"], idx, fr, self._hist_last)),
            (6, "Sections", hist_lookup(HIST["sections"], idx, fr, self._hist_last)),
            (7, "Base Plate (mm)", hist_lookup(HIST["base_plate"], idx, fr, self._hist_last)),
            (8, "Top Space (mm)", hist_lookup(HIST["top_space"], idx, fr, self._hist_last)),
            (9, "LAPP (mm)", hist_lookup(HIST["lapp"], idx, fr, self._hist_last)),
            (10, "Pipe Range", hist_lookup(HIST["pipe_range"], idx, fr, self._hist_last)),
            (11, "Historical EH (mm)", hist_lookup(HIST["erected_height"], idx, fr, self._hist_last)),
            (12, "Historical RH (mm)", hist_lookup(HIST["retracted_height"], idx, fr, self._hist_last)),
            (13, "Historical Head Load (kg)", hist_lookup(HIST["head_load"], idx, fr, self._hist_last)),
            (14, "Historical Type", hist_lookup(HIST["type"], idx, fr, self._hist_last)),
        ]
        for row, label, formula in fields:
            ws.cell(row=row, column=1, value=label)
            self._formula_cell(ws, row, 2, formula)

        ws["A15"] = "Pipe Min OD (mm)"
        self._formula_cell(ws, 15, 2, pipe_min_formula(LOOKUP["pipe_range"]))
        ws["A16"] = "Pipe Max OD (mm)"
        self._formula_cell(ws, 16, 2, pipe_max_formula(LOOKUP["pipe_range"]))

        # Comparison table
        ws["A18"] = "Criterion"
        ws["B18"] = "Customer"
        ws["C18"] = "Historical"
        ws["D18"] = "|Difference|"
        self._style_header(ws, 18, 4)
        criteria = [
            (19, "Erected Height", CUST["eh"], LOOKUP["hist_eh"]),
            (20, "Retracted Height", CUST["rh"], LOOKUP["hist_rh"]),
            (21, "Head Load", CUST["hl"], LOOKUP["hist_hl"]),
        ]
        for row, label, cust, hist in criteria:
            ws.cell(row=row, column=1, value=label)
            self._formula_cell(ws, row, 2, f"={cust}")
            self._formula_cell(ws, row, 3, f"={hist}")
            self._formula_cell(ws, row, 4, f"=ABS(B{row}-C{row})")
        ws["A22"] = "Total Score"
        self._formula_cell(ws, 22, 2, "=SUM(D19:D21)")
        self._auto_width(ws)

    def _write_design_calculator(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Design_Calculator")
        ws["A1"] = "DESIGN CALCULATOR — Live formulas"
        ws["A1"].font = Font(bold=True, size=14)
        self._formula_cell(
            ws, 2, 1,
            '="Matched Historical Design ID: "&' + LOOKUP["selected_id"],
        )

        ws.cell(row=4, column=1, value="Parameter")
        ws.cell(row=4, column=2, value="Value")
        ws.cell(row=4, column=3, value="Formula / Source")
        self._style_header(ws, 4, 3)

        hl_formula = self._head_load_formula()
        rows = [
            (5, "Sections", f"={LOOKUP['sections']}", "Lookup_Engine — best historical match"),
            (6, "Assumed Top Section (mm)", hl_formula, "Head_Load_Top_Section (EH <= 21 m)"),
            (
                7, "Planned Max Tube OD (mm)",
                planned_max_tube_od_formula(
                    "B6", "B5", LOOKUP["pipe_max_od"], self._prog_last
                ),
                "Top section + sections in progression, else historical max",
            ),
            (8, "Retracted Height RH (mm)", f"={CUST['rh']}", "Customer_Input"),
            (9, "Base Plate (mm)", f"={LOOKUP['base_plate']}", "Lookup_Engine"),
            (10, "Top Space (mm)", f"={LOOKUP['top_space']}", "Lookup_Engine"),
            (
                11, "GC+LC Multiplier",
                gc_multiplier_formula(
                    "B7",
                    RULE["gc_lc_od_threshold"],
                    RULE["gc_lc_small"],
                    RULE["gc_lc_large"],
                    RULE["gc_lc_export"],
                ),
                "engineering_rules — uses planned max tube OD",
            ),
            (12, "GC+LC Height (mm)", "=(B5-1)*B11", "(Sections - 1) × Multiplier"),
            (13, "LAPP (mm)", f"={LOOKUP['lapp']}", "Lookup_Engine"),
            (14, "Section Length (mm)", "=B8-B9-B10-B12", "RH - Base Plate - Top Space - GC+LC"),
            (15, "Effective Length (mm)", "=B14-B13", "Section Length - LAPP"),
            (16, "Erected Height EH (mm)", "=B15*B5+B10+B9", "Eff Length × Sections + Top Space + Base Plate"),
        ]
        for row, param, formula, desc in rows:
            ws.cell(row=row, column=1, value=param)
            self._formula_cell(ws, row, 2, formula)
            ws.cell(row=row, column=3, value=desc)
        self._auto_width(ws)

    def _write_tube_master(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Tube_Master")
        ws.append(["OD", "ID", "Area mm2", "Weight kg/m", "Rate Factor", "Tube Rate"])
        self._style_header(ws, 1, 6)
        for t in self._db.get_tube_master():
            ws.append([
                t["od"], t.get("inner_diameter"), t.get("area_mm2"),
                t["weight"], t.get("rate_factor"), t["tube_rate"],
            ])
        self._auto_width(ws)

    def _write_component_master(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Component_Master")
        comps = self._db.get_components()
        if not comps:
            return
        cols = list(comps[0].keys())
        ws.append(cols)
        self._style_header(ws, 1, len(cols))
        for c in comps:
            ws.append([c[k] for k in cols])
        self._auto_width(ws)

    def _write_accessory_master(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Accessory_Master")
        ws.append([
            "Accessory Name", "Unit Rate", "Unit", "Default Qty",
            "Scale By Sections", "Base Qty", "Qty Per Section", "Qty Rule",
        ])
        self._style_header(ws, 1, 8)
        for a in self._db.get_accessories():
            ws.append([
                a["accessory_name"], a["unit_rate"], a["unit"], a["default_qty"],
                a.get("scale_by_sections", 0), a.get("base_qty", 0),
                a.get("qty_per_section", 0), a.get("qty_rule", "fixed"),
            ])
        self._auto_width(ws)

    def _write_additional_accessory_master(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Additional_Accessory_Master")
        ws.append(["Accessory Name", "Unit Rate", "Unit"])
        self._style_header(ws, 1, 3)
        for a in self._db.get_additional_accessories():
            ws.append([a["accessory_name"], a["unit_rate"], a.get("unit", "Nos")])
        self._auto_width(ws)

    def _write_tube_generator(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Tube_Generator")
        ws["A1"] = "TUBE GENERATOR — Head load top section (<=21 m) or pipe range"
        ws["A1"].font = Font(bold=True, size=12)
        ws["A3"] = "Historical Pipe Range"
        self._formula_cell(ws, 3, 2, f"={LOOKUP['pipe_range']}")
        ws["A4"] = "Sections"
        self._formula_cell(ws, 4, 2, f"={DESIGN['sections']}")
        ws["A5"] = "Customer Head Load (kg)"
        self._formula_cell(ws, 5, 2, f"={CUST['hl']}")
        ws["A6"] = "Customer EH (mm)"
        self._formula_cell(ws, 6, 2, f"={CUST['eh']}")
        ws["A7"] = "Assumed Top Section (mm)"
        self._formula_cell(ws, 7, 2, f"={DESIGN['top_section']}")
        ws["A8"] = "Effective Pipe Range"
        self._formula_cell(
            ws, 8, 2,
            f'=IF(B7<>"",B7&"-"&INDEX(B11:B{10 + MAX_SECTIONS},B4),{LOOKUP["pipe_range"]})',
        )
        ws["A9"] = "Planning Method"
        self._formula_cell(
            ws, 9, 2,
            f'=IF(B7<>"","Head Load Table (<=21 m)","Historical Pipe Range")',
        )

        ws.cell(row=10, column=1, value="Section")
        ws.cell(row=10, column=2, value="OD (mm)")
        ws.cell(row=10, column=3, value="Effective Length (mm)")
        self._style_header(ws, 10, 3)

        plr = self._prog_last
        for s in range(1, MAX_SECTIONS + 1):
            row = 10 + s
            ws.cell(row=row, column=1, value=s)
            self._formula_cell(
                ws, row, 2,
                f'=IF(A{row}<={DESIGN["sections"]},'
                f'IF($B$7<>"",'
                f'IFERROR(INDEX(Tube_Progression!$B$2:$B${plr},'
                f'MATCH($B$7,Tube_Progression!$B$2:$B${plr},0)+A{row}-1),""),'
                f'IFERROR(INDEX(Tube_Progression!$B$2:$B${plr},'
                f'MATCH(A{row},Tube_Progression!$D$2:$D${plr},0)),"")),"")',
            )
            self._formula_cell(ws, row, 3, f"={DESIGN['effective_length']}")
        self._auto_width(ws)

    def _write_bom_generator(self, wb: Workbook) -> None:
        ws = wb.create_sheet("BOM_Generator")
        ws["A1"] = "BOM GENERATOR — Recalculates from tubes, masters & section count"
        ws["A1"].font = Font(bold=True, size=12)
        headers = [
            "Category", "Component", "Specification", "Quantity", "Unit",
            "Unit Rate", "Amount", "Section", "OD (mm)",
        ]
        ws.append(headers)
        self._style_header(ws, 2, len(headers))

        row = 3
        for s in range(1, MAX_SECTIONS + 1):
            tg_row = 10 + s
            tube_bom_row = row
            od_ref = f"Tube_Generator!B{tg_row}"
            active = f"$H{tube_bom_row}<={DESIGN['sections']}"

            ws.cell(row=row, column=8, value=s)
            self._formula_cell(ws, row, 9, f"={od_ref}")
            self._formula_cell(ws, row, 1, f'=IF({active},"Material","")')
            self._formula_cell(ws, row, 2, f'=IF({active},"Tube Section "&$H{row},"")')
            self._formula_cell(ws, row, 3, f'=IF({active},"OD "&$I{row}&" mm","")')
            self._formula_cell(ws, row, 4, f"=IF({active},1,0)")
            ws.cell(row=row, column=5, value="Nos")
            self._formula_cell(
                ws, row, 6,
                f"=IF({active},IFERROR(VLOOKUP($I{row},Tube_Master!$A$2:$F$30,4,FALSE),0)*"
                f"{DESIGN['effective_length']}/1000*"
                f"IFERROR(VLOOKUP($I{row},Tube_Master!$A$2:$F$30,6,FALSE),0),0)",
            )
            self._formula_cell(ws, row, 7, f"=IF({active},F{row},0)")
            row += 1

            for comp_name, qty_mult in get_per_section_components_from_db(self._db):
                ws.cell(row=row, column=8, value=s)
                self._formula_cell(ws, row, 9, f"=$I${tube_bom_row}")
                od_cell = f"$I{row}"
                act = f"$H{row}<={DESIGN['sections']}"
                self._formula_cell(ws, row, 1, f'=IF({act},"Material","")')
                self._formula_cell(ws, row, 2, f'=IF({act},"{comp_name}","")')
                self._formula_cell(
                    ws, row, 3,
                    f'=IF({act},"For OD "&{od_cell}&" mm - Section "&$H{row},"")',
                )
                self._formula_cell(ws, row, 4, f"=IF({act},{qty_mult},0)")
                ws.cell(row=row, column=5, value="Nos")
                self._formula_cell(
                    ws, row, 6,
                    f'=IF({act},IFERROR(SUMIFS(Component_Master!$E$2:$E$500,'
                    f'Component_Master!$B$2:$B$500,"{comp_name}",'
                    f"Component_Master!$C$2:$C$500,{od_cell}),0),0)",
                )
                self._formula_cell(ws, row, 7, f"=D{row}*F{row}")
                row += 1

        # Accessories — qty formulas from Accessory_Master rules
        accs = self._db.get_accessories()
        for acc_row, acc in enumerate(accs, start=2):
            name = str(acc["accessory_name"])
            rule = str(acc.get("qty_rule") or "fixed").lower()
            ws.cell(row=row, column=1, value="Accessory")
            ws.cell(row=row, column=2, value=name)
            ws.cell(row=row, column=3, value="Mast accessory")
            if rule == "base_plus_per_section":
                self._formula_cell(
                    ws, row, 4,
                    f"=Accessory_Master!F{acc_row}+{DESIGN['sections']}*Accessory_Master!G{acc_row}",
                )
            elif rule == "per_section" or int(acc.get("scale_by_sections") or 0):
                self._formula_cell(
                    ws, row, 4,
                    f"={DESIGN['sections']}*Accessory_Master!D{acc_row}",
                )
            else:
                self._formula_cell(ws, row, 4, f"=Accessory_Master!D{acc_row}")
            ws.cell(row=row, column=5, value=acc.get("unit", "Nos"))
            ws.cell(row=row, column=6, value=acc["unit_rate"])
            self._formula_cell(ws, row, 7, f"=D{row}*F{row}")
            row += 1

        # Optional additional accessories — qty from Customer_Input selection
        add_accs = self._db.get_additional_accessories()
        for acc_idx, acc in enumerate(add_accs, start=2):
            name = str(acc["accessory_name"])
            cust_row = self._add_acc_cust_rows.get(name, ADDITIONAL_ACC_CUST_START + acc_idx - 2)
            cust_cell = additional_accessory_cust_cell(cust_row)
            ws.cell(row=row, column=2, value=name)
            ws.cell(row=row, column=3, value="Optional — customer requested")
            self._formula_cell(ws, row, 4, f"={cust_cell}")
            ws.cell(row=row, column=5, value=acc.get("unit", "Nos"))
            self._formula_cell(
                ws, row, 6,
                f"=Additional_Accessory_Master!B{acc_idx}",
            )
            self._formula_cell(
                ws, row, 1,
                f'=IF({cust_cell}>0,"Additional Accessory","")',
            )
            self._formula_cell(ws, row, 7, f"=IF({cust_cell}>0,D{row}*F{row},0)")
            row += 1

        self._bom_last_row = row - 1
        ws.cell(row=row, column=6, value="TOTAL")
        self._formula_cell(ws, row, 7, f"=SUM(G3:G{self._bom_last_row})")
        self._auto_width(ws)

    def _write_costing(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Costing")
        ws["A1"] = "COSTING — Live from BOM + master rates"
        ws["A1"].font = Font(bold=True, size=12)
        ws.cell(row=3, column=1, value="Cost Head")
        ws.cell(row=3, column=2, value="Amount (INR)")
        ws.cell(row=3, column=3, value="Formula")
        self._style_header(ws, 3, 3)

        bom = f"BOM_Generator!$G$3:$G${self._bom_last_row}"
        sections = DESIGN["sections"]

        rows = [
            (4, "Material Cost", f'=SUMIF(BOM_Generator!$A$3:$A${self._bom_last_row},"Material",BOM_Generator!$G$3:$G${self._bom_last_row})', "SUM material lines"),
            (5, "Basic Accessory Cost", f'=SUMIF(BOM_Generator!$A$3:$A${self._bom_last_row},"Accessory",BOM_Generator!$G$3:$G${self._bom_last_row})', "SUM standard accessory lines"),
            (6, "Additional Accessory Cost", f'=SUMIF(BOM_Generator!$A$3:$A${self._bom_last_row},"Additional Accessory",BOM_Generator!$G$3:$G${self._bom_last_row})', "SUM optional accessories (customer selected)"),
            (7, "Cost Base", "=B4+B5+B6", "Material + Basic + Additional accessories"),
            (8, "Packing", "=B7*Packing_Master!B2/100", "(Cost base) × Packing %"),
            (9, "Production", f"=Packing_Master!B3*{sections}", "Production rate × Sections"),
            (10, "Finishing", "=B7*Packing_Master!B4/100", "(Cost base) × Finishing %"),
            (11, "Freight", "=B7*Packing_Master!B5/100", "(Cost base) × Freight %"),
            (12, "Subtotal", "=B4+B5+B6+B8+B9+B10+B11", "All cost heads"),
            (13, "Margin", "=B12*Rates!B4/100", "Subtotal × Margin %"),
            (14, "Pre-GST Total", "=B12+B13", "Subtotal + Margin"),
            (15, "GST", "=B14*Rates!B5/100", "Pre-GST × GST %"),
            (16, "FINAL SELLING PRICE", "=B14+B15", "Pre-GST + GST"),
        ]
        for r, label, formula, desc in rows:
            ws.cell(row=r, column=1, value=label)
            cell = self._formula_cell(ws, r, 2, formula)
            cell.number_format = "#,##0.00"
            ws.cell(row=r, column=3, value=desc)
            if "FINAL" in label:
                cell.font = Font(bold=True, size=12)
        self._auto_width(ws)

    def _write_technical_spec(self, wb: Workbook) -> None:
        ws = wb.create_sheet("Technical_Specification")
        ws.merge_cells("A1:C1")
        ws["A1"] = "Technical Specification"
        ws["A1"].font = Font(bold=True, size=14)
        ws["A1"].alignment = Alignment(horizontal="center")

        ws.merge_cells("A2:C2")
        ws["A2"] = (
            f'=CONCATENATE("Pneumatic Telescopic Mast ",'
            f'TEXT({CUST["eh"]}/1000,"0.0#"),"M -",'
            f'INT({CUST["hl"]})," Kg, RH ",'
            f'TEXT({CUST["rh"]}/1000,"0.0#"),"M")'
        )
        ws["A2"].font = Font(bold=True, size=11)
        ws["A2"].alignment = Alignment(horizontal="center")

        ws.merge_cells("A3:C3")
        ws["A3"] = (
            f'=CONCATENATE("Model No.: PP",INT({CUST["hl"]}),"P-",'
            f'TEXT({CUST["eh"]}/1000,"0.0#"),"-",'
            f'TEXT({CUST["rh"]}/1000,"0.0#"),"M-",'
            f'TEXT({DESIGN["sections"]},"00"),"")'
        )
        ws["A3"].font = Font(bold=True, size=10)
        ws["A3"].alignment = Alignment(horizontal="center")

        headers = ["S.No", "Parameter", "Specification"]
        for col, h in enumerate(headers, start=1):
            ws.cell(row=5, column=col, value=h)
        self._style_header(ws, 5, 3)

        weight_formula = (
            f'=ROUND(SUMPRODUCT((Tube_Generator!$B$11:$B$26<>"")*'
            f'IFERROR(VLOOKUP(Tube_Generator!$B$11:$B$26,Tube_Master!$A$2:$F$30,4,FALSE),0)*'
            f'{DESIGN["effective_length"]}/1000),0)&" Kg Approx."'
        )
        survival_formula = f'=MAX(120,{CUST["ws"]}*2)&" kmph"'

        spec_rows = [
            (1, "Type of Mast", "Pneumatic – Guyed / Un-Guyed"),
            (2, "Erected height", f'=TEXT({CUST["eh"]}/1000,"0.0#")&" M (Min.)"'),
            (3, "Retracted height", f'=TEXT({CUST["rh"]}/1000,"0.0#")&" M (Max.)"'),
            (4, "Head Load (Balanced)", f'=INT({CUST["hl"]})&" Kgs (Max.)"'),
            (5, "No. of Sections", f'={DESIGN["sections"]}'),
            (6, "Wind Area of Antenna", f'={CUST["wa"]}&" Sq. Mtr. (Max.)"'),
            (7, "Operational - Wind Speed", f'=INT({CUST["ws"]})&" Kmph"'),
            (8, "Survival - Wind Speed", survival_formula),
            (9, "Sway (Operating Wind Speed)", "<2° (Guyed) 5.6° (UnGuyed)"),
            (10, "Mast Material", "Al. Alloy – 6063-T6"),
            (
                11,
                "Finish",
                "Pipe Surface Anodized (Champagne Colour), Base Pipe & other Parts are "
                "PU Painted AMS-STD-595-COLOR # 30277 MATE",
            ),
            (12, "Guy Rope (3 Peg System)", f'=IF(OR({CUST["gv"]}="Vehicle",{CUST["gv"]}="Trailer"),'
             '"Self-Supported, Base Pipe Fix with Vehicle",IF({CUST["gu"]}="Guyed",'
             '"Guyed 3 Peg System","Self-Supported, Unguyed Configuration"))'),
            (13, "Application", f'=CONCATENATE({CUST["gv"]}," mounted, ",{CUST["gu"]})'),
            (14, "Type of Operation", "Pneumatic – Air Compressor – 24V DC"),
            (
                15,
                "Manual Locking",
                "All Sections Locked by Thumb Screw One by One during mast Erection and Retraction",
            ),
            (16, "Rotation", "Fix Type"),
            (17, "Weight of mast", weight_formula),
            (18, "Environmental specs", "MIL-STD 810F or JSS 55555, Table L3"),
        ]

        for i, (sno, param, spec) in enumerate(spec_rows, start=6):
            ws.cell(row=i, column=1, value=sno)
            ws.cell(row=i, column=2, value=param)
            if spec.startswith("="):
                self._formula_cell(ws, i, 3, spec)
            else:
                ws.cell(row=i, column=3, value=spec)

        deliverables_row = 6 + len(spec_rows) + 2
        ws.cell(row=deliverables_row, column=1, value="Deliverables")
        ws.cell(row=deliverables_row, column=1).font = Font(bold=True, size=11)
        deliverables = [
            "Pneumatic Mast",
            "Bottom Leveling Bracket",
            "Upper Bracket",
            "Tool kit",
            "Air Compressor 24V DC (1 Unit for 2 Mast)",
        ]
        for j, item in enumerate(deliverables, start=1):
            ws.cell(row=deliverables_row + j, column=1, value=f"• {item}")

        packing_row = deliverables_row + len(deliverables) + 2
        ws.cell(row=packing_row, column=1, value="Packing")
        ws.cell(row=packing_row, column=1).font = Font(bold=True, size=11)
        packing = [
            "All Accessories Packed in GI Box after packed in Reusable Canvas Bags.",
            "Air Compressor Packed in GI Box",
            "Mast Packed in Reusable GI Box after wrapped in Canvas Cover",
        ]
        for j, item in enumerate(packing, start=1):
            ws.cell(row=packing_row + j, column=1, value=f"• {item}")

        ws.column_dimensions["A"].width = 8
        ws.column_dimensions["B"].width = 32
        ws.column_dimensions["C"].width = 72
        for row in range(6, 6 + len(spec_rows)):
            ws.row_dimensions[row].height = 28
        ws.row_dimensions[11].height = 36
        ws.row_dimensions[15].height = 36

    def _write_quotation(self, wb: Workbook, quotation: dict[str, Any]) -> None:
        ws = wb.create_sheet("Quotation")
        ws["A1"] = "QUOTATION — Live linked to Costing"
        ws["A1"].font = Font(bold=True, size=16)
        ws["A2"] = quotation.get("company_name", "")
        ws["A3"] = f"Quotation No: {quotation.get('quotation_no', '')}"
        ws["A4"] = f"Date: {quotation.get('date', '')}"
        ws["A6"] = "Subject"
        self._formula_cell(ws, 6, 2, f'="Quotation for "&{CUST["mt"]}&" Telescopic Pneumatic Mast"')
        ws["A8"] = "Final Selling Price (INR)"
        cell = self._formula_cell(ws, 8, 2, f"={COST['final_price']}")
        cell.number_format = "#,##0.00"
        cell.font = Font(bold=True, size=12)

        labels = [
            (10, "Material", "B4"), (11, "Basic Accessory", "B5"),
            (12, "Additional Accessory", "B6"), (13, "Packing", "B8"),
            (14, "Production", "B9"), (15, "Finishing", "B10"), (16, "Freight", "B11"),
            (17, "Margin", "B13"), (18, "GST", "B15"),
            (19, "Calculated EH (mm)", None),
        ]
        for r, label, costing_cell in labels:
            ws.cell(row=r, column=1, value=label)
            if costing_cell:
                self._formula_cell(ws, r, 2, f"=Costing!{costing_cell}")
            else:
                self._formula_cell(ws, r, 2, f"={DESIGN['erected_height']}")
        self._auto_width(ws)

    def _define_names(self, wb: Workbook) -> None:
        names = {
            "CUST_EH": CUST["eh"],
            "CUST_RH": CUST["rh"],
            "CUST_HL": CUST["hl"],
            "CUST_MT": CUST["mt"],
            "MATCH_ID": LOOKUP["selected_id"],
            "CALC_SECTIONS": DESIGN["sections"],
            "CALC_EH": DESIGN["erected_height"],
            "FINAL_PRICE": COST["final_price"],
        }
        for name, ref in names.items():
            wb.defined_names.add(DefinedName(name, attr_text=ref))

    def default_output_path(self, quotation_no: str) -> Path:
        out_dir = Path(__file__).resolve().parent / "output"
        out_dir.mkdir(exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        return out_dir / f"Mast_Design_{quotation_no}_{ts}.xlsx"
