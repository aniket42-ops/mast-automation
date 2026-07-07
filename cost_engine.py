"""
Cost calculation engine with full formula trace.

Each cost line documents:
  - Formula template
  - Numeric substitution
  - Rate source (packing_master / engineering_rules)
  - Excel formula reference
"""

from __future__ import annotations

from calculation_step import CalculationStep
from database import Database
from models import BOMLineItem, CostBreakdown, DesignCalculation


class CostEngine:
    """Calculates complete cost breakdown from BOM and master rates."""

    def __init__(self, db: Database) -> None:
        self._db = db

    def calculate(
        self,
        bom: list[BOMLineItem],
        design: DesignCalculation,
        material_cost: float | None = None,
        accessory_cost: float | None = None,
        additional_accessory_cost: float | None = None,
    ) -> CostBreakdown:
        """Step 6-7: Fetch rates and compute full cost summary with formulas."""
        steps: list[CalculationStep] = []

        if material_cost is None:
            material_cost = round(
                sum(i.amount for i in bom if i.category == "Material"), 2
            )
        if accessory_cost is None:
            accessory_cost = round(
                sum(i.amount for i in bom if i.category == "Accessory"), 2
            )
        if additional_accessory_cost is None:
            additional_accessory_cost = round(
                sum(i.amount for i in bom if i.category == "Additional Accessory"), 2
            )

        mat_lines = sum(1 for i in bom if i.category == "Material")
        acc_lines = sum(1 for i in bom if i.category == "Accessory")
        add_acc_lines = sum(1 for i in bom if i.category == "Additional Accessory")

        steps.append(CalculationStep(
            parameter="Material Cost",
            formula="SUM(BOM line amounts WHERE Category = 'Material')",
            substitution=f"SUM of {mat_lines} material lines = {material_cost}",
            result=material_cost,
            source="BOM_Generator + tube_master + component_master",
            excel_formula='=SUMIF(BOM_Generator!$A:$A,"Material",BOM_Generator!$G:$G)',
        ))

        steps.append(CalculationStep(
            parameter="Basic Accessory Cost",
            formula="SUM(BOM line amounts WHERE Category = 'Accessory')",
            substitution=f"SUM of {acc_lines} basic accessory lines = {accessory_cost}",
            result=accessory_cost,
            source="BOM_Generator + accessory_master",
            excel_formula='=SUMIF(BOM_Generator!$A:$A,"Accessory",BOM_Generator!$G:$G)',
        ))

        steps.append(CalculationStep(
            parameter="Additional Accessory Cost",
            formula="SUM(BOM line amounts WHERE Category = 'Additional Accessory')",
            substitution=(
                f"SUM of {add_acc_lines} optional accessory lines = "
                f"{additional_accessory_cost}"
            ),
            result=additional_accessory_cost,
            source="BOM_Generator + additional_accessory_master + customer selection",
            excel_formula=(
                '=SUMIF(BOM_Generator!$A:$A,"Additional Accessory",BOM_Generator!$G:$G)'
            ),
        ))

        packing_rates = self._db.get_packing_rates()
        base = material_cost + accessory_cost + additional_accessory_cost

        steps.append(CalculationStep(
            parameter="Cost Base (Material + Accessories)",
            formula="Material + Basic Accessory + Additional Accessory",
            substitution=(
                f"{material_cost} + {accessory_cost} + {additional_accessory_cost} = {base}"
            ),
            result=base,
            source="derived",
            excel_formula="=B4+B5+B6",
        ))

        packing_cost, packing_step = self._apply_rate_with_formula(
            "Packing", packing_rates.get("Packing", {}), base, design.sections
        )
        steps.append(packing_step)

        production_cost, production_step = self._apply_rate_with_formula(
            "Production", packing_rates.get("Production", {}), base, design.sections
        )
        steps.append(production_step)

        finishing_cost, finishing_step = self._apply_rate_with_formula(
            "Finishing", packing_rates.get("Finishing", {}), base, design.sections
        )
        steps.append(finishing_step)

        freight_cost, freight_step = self._apply_rate_with_formula(
            "Freight", packing_rates.get("Freight", {}), base, design.sections
        )
        steps.append(freight_step)

        subtotal = round(
            material_cost + accessory_cost + additional_accessory_cost
            + packing_cost + production_cost + finishing_cost + freight_cost,
            2,
        )
        steps.append(CalculationStep(
            parameter="Subtotal",
            formula=(
                "Material + Basic Accessory + Additional Accessory + "
                "Packing + Production + Finishing + Freight"
            ),
            substitution=(
                f"{material_cost} + {accessory_cost} + {additional_accessory_cost} + "
                f"{packing_cost} + {production_cost} + {finishing_cost} + "
                f"{freight_cost} = {subtotal}"
            ),
            result=subtotal,
            source="derived",
            excel_formula="=B4+B5+B6+B8+B9+B10+B11",
        ))

        margin_pct = self._db.get_rule("margin_percent")
        margin_amount = round(subtotal * margin_pct / 100.0, 2)
        steps.append(CalculationStep(
            parameter="Margin",
            formula="Subtotal × Margin %",
            substitution=f"{subtotal} × {margin_pct}% = {margin_amount}",
            result=margin_amount,
            source="engineering_rules.margin_percent",
            rate_value=margin_pct,
            rate_type="percent",
            excel_formula="=B12*Rates!B4/100",
        ))

        pre_gst_total = round(subtotal + margin_amount, 2)
        steps.append(CalculationStep(
            parameter="Pre-GST Total",
            formula="Subtotal + Margin",
            substitution=f"{subtotal} + {margin_amount} = {pre_gst_total}",
            result=pre_gst_total,
            source="derived",
            excel_formula="=B12+B13",
        ))

        gst_pct = self._db.get_rule("gst_percent")
        gst_amount = round(pre_gst_total * gst_pct / 100.0, 2)
        steps.append(CalculationStep(
            parameter="GST",
            formula="Pre-GST Total × GST %",
            substitution=f"{pre_gst_total} × {gst_pct}% = {gst_amount}",
            result=gst_amount,
            source="engineering_rules.gst_percent",
            rate_value=gst_pct,
            rate_type="percent",
            excel_formula="=B14*Rates!B5/100",
        ))

        final_selling_price = round(pre_gst_total + gst_amount, 2)
        steps.append(CalculationStep(
            parameter="Final Selling Price",
            formula="Pre-GST Total + GST",
            substitution=f"{pre_gst_total} + {gst_amount} = {final_selling_price}",
            result=final_selling_price,
            source="derived",
            excel_formula="=B14+B15",
        ))

        return CostBreakdown(
            material_cost=material_cost,
            accessory_cost=accessory_cost,
            additional_accessory_cost=additional_accessory_cost,
            packing_cost=packing_cost,
            production_cost=production_cost,
            finishing_cost=finishing_cost,
            freight_cost=freight_cost,
            subtotal=subtotal,
            margin_amount=margin_amount,
            margin_pct=margin_pct,
            pre_gst_total=pre_gst_total,
            gst_amount=gst_amount,
            gst_pct=gst_pct,
            final_selling_price=final_selling_price,
            formula_steps=steps,
        )

    def _apply_rate_with_formula(
        self,
        category: str,
        rate_record: dict,
        base_amount: float,
        sections: int,
    ) -> tuple[float, CalculationStep]:
        if not rate_record:
            return 0.0, CalculationStep(
                parameter=f"{category} Cost",
                formula=f"{category} rate × base (rate not configured)",
                substitution="0 — no rate in packing_master",
                result=0.0,
                source="packing_master (missing)",
            )

        rate = float(rate_record.get("rate", 0))
        rate_type = str(rate_record.get("rate_type", "fixed")).lower()
        desc = str(rate_record.get("description") or "")

        if rate_type == "percent":
            amount = round(base_amount * rate / 100.0, 2)
            formula = f"(Material + Accessories) × {category} Rate %"
            substitution = f"{base_amount} × {rate}% = {amount}"
            excel_formula = f"=B7*Packing_Master!B{_packing_row(category)}/100"
        elif rate_type == "per_section":
            amount = round(rate * sections, 2)
            formula = f"{category} Rate × Sections"
            substitution = f"{rate} × {sections} sections = {amount}"
            excel_formula = f"=Packing_Master!B{_packing_row(category)}*Design_Calculator!B5"
        else:
            amount = round(rate, 2)
            formula = f"Fixed {category} Rate"
            substitution = f"{rate} (fixed)"
            excel_formula = f"=Packing_Master!B{_packing_row(category)}"

        return amount, CalculationStep(
            parameter=f"{category} Cost",
            formula=formula,
            substitution=substitution,
            result=amount,
            source=f"packing_master.{category}",
            rate_value=rate,
            rate_type=rate_type,
            excel_formula=excel_formula,
        )


def _packing_row(category: str) -> int:
    """Map packing category to Packing_Master sheet row (Rate column B)."""
    mapping = {"Packing": 2, "Production": 3, "Finishing": 4, "Freight": 5}
    return mapping.get(category, 2)
