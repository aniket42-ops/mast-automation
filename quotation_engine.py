"""
Quotation document builder.

Assembles quotation data structure for Excel and PDF output.
"""

from __future__ import annotations

from datetime import datetime
from typing import Any

from models import (
    BOMLineItem,
    CostBreakdown,
    CustomerInput,
    DesignCalculation,
    HistoricalDesign,
)


class QuotationEngine:
    """Builds structured quotation payload from engineering results."""

    def __init__(self, company_name: str = "Telescopic Mast Engineering Pvt. Ltd.") -> None:
        self.company_name = company_name

    def generate(
        self,
        customer: CustomerInput,
        historical: HistoricalDesign,
        design: DesignCalculation,
        bom: list[BOMLineItem],
        cost: CostBreakdown,
        quotation_no: str | None = None,
        customer_name: str = "Valued Customer",
        validity_days: int = 30,
    ) -> dict[str, Any]:
        """Build complete quotation dictionary."""
        now = datetime.now()
        q_no = quotation_no or f"QT-{now.strftime('%Y%m%d-%H%M%S')}"

        return {
            "quotation_no": q_no,
            "date": now.strftime("%d-%b-%Y"),
            "valid_until": (now.replace(day=min(now.day + validity_days, 28))).strftime(
                "%d-%b-%Y"
            ),
            "company_name": self.company_name,
            "customer_name": customer_name,
            "subject": f"Quotation for {customer.mast_type} Telescopic Pneumatic Mast",
            "requirements": customer.to_dict(),
            "design_summary": {
                "sections": design.sections,
                "erected_height_mm": design.erected_height,
                "retracted_height_mm": design.retracted_height,
                "pipe_range": design.pipe_range,
                "pipe_sequence": design.pipe_sequence,
                "top_space_mm": design.top_space,
                "base_plate_mm": design.base_plate,
                "section_length_mm": design.section_length,
                "effective_length_mm": design.effective_length,
            },
            "historical_reference": {
                "design_id": historical.id,
                "type": historical.type,
                "historical_price": historical.historical_price,
                "match_score": historical.match_score,
            },
            "bom_summary": {
                "total_line_items": len(bom),
                "material_items": sum(1 for b in bom if b.category == "Material"),
                "accessory_items": sum(1 for b in bom if b.category == "Accessory"),
            },
            "cost_breakdown": cost.to_dict(),
            "final_selling_price": cost.final_selling_price,
            "currency": "INR",
            "terms": [
                "Prices are exclusive of site installation unless specified.",
                "Delivery period as mutually agreed upon order confirmation.",
                "Payment terms: 50% advance, balance before dispatch.",
                f"Quotation valid for {validity_days} days from date of issue.",
            ],
        }
