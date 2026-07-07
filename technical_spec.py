"""
Technical specification document builder — client PDF/Excel format.
"""

from __future__ import annotations

from datetime import datetime
from typing import Any, Optional

from database import Database
from models import (
    BOMLineItem,
    CostBreakdown,
    CustomerInput,
    DesignCalculation,
    HistoricalDesign,
)

# Standard specification text (client template)
MAST_MATERIAL = "Al. Alloy – 6063-T6"
FINISH_SPEC = (
    "Pipe Surface Anodized (Champagne Colour), Base Pipe & other Parts are "
    "PU Painted AMS-STD-595-COLOR # 30277 MATE"
)
OPERATION_TYPE = "Pneumatic – Air Compressor – 24V DC"
MANUAL_LOCKING = (
    "All Sections Locked by Thumb Screw One by One during mast Erection and Retraction"
)
ROTATION = "Fix Type"
ENVIRONMENTAL_SPECS = "MIL-STD 810F or JSS 55555, Table L3"
SWAY_GUYED = "<2° (Guyed)"
SWAY_UNGUYED = "5.6° (UnGuyed)"

DEFAULT_DELIVERABLES = [
    "Pneumatic Mast",
    "Bottom Leveling Bracket",
    "Upper Bracket",
    "Tool kit",
    "Air Compressor 24V DC (1 Unit for 2 Mast)",
]

DEFAULT_PACKING = [
    "All Accessories Packed in GI Box after packed in Reusable Canvas Bags.",
    "Air Compressor Packed in GI Box",
    "Mast Packed in Reusable GI Box after wrapped in Canvas Cover",
]


class TechnicalSpecEngine:
    """Generates client-format technical specification content."""

    def __init__(self, db: Database | None = None) -> None:
        self._db = db

    def generate(
        self,
        customer: CustomerInput,
        historical: HistoricalDesign,
        design: DesignCalculation,
        bom: list[BOMLineItem],
        cost: CostBreakdown,
        project_ref: str | None = None,
    ) -> dict[str, Any]:
        """Build structured technical specification in client document format."""
        ref = project_ref or f"TS-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
        eh_m = _format_length_m(customer.erected_height)
        rh_m = _format_length_m(customer.retracted_height)
        hl = int(round(customer.head_load))
        model_no = _build_model_no(hl, eh_m, rh_m, design.sections)
        mast_title = f"Pneumatic Telescopic Mast {eh_m}M -{hl} Kg, RH {rh_m}M"
        mast_weight = self._estimate_mast_weight(design, bom)
        survival_wind = _survival_wind_speed(customer.wind_speed)

        parameters = [
            {"sno": 1, "parameter": "Type of Mast", "specification": "Pneumatic – Guyed / Un-Guyed"},
            {"sno": 2, "parameter": "Erected height", "specification": f"{eh_m} M (Min.)"},
            {"sno": 3, "parameter": "Retracted height", "specification": f"{rh_m} M (Max.)"},
            {"sno": 4, "parameter": "Head Load (Balanced)", "specification": f"{hl} Kgs (Max.)"},
            {"sno": 5, "parameter": "No. of Sections", "specification": str(design.sections)},
            {
                "sno": 6,
                "parameter": "Wind Area of Antenna",
                "specification": f"{customer.wind_area} Sq. Mtr. (Max.)",
            },
            {
                "sno": 7,
                "parameter": "Operational - Wind Speed",
                "specification": f"{int(customer.wind_speed)} Kmph",
            },
            {
                "sno": 8,
                "parameter": "Survival - Wind Speed",
                "specification": f"{survival_wind} kmph",
            },
            {
                "sno": 9,
                "parameter": "Sway (Operating Wind Speed)",
                "specification": f"{SWAY_GUYED} {SWAY_UNGUYED}",
                "highlight": SWAY_GUYED,
            },
            {"sno": 10, "parameter": "Mast Material", "specification": MAST_MATERIAL},
            {"sno": 11, "parameter": "Finish", "specification": FINISH_SPEC},
            {
                "sno": 12,
                "parameter": "Guy Rope (3 Peg System)",
                "specification": _guy_rope_spec(customer),
            },
            {"sno": 13, "parameter": "Application", "specification": _application_spec(customer)},
            {"sno": 14, "parameter": "Type of Operation", "specification": OPERATION_TYPE},
            {"sno": 15, "parameter": "Manual Locking", "specification": MANUAL_LOCKING},
            {"sno": 16, "parameter": "Rotation", "specification": ROTATION},
            {
                "sno": 17,
                "parameter": "Weight of mast",
                "specification": f"{mast_weight} Kg Approx.",
            },
            {"sno": 18, "parameter": "Environmental specs", "specification": ENVIRONMENTAL_SPECS},
        ]

        return {
            "document_ref": ref,
            "date": datetime.now().strftime("%d-%b-%Y"),
            "title": "Technical Specification",
            "mast_title": mast_title,
            "model_no": model_no,
            "parameters": parameters,
            "deliverables": list(DEFAULT_DELIVERABLES),
            "packing": list(DEFAULT_PACKING),
            # Engineering trace (Excel formulas / internal use)
            "design_summary": {
                "sections": design.sections,
                "pipe_range": design.pipe_range,
                "pipe_sequence": design.pipe_sequence,
                "calculated_erected_height_mm": design.erected_height,
                "mast_weight_kg": mast_weight,
            },
            "historical_reference": {
                "matched_design_id": historical.id,
                "match_score": round(historical.match_score, 2),
            },
            "design_calculation_formulas": [s.to_dict() for s in design.formula_steps],
            "cost_calculation_formulas": [s.to_dict() for s in cost.formula_steps],
        }

    def _estimate_mast_weight(
        self,
        design: DesignCalculation,
        bom: list[BOMLineItem],
    ) -> int:
        """Estimate mast weight from tube master (kg/m × effective length)."""
        if self._db and design.pipe_sequence:
            total = 0.0
            length_m = design.effective_length / 1000.0
            for od in design.pipe_sequence:
                tube = self._db.get_tube_by_od(float(od))
                total += float(tube["weight"]) * length_m
            return int(round(total))

        # Fallback: sum tube line amounts is not weight — use BOM tube count heuristic
        tube_count = sum(1 for item in bom if item.component.startswith("Tube Section"))
        if tube_count:
            return int(round(tube_count * design.effective_length / 1000 * 2.5))
        return 0


def _format_length_m(mm: float) -> str:
    """Format mm as meters for spec title (14.5, 16, 2.5, etc.)."""
    meters = mm / 1000.0
    if abs(meters - round(meters)) < 0.05:
        return str(int(round(meters)))
    return f"{meters:.1f}".rstrip("0").rstrip(".")


def _build_model_no(head_load: int, eh_m: str, rh_m: str, sections: int) -> str:
    """Model number pattern: PP{HL}P-{EH}-{RH}M-{sections:02d}."""
    return f"PP{head_load}P-{eh_m}-{rh_m}M-{sections:02d}"


def _survival_wind_speed(operational_kmph: float) -> int:
    """Survival wind speed — 2× operational, minimum 120 kmph per client template."""
    return max(120, int(round(operational_kmph * 2)))


def _guy_rope_spec(customer: CustomerInput) -> str:
    mount = (customer.ground_vehicle or "").strip().lower()
    guyed = (customer.guyed_unguyed or "").strip().lower()
    if mount in ("vehicle", "trailer"):
        return "Self-Supported, Base Pipe Fix with Vehicle"
    if guyed == "guyed":
        return "Guyed 3 Peg System"
    return "Self-Supported, Unguyed Configuration"


def _application_spec(customer: CustomerInput) -> str:
    parts: list[str] = []
    gv = (customer.ground_vehicle or "").strip()
    guyed = (customer.guyed_unguyed or "").strip()
    if gv:
        if gv.lower() in ("vehicle", "trailer"):
            parts.append("Vehicle mounted")
        else:
            parts.append(f"{gv} mounted")
    if guyed:
        parts.append(guyed)
    if "wall" in gv.lower():
        parts.append("F Wall Supported")
    return ", ".join(parts) if parts else "General Purpose"
