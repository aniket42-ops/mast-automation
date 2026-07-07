"""Domain models for telescopic pneumatic mast engineering."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Optional

from calculation_step import CalculationStep


@dataclass
class CustomerInput:
    """Customer requirement specification."""

    erected_height: float
    retracted_height: float
    head_load: float
    wind_area: float
    wind_speed: float
    guyed_unguyed: str
    ground_vehicle: str
    mast_type: str
    additional_accessories: dict[str, float] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "erected_height": self.erected_height,
            "retracted_height": self.retracted_height,
            "head_load": self.head_load,
            "wind_area": self.wind_area,
            "wind_speed": self.wind_speed,
            "guyed_unguyed": self.guyed_unguyed,
            "ground_vehicle": self.ground_vehicle,
            "mast_type": self.mast_type,
            "additional_accessories": dict(self.additional_accessories),
        }

    def selected_additional_accessories(self) -> dict[str, float]:
        """Return additional accessories with quantity > 0."""
        return {
            name: qty
            for name, qty in self.additional_accessories.items()
            if float(qty) > 0
        }


@dataclass
class HistoricalDesign:
    """Matched historical mast design record."""

    id: int
    type: str
    base_plate: float
    top_space: float
    sections: int
    gc_lc_height: float
    retracted_height: float
    section_length: float
    lapp: float
    effective_length: float
    erected_height: float
    pipe_size: str
    pipe_range: str
    head_load: float
    historical_price: float
    mast_details: str
    match_score: float = 0.0
    wind_area: Optional[float] = None
    wind_speed: Optional[float] = None
    guyed_unguyed: Optional[str] = None
    ground_vehicle: Optional[str] = None
    mast_type: Optional[str] = None


@dataclass
class DesignCalculation:
    """Engineering calculation results derived from matched design."""

    sections: int
    top_space: float
    base_plate: float
    gc_lc_height: float
    section_length: float
    lapp: float
    effective_length: float
    erected_height: float
    retracted_height: float
    pipe_range: str
    pipe_sequence: list[int] = field(default_factory=list)
    is_export_mast: bool = False
    top_section_od: Optional[int] = None
    tube_planning_method: str = "pipe_range"
    formula_steps: list[CalculationStep] = field(default_factory=list)


@dataclass
class BOMLineItem:
    """Single bill-of-materials line."""

    category: str
    component: str
    specification: str
    quantity: float
    unit: str
    unit_rate: float
    amount: float
    tube_od: Optional[int] = None


@dataclass
class CostBreakdown:
    """Complete cost summary."""

    material_cost: float
    accessory_cost: float
    additional_accessory_cost: float
    packing_cost: float
    production_cost: float
    finishing_cost: float
    freight_cost: float
    subtotal: float
    margin_amount: float
    margin_pct: float
    pre_gst_total: float
    gst_amount: float
    gst_pct: float
    final_selling_price: float
    formula_steps: list[CalculationStep] = field(default_factory=list)

    def to_dict(self) -> dict[str, float]:
        return {
            "material_cost": self.material_cost,
            "accessory_cost": self.accessory_cost,
            "additional_accessory_cost": self.additional_accessory_cost,
            "packing_cost": self.packing_cost,
            "production_cost": self.production_cost,
            "finishing_cost": self.finishing_cost,
            "freight_cost": self.freight_cost,
            "subtotal": self.subtotal,
            "margin_amount": self.margin_amount,
            "margin_pct": self.margin_pct,
            "pre_gst_total": self.pre_gst_total,
            "gst_amount": self.gst_amount,
            "gst_pct": self.gst_pct,
            "final_selling_price": self.final_selling_price,
        }


@dataclass
class EngineeringResult:
    """Complete output from the engineering configurator."""

    customer_input: CustomerInput
    historical_match: HistoricalDesign
    design: DesignCalculation
    bom: list[BOMLineItem]
    cost: CostBreakdown
    technical_spec: dict[str, Any]
    quotation: dict[str, Any]
    design_formulas: list[CalculationStep] = field(default_factory=list)
    cost_formulas: list[CalculationStep] = field(default_factory=list)
