"""Shared calculation step model for formula transparency."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Optional


@dataclass
class CalculationStep:
    """Single calculated parameter with formula documentation."""

    parameter: str
    formula: str
    substitution: str
    result: Any
    source: str = ""
    excel_formula: Optional[str] = None
    rate_value: Optional[float] = None
    rate_type: Optional[str] = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "parameter": self.parameter,
            "formula": self.formula,
            "substitution": self.substitution,
            "result": self.result,
            "source": self.source,
            "excel_formula": self.excel_formula,
            "rate_value": self.rate_value,
            "rate_type": self.rate_type,
        }
