"""
Design calculation engine with full formula trace.

Tube planning (masts <= 21 m):
  Top section from head_load_top_section master, then progression upward.
"""

from __future__ import annotations

from calculation_step import CalculationStep
from database import Database
from lookup_engine import LookupEngine
from models import CustomerInput, DesignCalculation, HistoricalDesign
from tube_generator import TubeGenerator


class DesignEngine:
    """Orchestrates historical matching and engineering calculations."""

    def __init__(self, db: Database) -> None:
        self._db = db
        self._lookup = LookupEngine(db)
        self._tube_gen = TubeGenerator(db)

    def match_historical(self, customer: CustomerInput) -> HistoricalDesign:
        return self._lookup.find_best_match(customer, mast_type_filter=customer.mast_type)

    def calculate_design(
        self,
        customer: CustomerInput,
        historical: HistoricalDesign,
        override_top_space: float | None = None,
    ) -> DesignCalculation:
        steps: list[CalculationStep] = []
        sections = historical.sections
        base_plate = historical.base_plate
        lapp = historical.lapp
        hist_pipe_range = historical.pipe_range or historical.pipe_size

        steps.append(CalculationStep(
            parameter="Sections",
            formula="From matched historical design",
            substitution=f"Historical Design ID {historical.id}",
            result=sections,
            source="historical_database",
        ))

        steps.append(CalculationStep(
            parameter="Base Plate (mm)",
            formula="From matched historical design",
            substitution=f"{base_plate} mm",
            result=base_plate,
            source="historical_database",
        ))

        raw_top_space = override_top_space if override_top_space is not None else historical.top_space
        top_space = self._validate_top_space(raw_top_space)
        steps.append(CalculationStep(
            parameter="Top Space (mm)",
            formula="From historical design (minimum from engineering_rules)",
            substitution=f"{top_space} mm",
            result=top_space,
            source="engineering_rules / historical_database",
        ))

        steps.append(CalculationStep(
            parameter="LAPP (mm)",
            formula="From matched historical design",
            substitution=f"{lapp} mm",
            result=lapp,
            source="historical_database",
        ))

        steps.append(CalculationStep(
            parameter="Retracted Height RH (mm)",
            formula="Customer input",
            substitution=f"{customer.retracted_height} mm",
            result=customer.retracted_height,
            source="customer_input",
        ))

        steps.append(CalculationStep(
            parameter="Customer Head Load (kg)",
            formula="Customer input",
            substitution=f"{customer.head_load} kg",
            result=customer.head_load,
            source="customer_input",
        ))

        steps.append(CalculationStep(
            parameter="Customer Erected Height EH (mm)",
            formula="Customer input (requirement)",
            substitution=f"{customer.erected_height} mm",
            result=customer.erected_height,
            source="customer_input",
        ))

        # --- Tube planning (head load table for masts <= 21 m) ---
        try:
            max_eh_rule = self._db.get_rule("head_load_top_section_max_eh_mm")
        except KeyError:
            max_eh_rule = 21000.0

        pipe_sequence, top_section, pipe_range, planning_method = self._tube_gen.plan_tubes(
            head_load_kg=customer.head_load,
            erected_height_mm=customer.erected_height,
            sections=sections,
            pipe_range=hist_pipe_range,
        )

        if planning_method == "head_load_top_section":
            steps.append(CalculationStep(
                parameter="Assumed Top Section (mm)",
                formula=(
                    f"Head Load -> Top Section lookup (masts <= {max_eh_rule} mm / 21 m)"
                ),
                substitution=(
                    f"Head Load {customer.head_load} kg -> Top Section OD {top_section} mm"
                ),
                result=top_section,
                source="head_load_top_section",
            ))
            steps.append(CalculationStep(
                parameter="Tube Sequence (OD mm)",
                formula=(
                    f"Top Section {top_section} mm + {sections - 1} next sizes "
                    f"in standard progression"
                ),
                substitution=" -> ".join(str(od) for od in pipe_sequence),
                result=", ".join(str(od) for od in pipe_sequence),
                source="tube_progression + head_load_top_section",
            ))
            steps.append(CalculationStep(
                parameter="Effective Pipe Range",
                formula="Min OD to Max OD of planned tube sequence",
                substitution=pipe_range,
                result=pipe_range,
                source="derived",
            ))
        else:
            steps.append(CalculationStep(
                parameter="Tube Planning Method",
                formula=f"EH > {max_eh_rule} mm — use historical pipe range",
                substitution=f"Historical pipe range {hist_pipe_range}",
                result="pipe_range",
                source="historical_database",
            ))
            steps.append(CalculationStep(
                parameter="Tube Sequence (OD mm)",
                formula="Standard progression within historical pipe range",
                substitution=" -> ".join(str(od) for od in pipe_sequence),
                result=", ".join(str(od) for od in pipe_sequence),
                source="tube_progression",
            ))
            steps.append(CalculationStep(
                parameter="Pipe Range",
                formula="From matched historical design",
                substitution=pipe_range,
                result=pipe_range,
                source="historical_database",
            ))

        is_export = self._is_export_mast(customer.mast_type, historical.type)
        max_od = self._tube_gen.max_od(pipe_sequence)
        gc_lc, gc_step = self._calculate_gc_lc_with_formula(
            sections, max_od, is_export
        )
        steps.append(gc_step)

        section_length = customer.retracted_height - base_plate - top_space - gc_lc
        steps.append(CalculationStep(
            parameter="Section Length (mm)",
            formula="RH - Base Plate - Top Space - GC+LC",
            substitution=(
                f"{customer.retracted_height} - {base_plate} - {top_space} - {gc_lc} "
                f"= {round(section_length, 2)}"
            ),
            result=round(section_length, 2),
            source="engineering_rules",
        ))

        effective_length = section_length - lapp
        steps.append(CalculationStep(
            parameter="Effective Length (mm)",
            formula="Section Length - LAPP",
            substitution=f"{round(section_length, 2)} - {lapp} = {round(effective_length, 2)}",
            result=round(effective_length, 2),
            source="engineering_rules",
        ))

        erected_height = effective_length * sections + top_space + base_plate
        steps.append(CalculationStep(
            parameter="Calculated Erected Height EH (mm)",
            formula="Effective Length × Sections + Top Space + Base Plate",
            substitution=(
                f"{round(effective_length, 2)} × {sections} + {top_space} + {base_plate} "
                f"= {round(erected_height, 2)}"
            ),
            result=round(erected_height, 2),
            source="engineering_rules",
        ))

        return DesignCalculation(
            sections=sections,
            top_space=top_space,
            base_plate=base_plate,
            gc_lc_height=gc_lc,
            section_length=round(section_length, 2),
            lapp=lapp,
            effective_length=round(effective_length, 2),
            erected_height=round(erected_height, 2),
            retracted_height=customer.retracted_height,
            pipe_range=pipe_range,
            pipe_sequence=pipe_sequence,
            is_export_mast=is_export,
            top_section_od=top_section,
            tube_planning_method=planning_method,
            formula_steps=steps,
        )

    def _validate_top_space(self, top_space: float) -> float:
        minimum = self._db.get_rule("top_space_minimum")
        default = self._db.get_rule("top_space_default")
        if top_space < minimum:
            return minimum
        if top_space == 0:
            return default
        return top_space

    def _calculate_gc_lc_with_formula(
        self,
        sections: int,
        max_od: int,
        is_export: bool,
    ) -> tuple[float, CalculationStep]:
        if sections <= 1:
            return 0.0, CalculationStep(
                parameter="GC+LC Height (mm)",
                formula="(Sections - 1) × Multiplier — N/A when Sections ≤ 1",
                substitution="0 (single section)",
                result=0.0,
                source="engineering_rules",
            )

        if is_export:
            multiplier = self._db.get_rule("gc_lc_export_multiplier")
            gc_lc = (sections - 1) * multiplier
            return gc_lc, CalculationStep(
                parameter="GC+LC Height (mm)",
                formula="(Sections - 1) × Export Multiplier",
                substitution=f"({sections} - 1) × {multiplier} = {gc_lc}",
                result=gc_lc,
                source="engineering_rules.gc_lc_export_multiplier",
                rate_value=multiplier,
            )

        threshold = self._db.get_rule("gc_lc_od_threshold")
        if max_od <= threshold:
            multiplier = self._db.get_rule("gc_lc_multiplier_small_od")
            rule_key = "gc_lc_multiplier_small_od"
            condition = f"Max tube OD {max_od} ≤ {threshold}"
        else:
            multiplier = self._db.get_rule("gc_lc_multiplier_large_od")
            rule_key = "gc_lc_multiplier_large_od"
            condition = f"Max tube OD {max_od} > {threshold}"

        gc_lc = (sections - 1) * multiplier
        return gc_lc, CalculationStep(
            parameter="GC+LC Height (mm)",
            formula=f"(Sections - 1) × Multiplier  [{condition}]",
            substitution=f"({sections} - 1) × {multiplier} = {gc_lc}",
            result=gc_lc,
            source=f"engineering_rules.{rule_key}",
            rate_value=multiplier,
        )

    def _is_export_mast(self, customer_mast_type: str, historical_type: str) -> bool:
        export_text = self._db.get_rule_text("export_mast_identifier") or "export"
        combined = f"{customer_mast_type} {historical_type}".lower()
        return export_text.lower() in combined

    def full_design(
        self,
        customer: CustomerInput,
    ) -> tuple[HistoricalDesign, DesignCalculation]:
        historical = self.match_historical(customer)
        design = self.calculate_design(customer, historical)
        return historical, design
