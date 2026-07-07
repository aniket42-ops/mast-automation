"""

Bill of Materials generator — aligned with client BOM pattern.



Per pipe assembly section (client reference):

  Tube (1), Piston (1), Guide Collar (1), Guide Key (1), Duster (1),

  Rubber Washer (1), Locking Collar (2), Thumb Screw (2), SS Ring (1),

  Retainer Plate (1)



Basic accessories: always from accessory_master (qty rules).

Additional accessories: optional — only when selected in customer input.

"""



from __future__ import annotations



from database import Database

from models import BOMLineItem, CustomerInput, DesignCalculation, HistoricalDesign





class BOMGenerator:

    """Generates complete BOM from design calculation and master tables."""



    def __init__(self, db: Database) -> None:

        self._db = db



    def generate(

        self,

        design: DesignCalculation,

        historical: HistoricalDesign,

        customer: CustomerInput,

        include_accessories: bool = True,

    ) -> list[BOMLineItem]:

        bom: list[BOMLineItem] = []



        for idx, od in enumerate(design.pipe_sequence):

            section_no = idx + 1

            bom.append(self._tube_line(int(od), section_no, design))

            bom.extend(self._section_components(int(od), section_no))



        if include_accessories:

            bom.extend(self._basic_accessories(customer, design))

            bom.extend(self._additional_accessories(customer))



        return bom



    def _tube_line(

        self,

        od: int,

        section_no: int,

        design: DesignCalculation,

    ) -> BOMLineItem:

        """Tube line — qty 1 per section, cost from weight (kg/m) × length (m) × rate."""

        tube = self._db.get_tube_by_od(float(od))

        weight_kg_m = float(tube.get("weight") or tube.get("weight_kg_per_m") or 0)

        length_m = design.effective_length / 1000.0

        tube_rate = float(tube["tube_rate"])

        material_amount = round(weight_kg_m * length_m * tube_rate, 2)



        return BOMLineItem(

            category="Material",

            component=f"Tube Section {section_no}",

            specification=(

                f"Aluminium Pipe OD {od} mm, L={design.effective_length:.0f} mm, "

                f"{weight_kg_m:.2f} kg/m"

            ),

            quantity=1.0,

            unit="Nos",

            unit_rate=material_amount,

            amount=material_amount,

            tube_od=od,

        )



    def _section_components(self, od: int, section_no: int) -> list[BOMLineItem]:

        items: list[BOMLineItem] = []

        for comp_name in self._db.get_per_section_component_names():

            comp = self._db.get_component_rate(comp_name, float(od))

            qty_multiplier = float(comp.get("quantity_multiplier", 1.0))

            per_section = int(comp.get("per_section", 1))

            quantity = qty_multiplier * per_section

            unit_rate = float(comp["unit_rate"])

            items.append(

                BOMLineItem(

                    category="Material",

                    component=comp_name,

                    specification=f"For OD {od} mm - Section {section_no}",

                    quantity=quantity,

                    unit=str(comp.get("unit", "Nos")),

                    unit_rate=unit_rate,

                    amount=round(unit_rate * quantity, 2),

                    tube_od=od,

                )

            )

        return items



    def _basic_accessories(

        self,

        customer: CustomerInput,

        design: DesignCalculation,

    ) -> list[BOMLineItem]:

        items: list[BOMLineItem] = []

        sections = design.sections



        for acc in self._db.get_accessories():

            qty = self._db.calculate_accessory_qty(acc, sections)

            if qty <= 0:

                continue

            unit_rate = float(acc["unit_rate"])

            name = str(acc["accessory_name"])

            items.append(

                BOMLineItem(

                    category="Accessory",

                    component=name,

                    specification=f"Standard mast accessory - {customer.mast_type}",

                    quantity=qty,

                    unit=str(acc.get("unit", "Nos")),

                    unit_rate=unit_rate,

                    amount=round(unit_rate * qty, 2),

                )

            )

        return items



    def _additional_accessories(self, customer: CustomerInput) -> list[BOMLineItem]:

        """Optional accessories — only when sales/customer selects them."""

        items: list[BOMLineItem] = []

        selected = customer.selected_additional_accessories()

        if not selected:

            return items



        master = {a["accessory_name"]: a for a in self._db.get_additional_accessories()}

        for name, qty in selected.items():

            acc = master.get(name)

            if acc is None:

                continue

            unit_rate = float(acc["unit_rate"])

            items.append(

                BOMLineItem(

                    category="Additional Accessory",

                    component=name,

                    specification="Optional — customer requested",

                    quantity=float(qty),

                    unit=str(acc.get("unit", "Nos")),

                    unit_rate=unit_rate,

                    amount=round(unit_rate * float(qty), 2),

                )

            )

        return items



    def material_subtotal(self, bom: list[BOMLineItem]) -> float:

        return round(sum(i.amount for i in bom if i.category == "Material"), 2)



    def accessory_subtotal(self, bom: list[BOMLineItem]) -> float:

        return round(sum(i.amount for i in bom if i.category == "Accessory"), 2)



    def additional_accessory_subtotal(self, bom: list[BOMLineItem]) -> float:

        return round(

            sum(i.amount for i in bom if i.category == "Additional Accessory"), 2

        )



    def summarize_quantities(self, bom: list[BOMLineItem]) -> dict[str, float]:

        """Aggregate quantities by component name for validation."""

        totals: dict[str, float] = {}

        for item in bom:

            totals[item.component] = totals.get(item.component, 0) + item.quantity

        return totals


