"""
Application orchestrator — coordinates all engineering modules.
"""

from __future__ import annotations

from pathlib import Path
from typing import Optional

from bom_generator import BOMGenerator
from cost_engine import CostEngine
from database import Database, ensure_database
from design_engine import DesignEngine
from excel_generator import ExcelGenerator
from lookup_engine import LookupEngine
from models import CustomerInput, EngineeringResult
from pdf_generator import PDFGenerator
from quotation_engine import QuotationEngine
from technical_spec import TechnicalSpecEngine
from tube_generator import TubeGenerator


class MastConfigurator:
    """
    Main facade for the telescopic pneumatic mast engineering configurator.

    Single entry point for design, BOM, costing, and document generation.
    """

    def __init__(self, db: Database | None = None) -> None:
        self.db = db or ensure_database()
        self.design_engine = DesignEngine(self.db)
        self.lookup_engine = LookupEngine(self.db)
        self.tube_generator = TubeGenerator(self.db)
        self.bom_generator = BOMGenerator(self.db)
        self.cost_engine = CostEngine(self.db)
        self.tech_spec_engine = TechnicalSpecEngine(self.db)
        self.quotation_engine = QuotationEngine()
        self.excel_generator = ExcelGenerator(self.db)
        self.pdf_generator = PDFGenerator()

    def reload_master_data(self) -> None:
        """Re-import all master Excel files into SQLite."""
        self.db.import_all_from_excel()

    def run_full_engineering(
        self,
        customer: CustomerInput,
        customer_name: str = "Valued Customer",
    ) -> EngineeringResult:
        """Execute complete engineering workflow (Steps 1-7)."""
        historical, design = self.design_engine.full_design(customer)
        bom = self.bom_generator.generate(design, historical, customer)
        cost = self.cost_engine.calculate(bom, design)
        tech_spec = self.tech_spec_engine.generate(
            customer, historical, design, bom, cost
        )
        quotation = self.quotation_engine.generate(
            customer, historical, design, bom, cost,
            customer_name=customer_name,
        )
        return EngineeringResult(
            customer_input=customer,
            historical_match=historical,
            design=design,
            bom=bom,
            cost=cost,
            technical_spec=tech_spec,
            quotation=quotation,
            design_formulas=design.formula_steps,
            cost_formulas=cost.formula_steps,
        )

    def generate_excel(
        self,
        result: EngineeringResult,
        output_path: Optional[Path] = None,
    ) -> Path:
        """Generate linked Excel workbook."""
        if output_path is None:
            output_path = self.excel_generator.default_output_path(
                result.quotation["quotation_no"]
            )
        return self.excel_generator.generate(
            result.customer_input,
            result.historical_match,
            result.design,
            result.bom,
            result.cost,
            result.technical_spec,
            result.quotation,
            output_path,
        )

    def generate_technical_spec_pdf(
        self,
        result: EngineeringResult,
        output_path: Optional[Path] = None,
    ) -> Path:
        if output_path is None:
            out = Path(__file__).resolve().parent / "output"
            out.mkdir(exist_ok=True)
            output_path = out / f"TechSpec_{result.technical_spec['document_ref']}.pdf"
        return self.pdf_generator.generate_technical_spec(
            result.technical_spec, output_path
        )

    def generate_quotation_pdf(
        self,
        result: EngineeringResult,
        output_path: Optional[Path] = None,
    ) -> Path:
        if output_path is None:
            out = Path(__file__).resolve().parent / "output"
            out.mkdir(exist_ok=True)
            output_path = out / f"Quotation_{result.quotation['quotation_no']}.pdf"
        return self.pdf_generator.generate_quotation(result.quotation, output_path)
