"""
PDF generation for Technical Specification and Quotation using ReportLab.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)


class PDFGenerator:
    """Generates PDF documents for technical spec and quotation."""

    def __init__(self) -> None:
        self.styles = getSampleStyleSheet()
        self.title_style = ParagraphStyle(
            "TechSpecTitle",
            parent=self.styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=14,
            alignment=TA_CENTER,
            spaceAfter=6,
        )
        self.subtitle_style = ParagraphStyle(
            "TechSpecSubtitle",
            parent=self.styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=11,
            alignment=TA_CENTER,
            spaceAfter=4,
        )
        self.model_style = ParagraphStyle(
            "TechSpecModel",
            parent=self.styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=10,
            alignment=TA_CENTER,
            spaceAfter=12,
        )
        self.section_style = ParagraphStyle(
            "Section",
            parent=self.styles["Heading2"],
            fontName="Helvetica-Bold",
            fontSize=11,
            spaceBefore=12,
            spaceAfter=6,
            alignment=TA_LEFT,
        )
        self.bullet_style = ParagraphStyle(
            "Bullet",
            parent=self.styles["Normal"],
            fontSize=10,
            leftIndent=12,
            spaceAfter=3,
        )

    def generate_technical_spec(
        self,
        tech_spec: dict[str, Any],
        output_path: Path | str,
    ) -> Path:
        """Generate Technical Specification PDF in client document format."""
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)

        doc = SimpleDocTemplate(
            str(output_path),
            pagesize=A4,
            rightMargin=18 * mm,
            leftMargin=18 * mm,
            topMargin=18 * mm,
            bottomMargin=18 * mm,
        )
        story: list[Any] = []

        story.append(Paragraph(tech_spec.get("title", "Technical Specification"), self.title_style))
        story.append(Paragraph(tech_spec.get("mast_title", ""), self.subtitle_style))
        story.append(Paragraph(f"Model No.: {tech_spec.get('model_no', '')}", self.model_style))
        story.append(Spacer(1, 4))

        parameters = tech_spec.get("parameters", [])
        if parameters:
            table_data: list[list[Any]] = [["S.No", "Parameter", "Specification"]]

            for row_idx, param in enumerate(parameters, start=1):
                spec_text = str(param.get("specification", ""))
                highlight = param.get("highlight")
                if highlight and highlight in spec_text:
                    before, _, after = spec_text.partition(highlight)
                    spec_para = Paragraph(
                        f'{_escape_xml(before)}<font backColor="#FFFF00">{_escape_xml(highlight)}</font>{_escape_xml(after)}',
                        ParagraphStyle("SpecCell", parent=self.styles["Normal"], fontSize=9),
                    )
                else:
                    spec_para = Paragraph(
                        _escape_xml(spec_text),
                        ParagraphStyle("SpecCell", parent=self.styles["Normal"], fontSize=9),
                    )
                table_data.append([
                    str(param.get("sno", row_idx)),
                    str(param.get("parameter", "")),
                    spec_para,
                ])

            col_widths = [18 * mm, 55 * mm, 107 * mm]
            table = Table(table_data, colWidths=col_widths, repeatRows=1)
            table.setStyle(TableStyle([
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("ALIGN", (0, 0), (0, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ]))
            story.append(table)

        deliverables = tech_spec.get("deliverables", [])
        if deliverables:
            story.append(Spacer(1, 10))
            story.append(Paragraph("Deliverables", self.section_style))
            for item in deliverables:
                story.append(Paragraph(f"• {_escape_xml(str(item))}", self.bullet_style))

        packing = tech_spec.get("packing", [])
        if packing:
            story.append(Spacer(1, 8))
            story.append(Paragraph("Packing", self.section_style))
            for item in packing:
                story.append(Paragraph(f"• {_escape_xml(str(item))}", self.bullet_style))

        doc.build(story)
        return output_path

    def generate_quotation(
        self,
        quotation: dict[str, Any],
        output_path: Path | str,
    ) -> Path:
        """Generate Quotation PDF."""
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)

        doc = SimpleDocTemplate(
            str(output_path),
            pagesize=A4,
            rightMargin=20 * mm,
            leftMargin=20 * mm,
            topMargin=20 * mm,
            bottomMargin=20 * mm,
        )
        story = []

        story.append(Paragraph(quotation.get("company_name", ""), self.title_style))
        story.append(Paragraph("QUOTATION", self.section_style))
        story.append(Paragraph(f"No: {quotation.get('quotation_no', '')}", self.styles["Normal"]))
        story.append(Paragraph(f"Date: {quotation.get('date', '')}", self.styles["Normal"]))
        story.append(Paragraph(f"Valid Until: {quotation.get('valid_until', '')}", self.styles["Normal"]))
        story.append(Spacer(1, 10))

        story.append(Paragraph(quotation.get("subject", ""), self.styles["Normal"]))
        story.append(Spacer(1, 10))

        design = quotation.get("design_summary", {})
        if design:
            story.append(Paragraph("Design Summary", self.section_style))
            story.append(self._dict_table({k: v for k, v in design.items()}))
            story.append(Spacer(1, 8))

        story.append(Paragraph("Cost Breakdown (INR)", self.section_style))
        story.append(self._dict_table(quotation.get("cost_breakdown", {})))
        story.append(Spacer(1, 8))

        price = quotation.get("final_selling_price", 0)
        story.append(
            Paragraph(
                f"<b>Final Selling Price: INR {price:,.2f}</b>",
                self.styles["Normal"],
            )
        )
        story.append(Spacer(1, 12))

        terms = quotation.get("terms", [])
        if terms:
            story.append(Paragraph("Terms & Conditions", self.section_style))
            for term in terms:
                story.append(Paragraph(f"• {term}", self.styles["Normal"]))

        doc.build(story)
        return output_path

    def _dict_table(self, data: dict) -> Table:
        rows = [[str(k).replace("_", " ").title(), str(v)] for k, v in data.items()]
        return self._data_table(rows)

    def _data_table(self, data: list[list[str]]) -> Table:
        table = Table(data, colWidths=[80 * mm, 90 * mm])
        style = TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 9),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F2F2")]),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ])
        table.setStyle(style)
        return table


def _escape_xml(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )
