# Telescopic Pneumatic Mast Design & BOM Automation

Production engineering configurator for telescopic pneumatic mast design, historical matching, BOM generation, costing, and quotation.

## Features

- **Customer requirement input** — EH, RH, head load, wind, mounting type
- **Historical design matching** — weighted scoring across 208 designs
- **Engineering calculations** — top space, GC+LC, section/effective length, erected height
- **Tube sequence generation** — standard OD progression from pipe range
- **Complete BOM** — tubes + per-section components + accessories
- **Cost estimation** — material, packing, production, margin, GST
- **Excel workbook** — 11 linked sheets with formulas
- **PDF output** — technical specification and quotation
- **Streamlit dashboard** — professional engineering UI

## Quick Start

```bash
cd mast_automation
pip install -r requirements.txt
python main.py --seed      # Generate master data (first time)
python main.py             # Launch GUI
python main.py --cli       # Terminal demo
```

## Project Structure

```
mast_automation/
├── main.py              # Entry point
├── gui.py               # Streamlit dashboard
├── configurator.py      # Application orchestrator
├── database.py          # SQLite + Excel import
├── lookup_engine.py     # Historical matching
├── design_engine.py     # Engineering calculations
├── tube_generator.py    # Tube sequence from pipe range
├── bom_generator.py     # Bill of materials
├── cost_engine.py       # Cost calculation
├── quotation_engine.py  # Quotation builder
├── technical_spec.py    # Technical specification
├── excel_generator.py   # OpenPyXL workbook
├── pdf_generator.py     # ReportLab PDFs
├── models.py            # Domain dataclasses
├── seed_data.py         # Master data generator
└── data/                # Excel master tables
```

## Master Data

All engineering logic is driven by master tables — no hardcoded business rules:

| File | Purpose |
|------|---------|
| `engineering_rules.xlsx` | Top space, GC+LC multipliers, margin, GST |
| `scoring_weights.xlsx` | Historical match weighting |
| `tube_progression.xlsx` | Standard OD sequence |
| `historical_database.xlsx` | 208 historical designs |
| `tube_master.xlsx` | Tube OD, weight, rates |
| `component_master.xlsx` | Piston, collars, rings, etc. |
| `accessory_master.xlsx` | Seals, compressor, guy rope, etc. |
| `packing_master.xlsx` | Production, finishing, freight |

Replace Excel files in `data/` with your production master data and click **Reload Master Data** in the GUI sidebar.

## Engineering Rules

Rules are loaded from `engineering_rules` table:

- **Top Space**: default 80 mm, minimum 30 mm
- **GC+LC**: `(Sections-1) × 55` if max OD ≤ 120, else `× 60`; export masts use `× 76`
- **Section Length** = RH − Base Plate − Top Space − GC+LC
- **Effective Length** = Section Length − LAPP
- **Erected Height** = Effective Length × Sections + Top Space + Base Plate

## License

Internal engineering use.
