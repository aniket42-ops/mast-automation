"""
Telescopic Pneumatic Mast Design & BOM Automation
Main entry point.

Usage:
    python main.py              # Launch Streamlit GUI
    python main.py --seed       # Generate master data Excel files
    python main.py --cli        # Run CLI demo with sample input
"""

from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

from configurator import MastConfigurator
from database import ensure_database
from models import CustomerInput


def run_gui() -> None:
    """Launch Streamlit dashboard."""
    gui_path = Path(__file__).resolve().parent / "gui.py"
    subprocess.run([sys.executable, "-m", "streamlit", "run", str(gui_path)], check=True)


def run_seed() -> None:
    """Generate master data Excel files."""
    from seed_data import main as seed_main
    seed_main()
    db = ensure_database()
    db.import_all_from_excel()
    print(f"Database initialized with {db.count_historical_designs()} historical designs.")


def run_cli_demo() -> None:
    """Run a sample engineering workflow in the terminal."""
    print("=" * 60)
    print("Telescopic Pneumatic Mast Configurator — CLI Demo")
    print("=" * 60)

    customer = CustomerInput(
        erected_height=6000,
        retracted_height=1800,
        head_load=50,
        wind_area=2.5,
        wind_speed=150,
        guyed_unguyed="Guyed",
        ground_vehicle="Vehicle",
        mast_type="Standard Pneumatic",
    )

    configurator = MastConfigurator()
    result = configurator.run_full_engineering(customer, "Demo Customer")

    print(f"\nHistorical Match ID: {result.historical_match.id}")
    print(f"Match Score: {result.historical_match.match_score:.1f}")
    print(f"Sections: {result.design.sections}")
    print(f"Pipe Range: {result.design.pipe_range}")
    print(f"Tube Sequence: {' -> '.join(map(str, result.design.pipe_sequence))}")
    print(f"Calculated EH: {result.design.erected_height} mm")
    print(f"BOM Line Items: {len(result.bom)}")
    print(f"Final Selling Price: INR {result.cost.final_selling_price:,.2f}")

    excel_path = configurator.generate_excel(result)
    print(f"\nExcel workbook: {excel_path}")
    print("Done.")


def main() -> None:
    parser = argparse.ArgumentParser(description="Mast Engineering Configurator")
    parser.add_argument("--seed", action="store_true", help="Generate master data files")
    parser.add_argument("--cli", action="store_true", help="Run CLI demo")
    args = parser.parse_args()

    if args.seed:
        run_seed()
    elif args.cli:
        run_cli_demo()
    else:
        run_gui()


if __name__ == "__main__":
    main()
