"""
SQLite database layer for mast engineering configurator.

Handles schema creation, Excel master-data import, and data access.
All engineering constants are loaded from master tables — nothing hardcoded here.
"""

from __future__ import annotations

import sqlite3
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Generator, Optional

import pandas as pd

# Default paths relative to project root
PROJECT_ROOT = Path(__file__).resolve().parent
DATA_DIR = PROJECT_ROOT / "data"
DEFAULT_DB_PATH = DATA_DIR / "mast_engineering.db"


class Database:
    """SQLite repository for mast engineering master and historical data."""

    def __init__(self, db_path: Path | str | None = None) -> None:
        self.db_path = Path(db_path) if db_path else DEFAULT_DB_PATH
        self.db_path.parent.mkdir(parents=True, exist_ok=True)

    @contextmanager
    def connection(self) -> Generator[sqlite3.Connection, None, None]:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        try:
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def initialize(self) -> None:
        """Create all tables if they do not exist."""
        with self.connection() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS engineering_rules (
                    rule_key   TEXT PRIMARY KEY,
                    rule_value REAL NOT NULL,
                    rule_text  TEXT,
                    description TEXT
                );

                CREATE TABLE IF NOT EXISTS scoring_weights (
                    parameter  TEXT PRIMARY KEY,
                    weight     REAL NOT NULL DEFAULT 1.0,
                    description TEXT
                );

                CREATE TABLE IF NOT EXISTS tube_progression (
                    sequence_order INTEGER PRIMARY KEY,
                    od             REAL NOT NULL UNIQUE
                );

                CREATE TABLE IF NOT EXISTS historical_designs (
                    id                 INTEGER PRIMARY KEY AUTOINCREMENT,
                    type               TEXT,
                    base_plate         REAL,
                    top_space          REAL,
                    sections           INTEGER,
                    gc_lc_height       REAL,
                    retracted_height   REAL,
                    section_length     REAL,
                    lapp               REAL,
                    effective_length   REAL,
                    erected_height     REAL,
                    pipe_size          TEXT,
                    pipe_range         TEXT,
                    head_load          REAL,
                    wind_area          REAL,
                    wind_speed         REAL,
                    guyed_unguyed      TEXT,
                    ground_vehicle     TEXT,
                    mast_type          TEXT,
                    historical_price   REAL,
                    mast_details       TEXT
                );

                CREATE TABLE IF NOT EXISTS tube_master (
                    od              REAL PRIMARY KEY,
                    inner_diameter  REAL,
                    area_mm2        REAL,
                    weight          REAL NOT NULL,
                    rate_factor     REAL,
                    tube_rate       REAL NOT NULL
                );

                CREATE TABLE IF NOT EXISTS component_master (
                    id              INTEGER PRIMARY KEY AUTOINCREMENT,
                    component_name  TEXT NOT NULL,
                    od_min          REAL,
                    od_max          REAL,
                    unit_rate       REAL NOT NULL,
                    unit            TEXT DEFAULT 'Nos',
                    per_section     INTEGER DEFAULT 1,
                    quantity_multiplier REAL DEFAULT 1.0,
                    applies_per_section INTEGER DEFAULT 0
                );

                CREATE TABLE IF NOT EXISTS accessory_master (
                    accessory_name TEXT PRIMARY KEY,
                    unit_rate      REAL NOT NULL,
                    unit           TEXT DEFAULT 'Nos',
                    default_qty    REAL DEFAULT 1.0,
                    scale_by_sections INTEGER DEFAULT 0,
                    base_qty       REAL DEFAULT 0.0,
                    qty_per_section REAL DEFAULT 0.0,
                    qty_rule       TEXT DEFAULT 'fixed'
                );

                CREATE TABLE IF NOT EXISTS additional_accessory_master (
                    accessory_name TEXT PRIMARY KEY,
                    unit_rate      REAL NOT NULL,
                    unit           TEXT DEFAULT 'Nos'
                );

                CREATE TABLE IF NOT EXISTS packing_master (
                    category  TEXT PRIMARY KEY,
                    rate      REAL NOT NULL,
                    rate_type TEXT DEFAULT 'fixed',
                    description TEXT
                );

                CREATE TABLE IF NOT EXISTS head_load_top_section (
                    id              INTEGER PRIMARY KEY AUTOINCREMENT,
                    head_load_max   REAL NOT NULL,
                    top_section_od  REAL NOT NULL,
                    max_eh_mm       REAL NOT NULL,
                    description     TEXT
                );
                """
            )

    def import_all_from_excel(self, data_dir: Path | None = None) -> None:
        """Import all master Excel files from the data directory."""
        data_dir = data_dir or DATA_DIR
        self.initialize()
        self._migrate_schema()
        self._import_engineering_rules(data_dir / "engineering_rules.xlsx")
        self._import_scoring_weights(data_dir / "scoring_weights.xlsx")
        self._import_tube_progression(data_dir / "tube_progression.xlsx")
        self._import_historical(data_dir / "historical_database.xlsx")
        self._import_tube_master(data_dir / "tube_master.xlsx")
        self._import_component_master(data_dir / "component_master.xlsx")
        self._import_accessory_master(data_dir / "accessory_master.xlsx")
        self._import_additional_accessory_master(data_dir / "additional_accessory_master.xlsx")
        self._import_packing_master(data_dir / "packing_master.xlsx")
        self._import_head_load_top_section(data_dir / "head_load_top_section.xlsx")

    def _migrate_schema(self) -> None:
        """Upgrade schema when master tables gain new columns."""
        with self.connection() as conn:
            if not self._table_has_column(conn, "tube_master", "inner_diameter"):
                conn.execute("DROP TABLE IF EXISTS tube_master")
                conn.execute(
                    """
                    CREATE TABLE tube_master (
                        od              REAL PRIMARY KEY,
                        inner_diameter  REAL,
                        area_mm2        REAL,
                        weight          REAL NOT NULL,
                        rate_factor     REAL,
                        tube_rate       REAL NOT NULL
                    )
                    """
                )
            if not self._table_has_column(conn, "accessory_master", "qty_rule"):
                conn.execute("DROP TABLE IF EXISTS accessory_master")
                conn.execute(
                    """
                    CREATE TABLE accessory_master (
                        accessory_name TEXT PRIMARY KEY,
                        unit_rate      REAL NOT NULL,
                        unit           TEXT DEFAULT 'Nos',
                        default_qty    REAL DEFAULT 1.0,
                        scale_by_sections INTEGER DEFAULT 0,
                        base_qty       REAL DEFAULT 0.0,
                        qty_per_section REAL DEFAULT 0.0,
                        qty_rule       TEXT DEFAULT 'fixed'
                    )
                    """
                )
            if not self._table_has_table(conn, "additional_accessory_master"):
                conn.execute(
                    """
                    CREATE TABLE additional_accessory_master (
                        accessory_name TEXT PRIMARY KEY,
                        unit_rate      REAL NOT NULL,
                        unit           TEXT DEFAULT 'Nos'
                    )
                    """
                )
            if self._table_has_column(conn, "historical_designs", "ground_underground"):
                conn.execute(
                    "ALTER TABLE historical_designs RENAME COLUMN ground_underground TO guyed_unguyed"
                )

    @staticmethod
    def _table_has_table(conn: sqlite3.Connection, table: str) -> bool:
        row = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name=?",
            (table,),
        ).fetchone()
        return row is not None

    @staticmethod
    def _table_has_column(conn: sqlite3.Connection, table: str, column: str) -> bool:
        rows = conn.execute(f"PRAGMA table_info({table})").fetchall()
        if not rows:
            return False
        return any(r[1] == column for r in rows)

    def _read_excel(self, path: Path) -> pd.DataFrame:
        if not path.exists():
            raise FileNotFoundError(f"Master data file not found: {path}")
        return pd.read_excel(path)

    def _import_engineering_rules(self, path: Path) -> None:
        df = self._read_excel(path)
        with self.connection() as conn:
            conn.execute("DELETE FROM engineering_rules")
            for _, row in df.iterrows():
                conn.execute(
                    """
                    INSERT INTO engineering_rules (rule_key, rule_value, rule_text, description)
                    VALUES (?, ?, ?, ?)
                    """,
                    (
                        str(row["rule_key"]),
                        float(row["rule_value"]) if pd.notna(row.get("rule_value")) else 0.0,
                        str(row["rule_text"]) if pd.notna(row.get("rule_text")) else None,
                        str(row["description"]) if pd.notna(row.get("description")) else None,
                    ),
                )

    def _import_scoring_weights(self, path: Path) -> None:
        df = self._read_excel(path)
        with self.connection() as conn:
            conn.execute("DELETE FROM scoring_weights")
            for _, row in df.iterrows():
                conn.execute(
                    """
                    INSERT INTO scoring_weights (parameter, weight, description)
                    VALUES (?, ?, ?)
                    """,
                    (
                        str(row["parameter"]),
                        float(row["weight"]),
                        str(row["description"]) if pd.notna(row.get("description")) else None,
                    ),
                )

    def _import_tube_progression(self, path: Path) -> None:
        df = self._read_excel(path)
        with self.connection() as conn:
            conn.execute("DELETE FROM tube_progression")
            for _, row in df.iterrows():
                conn.execute(
                    "INSERT INTO tube_progression (sequence_order, od) VALUES (?, ?)",
                    (int(row["sequence_order"]), float(row["od"])),
                )

    def _import_historical(self, path: Path) -> None:
        df = self._read_excel(path)
        col_map = {
            "Type": "type",
            "Base Plate": "base_plate",
            "Top Space": "top_space",
            "Sections": "sections",
            "GC+LC Height": "gc_lc_height",
            "Retracted Height": "retracted_height",
            "Section Length": "section_length",
            "LAPP": "lapp",
            "Effective Length": "effective_length",
            "Erected Height": "erected_height",
            "Pipe Size": "pipe_size",
            "Pipe Range": "pipe_range",
            "Head Load": "head_load",
            "Wind Area": "wind_area",
            "Wind Speed": "wind_speed",
            "Guyed/Unguyed": "guyed_unguyed",
            "Ground/Underground": "guyed_unguyed",
            "Ground/Vehicle": "ground_vehicle",
            "Mast Type": "mast_type",
            "Historical Price": "historical_price",
            "Mast Details": "mast_details",
        }
        df = df.rename(columns={k: v for k, v in col_map.items() if k in df.columns})
        with self.connection() as conn:
            conn.execute("DELETE FROM historical_designs")
            for _, row in df.iterrows():
                conn.execute(
                    """
                    INSERT INTO historical_designs (
                        type, base_plate, top_space, sections, gc_lc_height,
                        retracted_height, section_length, lapp, effective_length,
                        erected_height, pipe_size, pipe_range, head_load, wind_area,
                        wind_speed, guyed_unguyed, ground_vehicle, mast_type,
                        historical_price, mast_details
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        _safe_str(row.get("type")),
                        _safe_float(row.get("base_plate")),
                        _safe_float(row.get("top_space")),
                        _safe_int(row.get("sections")),
                        _safe_float(row.get("gc_lc_height")),
                        _safe_float(row.get("retracted_height")),
                        _safe_float(row.get("section_length")),
                        _safe_float(row.get("lapp")),
                        _safe_float(row.get("effective_length")),
                        _safe_float(row.get("erected_height")),
                        _safe_str(row.get("pipe_size")),
                        _safe_str(row.get("pipe_range") or row.get("pipe_size")),
                        _safe_float(row.get("head_load")),
                        _safe_float(row.get("wind_area")),
                        _safe_float(row.get("wind_speed")),
                        _normalize_guyed_unguyed(row.get("guyed_unguyed")),
                        _safe_str(row.get("ground_vehicle")),
                        _safe_str(row.get("mast_type")),
                        _safe_float(row.get("historical_price")),
                        _safe_str(row.get("mast_details")),
                    ),
                )

    def _import_tube_master(self, path: Path) -> None:
        df = self._read_excel(path)
        with self.connection() as conn:
            conn.execute("DELETE FROM tube_master")
            for _, row in df.iterrows():
                conn.execute(
                    """
                    INSERT INTO tube_master
                        (od, inner_diameter, area_mm2, weight, rate_factor, tube_rate)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (
                        float(row["OD"]),
                        _safe_float(row.get("ID")),
                        _safe_float(row.get("Area mm2")),
                        float(row.get("Weight kg/m") or row.get("Weight")),
                        _safe_float(row.get("Rate Factor")),
                        float(row["Tube Rate"]),
                    ),
                )

    def _import_component_master(self, path: Path) -> None:
        df = self._read_excel(path)
        with self.connection() as conn:
            conn.execute("DELETE FROM component_master")
            for _, row in df.iterrows():
                conn.execute(
                    """
                    INSERT INTO component_master (
                        component_name, od_min, od_max, unit_rate, unit,
                        per_section, quantity_multiplier, applies_per_section
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        str(row["Component Name"]),
                        _safe_float(row.get("OD Min")),
                        _safe_float(row.get("OD Max")),
                        float(row["Unit Rate"]),
                        str(row.get("Unit", "Nos")),
                        int(row.get("Per Section", 1)),
                        float(row.get("Quantity Multiplier", 1.0)),
                        int(row.get("Applies Per Section", 0)),
                    ),
                )

    def _import_accessory_master(self, path: Path) -> None:
        df = self._read_excel(path)
        with self.connection() as conn:
            conn.execute("DELETE FROM accessory_master")
            for _, row in df.iterrows():
                conn.execute(
                    """
                    INSERT INTO accessory_master (
                        accessory_name, unit_rate, unit, default_qty,
                        scale_by_sections, base_qty, qty_per_section, qty_rule
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        str(row["Accessory Name"]),
                        float(row["Unit Rate"]),
                        str(row.get("Unit", "Nos")),
                        float(row.get("Default Qty", 1.0)),
                        int(row.get("Scale By Sections", 0)),
                        float(row.get("Base Qty", 0)),
                        float(row.get("Qty Per Section", 0)),
                        str(row.get("Qty Rule", "fixed")),
                    ),
                )

    def _import_additional_accessory_master(self, path: Path) -> None:
        df = self._read_excel(path)
        with self.connection() as conn:
            conn.execute("DELETE FROM additional_accessory_master")
            for _, row in df.iterrows():
                conn.execute(
                    """
                    INSERT INTO additional_accessory_master
                        (accessory_name, unit_rate, unit)
                    VALUES (?, ?, ?)
                    """,
                    (
                        str(row["Accessory Name"]),
                        float(row["Unit Rate"]),
                        str(row.get("Unit", "Nos")),
                    ),
                )

    def _import_packing_master(self, path: Path) -> None:
        df = self._read_excel(path)
        with self.connection() as conn:
            conn.execute("DELETE FROM packing_master")
            for _, row in df.iterrows():
                conn.execute(
                    """
                    INSERT INTO packing_master (category, rate, rate_type, description)
                    VALUES (?, ?, ?, ?)
                    """,
                    (
                        str(row["Category"]),
                        float(row["Rate"]),
                        str(row.get("Rate Type", "fixed")),
                        str(row["Description"]) if pd.notna(row.get("Description")) else None,
                    ),
                )

    def _import_head_load_top_section(self, path: Path) -> None:
        df = self._read_excel(path)
        with self.connection() as conn:
            conn.execute("DELETE FROM head_load_top_section")
            for _, row in df.iterrows():
                conn.execute(
                    """
                    INSERT INTO head_load_top_section
                        (head_load_max, top_section_od, max_eh_mm, description)
                    VALUES (?, ?, ?, ?)
                    """,
                    (
                        float(row["Head Load Max (Kg)"]),
                        float(row["Top Section OD (mm)"]),
                        float(row.get("Max EH (mm)", 21000)),
                        str(row["Description"]) if pd.notna(row.get("Description")) else None,
                    ),
                )

    # ------------------------------------------------------------------ queries

    def get_rule(self, key: str) -> float:
        with self.connection() as conn:
            row = conn.execute(
                "SELECT rule_value FROM engineering_rules WHERE rule_key = ?", (key,)
            ).fetchone()
        if row is None:
            raise KeyError(f"Engineering rule not found: {key}")
        return float(row["rule_value"])

    def get_rule_text(self, key: str) -> Optional[str]:
        with self.connection() as conn:
            row = conn.execute(
                "SELECT rule_text FROM engineering_rules WHERE rule_key = ?", (key,)
            ).fetchone()
        return str(row["rule_text"]) if row and row["rule_text"] else None

    def get_scoring_weights(self) -> dict[str, float]:
        with self.connection() as conn:
            rows = conn.execute("SELECT parameter, weight FROM scoring_weights").fetchall()
        return {str(r["parameter"]): float(r["weight"]) for r in rows}

    def get_tube_progression(self) -> list[int]:
        with self.connection() as conn:
            rows = conn.execute(
                "SELECT od FROM tube_progression ORDER BY sequence_order"
            ).fetchall()
        return [int(r["od"]) for r in rows]

    def get_all_historical_designs(self) -> list[dict[str, Any]]:
        with self.connection() as conn:
            rows = conn.execute("SELECT * FROM historical_designs").fetchall()
        return [dict(r) for r in rows]

    def get_historical_design(self, design_id: int) -> dict[str, Any]:
        with self.connection() as conn:
            row = conn.execute(
                "SELECT * FROM historical_designs WHERE id = ?", (design_id,)
            ).fetchone()
        if row is None:
            raise ValueError(f"Historical design {design_id} not found")
        return dict(row)

    def get_tube_master(self) -> list[dict[str, Any]]:
        with self.connection() as conn:
            rows = conn.execute("SELECT * FROM tube_master ORDER BY od").fetchall()
        return [dict(r) for r in rows]

    def get_tube_by_od(self, od: float) -> dict[str, Any]:
        with self.connection() as conn:
            row = conn.execute("SELECT * FROM tube_master WHERE od = ?", (od,)).fetchone()
        if row is None:
            raise ValueError(f"Tube OD {od} not found in tube master")
        return dict(row)

    def get_per_section_component_names(self) -> list[str]:
        """Return distinct component names flagged as per-section in master."""
        with self.connection() as conn:
            rows = conn.execute(
                """
                SELECT DISTINCT component_name FROM component_master
                WHERE applies_per_section = 1
                ORDER BY component_name
                """
            ).fetchall()
        return [str(r["component_name"]) for r in rows]

    def get_components(self) -> list[dict[str, Any]]:
        with self.connection() as conn:
            rows = conn.execute("SELECT * FROM component_master").fetchall()
        return [dict(r) for r in rows]

    def get_component_rate(self, component_name: str, od: float) -> dict[str, Any]:
        with self.connection() as conn:
            row = conn.execute(
                """
                SELECT * FROM component_master
                WHERE component_name = ?
                  AND (od_min IS NULL OR ? >= od_min)
                  AND (od_max IS NULL OR ? <= od_max)
                ORDER BY od_min IS NULL, od_min DESC
                LIMIT 1
                """,
                (component_name, od, od),
            ).fetchone()
        if row is None:
            raise ValueError(f"No rate for component '{component_name}' at OD {od}")
        return dict(row)

    def get_accessories(self) -> list[dict[str, Any]]:
        with self.connection() as conn:
            rows = conn.execute("SELECT * FROM accessory_master").fetchall()
        return [dict(r) for r in rows]

    def get_additional_accessories(self) -> list[dict[str, Any]]:
        with self.connection() as conn:
            rows = conn.execute(
                "SELECT * FROM additional_accessory_master ORDER BY accessory_name"
            ).fetchall()
        return [dict(r) for r in rows]

    @staticmethod
    def calculate_accessory_qty(accessory: dict, sections: int) -> float:
        """
        Calculate accessory quantity from master rules.

        Rules (qty_rule column):
          fixed          — default_qty only
          per_section    — default_qty × sections (legacy scale_by_sections)
          base_plus_per_section — base_qty + qty_per_section × sections
            (client BOM: Cable Strapping Strip = 4 + 1×sections → 14 for 10 sections)
        """
        rule = str(accessory.get("qty_rule") or "fixed").lower().strip()

        if rule == "base_plus_per_section":
            base = float(accessory.get("base_qty") or 0)
            per = float(accessory.get("qty_per_section") or 0)
            return base + per * sections

        if rule == "per_section" or int(accessory.get("scale_by_sections") or 0):
            return float(accessory.get("default_qty") or 1) * sections

        return float(accessory.get("default_qty") or 1)

    def get_packing_rates(self) -> dict[str, dict[str, Any]]:
        with self.connection() as conn:
            rows = conn.execute("SELECT * FROM packing_master").fetchall()
        return {str(r["category"]): dict(r) for r in rows}

    def get_head_load_top_section_table(self) -> list[dict[str, Any]]:
        with self.connection() as conn:
            rows = conn.execute(
                """
                SELECT * FROM head_load_top_section
                ORDER BY head_load_max ASC
                """
            ).fetchall()
        return [dict(r) for r in rows]

    def lookup_top_section_od(self, head_load_kg: float, erected_height_mm: float) -> Optional[int]:
        """
        Lookup assumed top section OD from head load table (upto 21m masts).

        Uses largest head_load_max threshold that is still >= customer head load
        (conservative — higher load rating selected).
        """
        try:
            max_eh = self.get_rule("head_load_top_section_max_eh_mm")
        except KeyError:
            max_eh = 21000.0

        if erected_height_mm > max_eh:
            return None

        rows = self.get_head_load_top_section_table()
        if not rows:
            return None

        eligible = [r for r in rows if float(r["head_load_max"]) >= head_load_kg]
        if not eligible:
            # Load exceeds table — use highest rating
            chosen = rows[-1]
        else:
            chosen = min(eligible, key=lambda r: float(r["head_load_max"]))

        return int(float(chosen["top_section_od"]))

    def count_historical_designs(self) -> int:
        with self.connection() as conn:
            row = conn.execute("SELECT COUNT(*) AS cnt FROM historical_designs").fetchone()
        return int(row["cnt"])


def _normalize_guyed_unguyed(value: Any) -> Optional[str]:
    text = _safe_str(value)
    if not text:
        return None
    lower = text.lower()
    if lower in ("ground", "guyed"):
        return "Guyed"
    if lower in ("underground", "unguyed", "un-guyed"):
        return "Unguyed"
    return text


def _safe_float(value: Any) -> Optional[float]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    return float(value)


def _safe_int(value: Any) -> Optional[int]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    return int(value)


def _safe_str(value: Any) -> Optional[str]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    return str(value).strip()


def ensure_database(data_dir: Path | None = None, db_path: Path | None = None) -> Database:
    """Initialize database and import master data if empty."""
    db = Database(db_path)
    db.initialize()
    if db.count_historical_designs() == 0:
        db.import_all_from_excel(data_dir)
    return db
