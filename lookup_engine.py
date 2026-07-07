"""
Historical design lookup engine with weighted scoring.

Score = w_eh * |EH diff| + w_hl * |Head Load diff| + w_rh * |RH diff|
Weights are loaded from the scoring_weights master table.
"""

from __future__ import annotations

from typing import Optional

from database import Database
from models import CustomerInput, HistoricalDesign


class LookupEngine:
    """Finds the best matching historical mast design for customer requirements."""

    def __init__(self, db: Database) -> None:
        self._db = db

    def find_best_match(
        self,
        customer: CustomerInput,
        mast_type_filter: Optional[str] = None,
    ) -> HistoricalDesign:
        """
        Search all historical designs and return the minimum weighted score match.

        Optionally filter by mast type before scoring.
        """
        weights = self._db.get_scoring_weights()
        w_eh = weights.get("erected_height", 1.0)
        w_hl = weights.get("head_load", 1.0)
        w_rh = weights.get("retracted_height", 1.0)

        candidates = self._db.get_all_historical_designs()

        if mast_type_filter:
            filtered = [
                c
                for c in candidates
                if c.get("mast_type") and mast_type_filter.lower() in str(c["mast_type"]).lower()
            ]
            if filtered:
                candidates = filtered

        if not candidates:
            raise ValueError("No historical designs available in database")

        best: Optional[tuple[float, dict]] = None
        for record in candidates:
            score = self._calculate_score(record, customer, w_eh, w_hl, w_rh)
            if best is None or score < best[0]:
                best = (score, record)

        assert best is not None
        score, record = best
        return self._to_historical_design(record, score)

    def rank_matches(
        self,
        customer: CustomerInput,
        top_n: int = 10,
    ) -> list[HistoricalDesign]:
        """Return top N historical matches sorted by score ascending."""
        weights = self._db.get_scoring_weights()
        w_eh = weights.get("erected_height", 1.0)
        w_hl = weights.get("head_load", 1.0)
        w_rh = weights.get("retracted_height", 1.0)

        scored: list[tuple[float, dict]] = []
        for record in self._db.get_all_historical_designs():
            score = self._calculate_score(record, customer, w_eh, w_hl, w_rh)
            scored.append((score, record))

        scored.sort(key=lambda x: x[0])
        return [self._to_historical_design(r, s) for s, r in scored[:top_n]]

    @staticmethod
    def _calculate_score(
        record: dict,
        customer: CustomerInput,
        w_eh: float,
        w_hl: float,
        w_rh: float,
    ) -> float:
        eh_diff = abs(float(record.get("erected_height") or 0) - customer.erected_height)
        hl_diff = abs(float(record.get("head_load") or 0) - customer.head_load)
        rh_diff = abs(float(record.get("retracted_height") or 0) - customer.retracted_height)
        return w_eh * eh_diff + w_hl * hl_diff + w_rh * rh_diff

    @staticmethod
    def _to_historical_design(record: dict, score: float) -> HistoricalDesign:
        return HistoricalDesign(
            id=int(record["id"]),
            type=str(record.get("type") or ""),
            base_plate=float(record.get("base_plate") or 0),
            top_space=float(record.get("top_space") or 0),
            sections=int(record.get("sections") or 0),
            gc_lc_height=float(record.get("gc_lc_height") or 0),
            retracted_height=float(record.get("retracted_height") or 0),
            section_length=float(record.get("section_length") or 0),
            lapp=float(record.get("lapp") or 0),
            effective_length=float(record.get("effective_length") or 0),
            erected_height=float(record.get("erected_height") or 0),
            pipe_size=str(record.get("pipe_size") or ""),
            pipe_range=str(record.get("pipe_range") or record.get("pipe_size") or ""),
            head_load=float(record.get("head_load") or 0),
            historical_price=float(record.get("historical_price") or 0),
            mast_details=str(record.get("mast_details") or ""),
            match_score=score,
            wind_area=record.get("wind_area"),
            wind_speed=record.get("wind_speed"),
            guyed_unguyed=record.get("guyed_unguyed"),
            ground_vehicle=record.get("ground_vehicle"),
            mast_type=record.get("mast_type"),
        )
