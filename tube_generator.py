"""
Tube sequence generator.

For masts up to 21 m (configurable via engineering_rules):
  Top section OD is selected from head_load_top_section master table.
  Remaining sections follow standard tube progression upward from top OD.

For taller masts:
  Falls back to historical pipe range within standard progression.
"""

from __future__ import annotations

import re
from typing import Optional

from database import Database


class TubeGenerator:
    """Generates tube OD sequences for telescopic masts."""

    def __init__(self, db: Database) -> None:
        self._db = db
        self._progression: Optional[list[int]] = None

    @property
    def progression(self) -> list[int]:
        if self._progression is None:
            self._progression = self._db.get_tube_progression()
        return self._progression

    def parse_pipe_range(self, pipe_range: str) -> tuple[int, int]:
        cleaned = pipe_range.strip().lower().replace("mm", "").replace(" ", "")
        match = re.match(r"(\d+(?:\.\d+)?)-(\d+(?:\.\d+)?)", cleaned)
        if not match:
            single = re.search(r"(\d+(?:\.\d+)?)", cleaned)
            if single:
                val = int(float(single.group(1)))
                return val, val
            raise ValueError(f"Cannot parse pipe range: {pipe_range}")
        return int(float(match.group(1))), int(float(match.group(2)))

    def lookup_top_section(self, head_load_kg: float, erected_height_mm: float) -> Optional[int]:
        return self._db.lookup_top_section_od(head_load_kg, erected_height_mm)

    def generate_sequence_from_top_section(
        self,
        top_section_od: int,
        sections: int,
        pipe_range_max: Optional[int] = None,
    ) -> list[int]:
        """
        Build tube sequence starting at top (smallest) section OD.

        Takes `sections` consecutive sizes from standard progression.
        Optionally caps bottom tube at pipe_range_max from historical design.
        """
        if top_section_od not in self.progression:
            raise ValueError(
                f"Top section OD {top_section_od} not in tube progression. "
                f"Available: {self.progression}"
            )

        start_idx = self.progression.index(top_section_od)
        end_idx = start_idx + sections

        if end_idx > len(self.progression):
            raise ValueError(
                f"Cannot plan {sections} sections from top OD {top_section_od}. "
                f"Progression ends at OD {self.progression[-1]}."
            )

        sequence = self.progression[start_idx:end_idx]

        if pipe_range_max is not None and sequence[-1] > pipe_range_max:
            raise ValueError(
                f"Head-load tube plan {sequence} exceeds historical pipe range max "
                f"{pipe_range_max} mm. Increase pipe range or reduce sections."
            )

        return sequence

    def generate_sequence(
        self,
        pipe_range: str,
        sections: Optional[int] = None,
    ) -> list[int]:
        """Generate sequence from pipe range (legacy / masts above 21 m)."""
        min_od, max_od = self.parse_pipe_range(pipe_range)
        sequence = [od for od in self.progression if min_od <= od <= max_od]

        if not sequence:
            raise ValueError(
                f"No tubes in progression for range {pipe_range} "
                f"(parsed {min_od}-{max_od})"
            )

        if sections is not None:
            if sections <= len(sequence):
                sequence = sequence[:sections]
            else:
                while len(sequence) < sections:
                    sequence.append(sequence[-1])

        return sequence

    def plan_tubes(
        self,
        head_load_kg: float,
        erected_height_mm: float,
        sections: int,
        pipe_range: str,
    ) -> tuple[list[int], Optional[int], str, str]:
        """
        Plan complete tube sequence using head load rules or pipe range fallback.

        Returns:
            (sequence, top_section_od, effective_pipe_range, planning_method)
        """
        min_od, max_od = self.parse_pipe_range(pipe_range)
        top_section = self.lookup_top_section(head_load_kg, erected_height_mm)

        if top_section is not None:
            sequence = self.generate_sequence_from_top_section(
                top_section, sections, pipe_range_max=max_od
            )
            effective_range = f"{sequence[0]}-{sequence[-1]}"
            return sequence, top_section, effective_range, "head_load_top_section"

        sequence = self.generate_sequence(pipe_range, sections)
        effective_range = pipe_range
        return sequence, None, effective_range, "pipe_range"

    def sequence_to_range(self, sequence: list[int]) -> str:
        if not sequence:
            return ""
        return f"{sequence[0]}-{sequence[-1]}"

    def max_od(self, sequence: list[int]) -> int:
        return max(sequence) if sequence else 0

    def get_tube_details(self, od: int) -> dict:
        return self._db.get_tube_by_od(float(od))

    def validate_sequence_for_sections(self, sequence: list[int], sections: int) -> bool:
        return len(sequence) == sections
