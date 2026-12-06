"""Benford summary statistics for the Excel results sheet.

The engine's ``audit_benford_law`` operation adds per-row columns (leading
digit, expected frequency, deviation). Excel also needs the per-digit summary
table and an overall conformity verdict, which this module computes.

Conformity uses Nigrini's mean absolute deviation (MAD) thresholds.
"""
from __future__ import annotations

import math
from dataclasses import dataclass, asdict
from typing import List, Optional

import polars as pl

# Nigrini (2012), MAD ranges. Upper bound of each band, as a proportion.
_THRESHOLDS = {
    1: [(0.006, "Close conformity"), (0.012, "Acceptable conformity"),
        (0.015, "Marginally acceptable conformity")],
    2: [(0.0012, "Close conformity"), (0.0018, "Acceptable conformity"),
        (0.0022, "Marginally acceptable conformity")],
}
_NONCONFORMITY = "Nonconformity"


@dataclass
class DigitRow:
    digit: str
    expected_pct: float
    actual_pct: float
    count: int
    diff_pp: float
    z: float
    flag: bool


@dataclass
class BenfordSummary:
    column: str
    digits: int
    n: int
    excluded: int
    mad: float
    conformity: str
    rows: List[DigitRow]

    def to_dict(self) -> dict:
        d = asdict(self)
        d["rows"] = [asdict(r) for r in self.rows]
        return d


def _leading(value: float, digits: int) -> Optional[str]:
    if value is None or not math.isfinite(value) or value == 0:
        return None
    s = f"{abs(value):.15e}"  # scientific notation: first digits are significant
    mantissa = s.split("e")[0].replace(".", "")
    return mantissa[:digits] if len(mantissa) >= digits else None


def summarize(df: pl.DataFrame, column: str, digits: int = 1,
              min_value: float = 10.0, z_flag: float = 1.96,
              min_diff_pp: float = 1.0) -> BenfordSummary:
    """Per-digit Benford table for ``column``.

    Values with absolute value below ``min_value`` are excluded (Nigrini's
    usual practice, since small amounts distort the distribution). A digit is
    flagged when its Z statistic exceeds ``z_flag`` *and* it differs from the
    expected share by at least ``min_diff_pp`` percentage points; with large
    populations almost every digit is statistically significant, so the
    second condition keeps the flags meaningful.
    """
    if digits not in (1, 2):
        raise ValueError("digits must be 1 or 2")
    if column not in df.columns:
        raise ValueError(f"Column '{column}' not found")

    values = df[column].cast(pl.Float64, strict=False)
    total_rows = len(values)
    keep = values.drop_nulls().filter(values.drop_nulls().abs() >= min_value)
    leading = [d for d in (_leading(v, digits) for v in keep.to_list()) if d is not None]
    n = len(leading)
    excluded = total_rows - n

    domain = [str(d) for d in range(1, 10)] if digits == 1 else [str(d) for d in range(10, 100)]
    counts = {d: 0 for d in domain}
    for d in leading:
        if d in counts:
            counts[d] += 1

    rows: List[DigitRow] = []
    abs_dev_sum = 0.0
    for d in domain:
        p_exp = math.log10(1 + 1 / int(d))
        p_act = counts[d] / n if n else 0.0
        abs_dev_sum += abs(p_act - p_exp)
        if n:
            se = math.sqrt(p_exp * (1 - p_exp) / n)
            z = max(abs(p_act - p_exp) - 1 / (2 * n), 0.0) / se if se else 0.0
        else:
            z = 0.0
        diff_pp = (p_act - p_exp) * 100
        rows.append(DigitRow(
            digit=d,
            expected_pct=round(p_exp * 100, 3),
            actual_pct=round(p_act * 100, 3),
            count=counts[d],
            diff_pp=round(diff_pp, 3),
            z=round(z, 2),
            flag=bool(n and z > z_flag and abs(diff_pp) >= min_diff_pp),
        ))

    mad = abs_dev_sum / len(domain) if n else 0.0
    conformity = _NONCONFORMITY
    for upper, label in _THRESHOLDS[digits]:
        if mad <= upper:
            conformity = label
            break
    if not n:
        conformity = "No qualifying values"

    return BenfordSummary(column=column, digits=digits, n=n, excluded=excluded,
                          mad=round(mad, 5), conformity=conformity, rows=rows)
