#!/usr/bin/env py
"""Parity tests for exact-month-first commission matching (fileprocessing main / IK-1666)."""

from __future__ import annotations

import sys
import unittest
from decimal import Decimal
from pathlib import Path

FORECAST_DIR = Path(__file__).resolve().parent.parent / "scripts" / "forecast"
if str(FORECAST_DIR) not in sys.path:
    sys.path.insert(0, str(FORECAST_DIR))

from review_to_reconcile_file_forecast import (  # noqa: E402
    PAYOUT_FIXED,
    match_amount,
)


def _slab(uuid, fee, *, exact):
    return {
        "uuid": uuid,
        "fee_amount": Decimal(fee),
        "payout_method": PAYOUT_FIXED,
        "premium_amount": None,
        "is_exact_month": exact,
    }


class TestExactMonthMatchPriority(unittest.TestCase):
    def test_prefers_exact_month_over_neighbour_amount(self):
        matches = [
            _slab("neighbour", "100.00", exact=False),
            _slab("exact", "50.00", exact=True),
        ]
        count, chosen = match_amount(matches, Decimal("50.00"), None, 1)
        self.assertEqual(count, 1)
        self.assertEqual(chosen["uuid"], "exact")

    def test_falls_back_to_neighbour_when_exact_month_amount_misses(self):
        matches = [
            _slab("exact", "50.00", exact=True),
            _slab("neighbour", "100.00", exact=False),
        ]
        count, chosen = match_amount(matches, Decimal("100.00"), None, 1)
        self.assertEqual(count, 1)
        self.assertEqual(chosen["uuid"], "neighbour")

    def test_exact_month_amount_match_ignores_neighbour_duplicate(self):
        matches = [
            _slab("exact", "100.00", exact=True),
            _slab("neighbour", "100.00", exact=False),
        ]
        count, chosen = match_amount(matches, Decimal("100.00"), None, 1)
        self.assertEqual(count, 1)
        self.assertEqual(chosen["uuid"], "exact")

    def test_missing_flag_treated_as_exact_month(self):
        matches = [
            {
                "uuid": "legacy",
                "fee_amount": Decimal("25.00"),
                "payout_method": PAYOUT_FIXED,
                "premium_amount": None,
            }
        ]
        count, chosen = match_amount(matches, Decimal("25.00"), None, 1)
        self.assertEqual(count, 1)
        self.assertEqual(chosen["uuid"], "legacy")


if __name__ == "__main__":
    unittest.main()
