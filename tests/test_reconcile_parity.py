#!/usr/bin/env py
"""Reconcile parity with fileprocessing main: zero gross, missing paid-to, exact premium, policies without slabs."""

from __future__ import annotations

import sys
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch

FORECAST_DIR = Path(__file__).resolve().parent.parent / "scripts" / "forecast"
if str(FORECAST_DIR) not in sys.path:
    sys.path.insert(0, str(FORECAST_DIR))

from review_to_reconcile_file_forecast import (  # noqa: E402
    PAYOUT_PERCENT,
    STATUS_MATCHED,
    Forecast,
    ForecastError,
    matching_premium,
    money,
)


def _slab(uuid="slab-1", fee="37.00", month_from=1, month_to=12, kind="COMMISSION"):
    return {
        "uuid": uuid,
        "policy_uuid": "pol-1",
        "fee_amount": Decimal(fee),
        "payout_method": PAYOUT_PERCENT,
        "premium_amount": None,
        "commission_type": 1,
        "commission_type_text": kind,
        "commission_split": [],
        "month_from": month_from,
        "month_to": month_to,
    }


def _record(**overrides):
    record = {
        "uuid": "rec-1",
        "row_order": 1,
        "agency_id": 5,
        "policy_number": "P1",
        "policy_exists": True,
        "policy_status_id": 0,
        "policy_uuid": "pol-1",
        "forecast_policy_uuid": "pol-1",
        "policy_product_uuid": "prod-1",
        "pay_to_agent_user_id": "agent-1",
        "policy_effective_date": date(2026, 1, 1),
        "paid_to_date": date(2026, 6, 1),
        "agent_npn": "123",
        "writing_agent_npn": "123",
        "premium": "100.00",
        "gross": Decimal("37.00"),
        "chargeback_amount": None,
        "transaction_type": "RN",
        "has_policy_advance": False,
    }
    record.update(overrides)
    record.setdefault("premium_amount", money(record["premium"]))
    return record


class ReconcileParityTest(unittest.TestCase):
    def setUp(self):
        self.fc = Forecast(None, "stmt-1")
        self.fc.preloaded_agency_id = 5
        self.fc.preloaded_policy_ids = {"pol-1"}
        self.fc.commissions_by_policy = {"pol-1": [_slab()]}
        self.fc.reattach_by_policy = {
            "pol-1": {
                "max_month_to": 12,
                "product_uuid": "prod-1",
                "policy_premium_amount": Decimal("100.00"),
                "attach_latest_commissions": False,
            }
        }
        patcher = patch.object(self.fc, "select", return_value=[])
        patcher.start()
        self.addCleanup(patcher.stop)

    def run_record(self, **overrides):
        record = _record(**overrides)
        self.fc.reconcile_record(record)
        return record, [row["code"] for row in self.fc.exceptions]

    def test_zero_gross_passes_without_matching(self):
        # Every slab on a small premium is within $1 of 0.00; file processing never compares them.
        self.fc.commissions_by_policy["pol-1"].append(_slab("ovr", "2.00", 1, None, "OVERRIDE"))
        record, codes = self.run_record(gross=Decimal("0.00"), premium="1.50")
        self.assertEqual(codes, [])
        self.assertEqual(record["forecast_status"], STATUS_MATCHED)
        self.assertIsNone(record.get("forecast_policy_commission_uuid"))

    def test_blank_gross_passes_without_matching(self):
        record, codes = self.run_record(gross=None)
        self.assertEqual(codes, [])
        self.assertEqual(record["forecast_status"], STATUS_MATCHED)

    def test_zero_gross_with_chargeback_still_needs_recovery(self):
        record, codes = self.run_record(gross=Decimal("0.00"), chargeback_amount=Decimal("-5.00"))
        self.assertEqual(codes, ["CHARGEBACK_RECOVERY"])
        self.assertNotEqual(record.get("forecast_status"), STATUS_MATCHED)

    def test_small_premium_tolerance_still_raises_multiple(self):
        # Production has no closest-amount rule, so the forecast must not add one.
        self.fc.commissions_by_policy["pol-1"].append(_slab("ovr", "2.00", 1, None, "OVERRIDE"))
        _, codes = self.run_record(gross=Decimal("0.55"), premium="1.50")
        self.assertEqual(codes, ["MULTIPLE_COMMISSIONS"])

    def test_missing_paid_to_does_not_use_effective_date(self):
        _, codes = self.run_record(paid_to_date=None)
        self.assertEqual(codes, ["COMMISSION_MISMATCH"])

    def test_inactive_policy_does_not_fail_at_reconcile(self):
        record, codes = self.run_record(policy_status_id=1)
        self.assertEqual(codes, [])
        self.assertEqual(record["forecast_status"], STATUS_MATCHED)

    def test_matching_uses_unrounded_premium(self):
        record = _record(premium="36.295")
        self.assertEqual(record["premium_amount"], Decimal("36.30"))
        self.assertEqual(matching_premium(record), Decimal("36.295"))

    def test_policy_without_slabs_attaches_product_setup(self):
        self.fc.commissions_by_policy = {}
        with patch.object(self.fc, "fetch_match_slabs", return_value=[_slab("new")]) as fetch:
            record, codes = self.run_record()
            self.run_record(uuid="rec-2")
        self.assertEqual(codes, [])
        self.assertEqual(record["forecast_policy_commission_uuid"], "new")
        self.assertEqual(fetch.call_count, 1)

    def test_attach_failure_stays_mismatch(self):
        self.fc.commissions_by_policy = {}
        with patch.object(self.fc, "fetch_match_slabs", side_effect=ForecastError("no hierarchy")):
            _, codes = self.run_record()
        self.assertEqual(codes, ["COMMISSION_MISMATCH"])

    def test_existing_slabs_are_not_replaced(self):
        with patch.object(self.fc, "fetch_match_slabs") as fetch:
            self.run_record()
        fetch.assert_not_called()


if __name__ == "__main__":
    unittest.main()
