#!/usr/bin/env py
"""Parity tests for sub-agent advance exception / ARF role filters (BG main)."""

from __future__ import annotations

import sys
import unittest
from decimal import Decimal
from pathlib import Path

FORECAST_DIR = Path(__file__).resolve().parent.parent / "scripts" / "forecast"
if str(FORECAST_DIR) not in sys.path:
    sys.path.insert(0, str(FORECAST_DIR))

import review_to_reconcile_file_forecast as forecast  # noqa: E402


class TestAdvanceEligibleRoles(unittest.TestCase):
    def test_agent_and_subagent_eligible(self):
        self.assertTrue(forecast.is_advance_eligible_agent_role("Agent"))
        self.assertTrue(forecast.is_advance_eligible_agent_role("Sub Agent"))
        self.assertTrue(forecast.is_advance_eligible_agent_role("sub-agent"))
        self.assertTrue(forecast.is_advance_eligible_agent_role("subagent"))
        self.assertTrue(forecast.is_advance_eligible_agent_role(None))
        self.assertTrue(forecast.is_advance_eligible_agent_role(""))

    def test_sales_leader_not_eligible(self):
        self.assertFalse(forecast.is_advance_eligible_agent_role("Sales Leader"))
        self.assertFalse(forecast.is_advance_eligible_agent_role("sales leader"))


class TestAdvanceExceptionSubagent(unittest.TestCase):
    def setUp(self):
        self.fc = forecast.Forecast.__new__(forecast.Forecast)
        self.fc.conn = None
        self.fc.exceptions = []
        self._rows = []

        def fake_select(sql, params):
            return list(self._rows)

        self.fc.select = fake_select

    def _nb_record(self, **kwargs):
        record = {
            "transaction_type": "NB",
            "has_policy_advance": False,
            "policy_product_uuid": "prod-1",
            "pay_to_agent_user_id": "agent-1",
            "agency_id": 5,
            "policy_effective_date": "2026-01-15",
        }
        record.update(kwargs)
        return record

    def test_agent_eligible_flags_exception(self):
        self._rows = [
            {
                "has_advance_setup": True,
                "agent_eligible": True,
                "level_entity": "agent",
                "reporting_manager_eligible": False,
            }
        ]
        self.assertTrue(self.fc.advance_exception_applies(self._nb_record()))

    def test_subagent_requires_reporting_manager_eligible(self):
        self._rows = [
            {
                "has_advance_setup": True,
                "agent_eligible": True,
                "level_entity": "subagent",
                "reporting_manager_eligible": False,
            }
        ]
        self.assertFalse(self.fc.advance_exception_applies(self._nb_record()))

        self._rows[0]["reporting_manager_eligible"] = True
        self.assertTrue(self.fc.advance_exception_applies(self._nb_record()))

    def test_existing_policy_advance_skips(self):
        self._rows = [
            {
                "has_advance_setup": True,
                "agent_eligible": True,
                "level_entity": "agent",
                "reporting_manager_eligible": True,
            }
        ]
        self.assertFalse(
            self.fc.advance_exception_applies(self._nb_record(has_policy_advance=True))
        )


class TestReportingManagerMonthlyAdvance(unittest.TestCase):
    def setUp(self):
        self.fc = forecast.Forecast.__new__(forecast.Forecast)

    def test_percent_pool(self):
        monthly = self.fc.reporting_manager_monthly_advance(
            {"payout_method": forecast.PAYOUT_PERCENT, "fee_amount": Decimal("10.00")},
            Decimal("1000.00"),
            Decimal("20.00"),
        )
        # pool = 1000 * 10 / 100 = 100; monthly = 100 * 20 / 100 = 20
        self.assertEqual(monthly, Decimal("20.00"))

    def test_fixed_pool(self):
        monthly = self.fc.reporting_manager_monthly_advance(
            {"payout_method": forecast.PAYOUT_FIXED, "fee_amount": Decimal("50.00")},
            None,
            Decimal("40.00"),
        )
        self.assertEqual(monthly, Decimal("20.00"))


if __name__ == "__main__":
    unittest.main()
