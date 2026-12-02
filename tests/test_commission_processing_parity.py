#!/usr/bin/env py
"""Event path parity with comm-processing main: advances, recovery, cancellation, MMP month and split payees."""

from __future__ import annotations

import sys
import unittest
from datetime import date
from decimal import Decimal as D
from pathlib import Path
from unittest.mock import patch

FORECAST_DIR = Path(__file__).resolve().parent.parent / "scripts" / "forecast"
if str(FORECAST_DIR) not in sys.path:
    sys.path.insert(0, str(FORECAST_DIR))

import review_to_reconcile_file_forecast as forecast  # noqa: E402

SPLIT = [
    {"order": 1, "role": "Agency", "entity": "agency", "user_uuid": "agency", "commission_value": 40},
    {"order": 2, "role": "Sales Leader", "entity": "agent", "user_uuid": "agent", "commission_value": 10},
    {"order": 3, "role": "Agent", "entity": "agent", "user_uuid": "agent", "commission_value": 50},
]


def slab(uuid="slab", fee="100.00", split=SPLIT, kind="COMMISSION"):
    return {
        "uuid": uuid,
        "policy_uuid": "pol",
        "fee_amount": D(fee),
        "payout_method": forecast.PAYOUT_FIXED,
        "commission_type_text": kind,
        "commission_split": split,
    }


def advance(**overrides):
    row = {
        "uuid": "adv",
        "active": True,
        "no_of_months": 6,
        "advance_amount": D("300.00"),
        "recovered_amount": D("0.00"),
        "process_advance": False,
        "process_commission": False,
        "initiated_by": "carrier",
        "entity_type": "agent",
        "entity_uuid": "agent",
    }
    return {**row, **overrides}


class CommissionProcessingParityTest(unittest.TestCase):
    def setUp(self):
        self.fc = forecast.Forecast(None, "stmt")
        self.fc.today = date(2026, 12, 2)
        self.fc.local_commissions = [slab(), slab("cb")]
        self.fc.agent_mmp_configs = {}
        patcher = patch.object(self.fc, "select", return_value=[])
        patcher.start()
        self.addCleanup(patcher.stop)

    def process(self, *advances, **overrides):
        self.fc.policy_advances.setdefault("pol", []).extend(advances)
        record = {
            "uuid": "rec",
            "agency_id": 5,
            "policy_number": "P1",
            "forecast_policy_uuid": "pol",
            "pay_to_agent_user_id": "agent",
            "forecast_policy_commission_uuid": "slab",
            "policy_effective_date": date(2026, 1, 1),
            "premium_amount": D("100.00"),
            "is_commission_validated": True,
            "is_chargeback_validated": False,
            "gross": D("100.00"),
            "chargeback_amount": None,
            **overrides,
        }
        self.fc.process_event(record, "event")
        return record

    def chargeback(self, *advances, **overrides):
        values = {
            "is_commission_validated": False,
            "is_chargeback_validated": True,
            "forecast_policy_commission_uuid": None,
            "gross": D("0.00"),
            "chargeback_amount": D("-100.00"),
            "chargeback_entity_type": "split",
            "chargeback_uuid": "cb",
        }
        return self.process(*advances, **{**values, **overrides})

    def headers(self):
        return [(row["commission_type"], row["amount"]) for row in self.fc.commissions]

    def lines(self):
        return [(row["commission_type"], row["entity_role"], row["amount"]) for row in self.fc.details]

    def ledger(self):
        return [(row["transaction_type"], row["amount"], row["credit"]) for row in self.fc.ledger_details]

    # Ordinary commission
    def test_override_keeps_its_type(self):
        self.fc.local_commissions[0]["commission_type_text"] = "OVERRIDE"
        self.process()
        self.assertEqual(self.headers(), [("OVERRIDE", D("100.00"))])
        self.assertEqual({row[0] for row in self.lines()}, {"OVERRIDE"})

    def test_weight_without_payee_is_not_given_to_agency(self):
        split = [SPLIT[0], {**SPLIT[1], "user_uuid": None}, SPLIT[2]]
        self.fc.local_commissions = [slab(split=split)]
        self.process()
        self.assertEqual(self.lines(), [("COMMISSION", "Agency", D("40.00")), ("COMMISSION", "Agent", D("50.00"))])

    def test_commission_uses_commission_slab_when_row_also_has_chargeback(self):
        self.fc.local_commissions[1]["commission_split"] = [{**SPLIT[0], "commission_value": 100}]
        self.process(
            is_chargeback_validated=True, chargeback_amount=D("20.00"), chargeback_entity_type="split", chargeback_uuid="cb"
        )
        self.assertEqual(self.headers(), [("COMMISSION", D("100.00")), ("CHARGEBACK", D("-20.00"))])
        self.assertIn(("COMMISSION", "Agent", D("50.00")), self.lines())
        self.assertIn(("CHARGEBACK", "Agency", D("-20.00")), self.lines())

    def test_ledger_balance_without_active_advance_is_not_recovered(self):
        self.fc.advance_ledgers.append({"agency_id": 5, "policy_uuid": "pol", "agent_uuid": "agent", "amount": D("300.00")})
        self.process()
        self.assertNotIn("ADVANCE_EARNED", {row[0] for row in self.lines()})

    def test_invalid_commission_amount_skips_chargeback_too(self):
        self.chargeback(is_commission_validated=True)
        self.assertEqual(self.headers(), [])

    def test_unknown_chargeback_entity_is_skipped(self):
        self.chargeback(chargeback_entity_type="manager")
        self.assertEqual(self.headers(), [])

    # Advance
    def test_advance_then_recovery_on_the_same_row(self):
        row = advance(process_advance=True, process_commission=True)
        self.process(row, is_advance_validated=True)
        self.assertEqual(self.headers(), [("ARF", D("300.00")), ("COMMISSION", D("100.00"))])
        self.assertIn(("ADVANCE_EARNED", "Agent", D("50.00")), self.lines())
        self.assertIn(("COMMISSION", "Sales Leader", D("10.00")), self.lines())
        self.assertEqual(row["recovered_amount"], D("50.00"))
        self.assertTrue(row["active"])

    def test_advance_without_process_commission_posts_no_commission(self):
        self.process(advance(process_advance=True), is_advance_validated=True)
        self.assertEqual(self.headers(), [("ARF", D("300.00"))])

    def test_advance_without_process_commission_still_posts_chargeback(self):
        self.process(
            advance(process_advance=True, initiated_by="agency"),
            is_advance_validated=True,
            is_chargeback_validated=True,
            chargeback_amount=D("20.00"),
            chargeback_entity_type="split",
            chargeback_uuid="cb",
        )
        self.assertEqual(self.headers(), [("ARF", D("300.00")), ("CHARGEBACK", D("-20.00"))])

    def test_subagent_advance_falls_back_to_commission_without_eligible_manager(self):
        self.process(advance(process_advance=True, entity_type="subagent"), is_advance_validated=True)
        self.assertEqual(self.headers(), [("COMMISSION", D("100.00"))])

    def test_subagent_and_manager_advances_both_recover(self):
        split = [
            SPLIT[0],
            {"order": 3, "role": "Agent", "entity": "agent", "user_uuid": "manager", "commission_value": 20},
            {"order": 4, "role": "Sub Agent", "entity": "subagent", "user_uuid": "agent", "commission_value": 40},
        ]
        self.fc.local_commissions = [slab(split=split)]
        row = advance(process_advance=True, process_commission=True, entity_type="subagent")
        with patch.object(self.fc, "resolve_reporting_manager_advance", return_value=("manager", True)):
            self.process(row, is_advance_validated=True)
        self.assertEqual(self.headers(), [("ARF", D("420.00")), ("COMMISSION", D("100.00"))])
        self.assertIn(("ARF", "Agent", D("120.00")), self.lines())
        self.assertIn(("ADVANCE_EARNED", "Agent", D("20.00")), self.lines())
        self.assertIn(("ADVANCE_EARNED", "Sub Agent", D("40.00")), self.lines())

    # Recovery
    def test_recovery_closes_advance_and_next_row_pays_in_full(self):
        row = advance(advance_amount=D("30.00"))
        self.process(row)
        self.assertIn(("COMMISSION", "Agent", D("20.00")), self.lines())
        self.assertFalse(row["active"])
        self.fc.details.clear()
        self.process(uuid="rec-2")
        self.assertIn(("COMMISSION", "Agent", D("50.00")), self.lines())

    def test_carrier_split_chargeback_recovers_the_advance(self):
        self.chargeback(advance())
        self.assertEqual(self.headers(), [("COMMISSION", D("100.00"))])
        self.assertIn(("ADVANCE_EARNED", "Agent", D("50.00")), self.lines())

    def test_agency_initiated_advance_gets_a_normal_chargeback(self):
        self.chargeback(advance(initiated_by="agency"))
        self.assertEqual(self.headers(), [("CHARGEBACK", D("-100.00"))])

    def test_agency_advance_recovery_posts_debit_and_remainder(self):
        row = advance(advance_amount=D("60.00"), entity_type="agency", entity_uuid="agency")
        self.process(row)
        self.assertEqual(self.headers(), [("AGENCY_DEBIT", D("-60.00")), ("COMMISSION", D("40.00"))])
        self.assertEqual(sum(line[2] for line in self.lines()), D("100.00"))
        self.assertEqual({line[0] for line in self.lines()}, {"COMMISSION"})
        self.assertFalse(row["active"])

    # Policy cancellation
    def test_agency_cancellation_posts_chargeback_and_full_recovery(self):
        row = advance(initiated_by="agency", recovered_amount=D("100.00"))
        self.chargeback(row, is_policy_cancellation_validated=True, is_policy_cancelled=True)
        self.assertEqual(self.headers(), [("CHARGEBACK", D("-100.00")), ("ADVANCE_RECOVERY", D("-200.00"))])
        self.assertIn(("ADVANCE_RECOVERY", D("200.00"), False), self.ledger())
        self.assertIn(("ADVANCE_CONTRA", D("200.00"), True), self.ledger())
        self.assertFalse(row["active"])

    def test_carrier_cancellation_uses_split_amounts_and_debits_excess(self):
        self.chargeback(
            advance(),
            is_policy_cancellation_validated=True,
            is_policy_cancelled=True,
            commission_chargeback_amount=D("25.00"),
            advance_balance_recovery_amount=D("350.00"),
        )
        self.assertEqual(
            self.headers(), [("CHARGEBACK", D("-25.00")), ("ADVANCE_RECOVERY", D("-300.00")), ("AGENCY_DEBIT", D("-50.00"))]
        )

    def test_carrier_cancellation_without_commission_amount_skips_chargeback(self):
        self.chargeback(advance(), is_policy_cancellation_validated=True, is_policy_cancelled=True)
        self.assertEqual(self.headers(), [("ADVANCE_RECOVERY", D("-300.00"))])

    def test_cancellation_validated_but_policy_kept_is_chargeback_only(self):
        self.chargeback(advance(), is_policy_cancellation_validated=True)
        self.assertEqual(self.headers(), [("CHARGEBACK", D("-100.00"))])

    # MMP month
    def test_mmp_month_follows_cycle_and_agency_rule(self):
        record = {"agency_id": 5, "statement_accounting_cycle": date(2026, 11, 3)}
        self.fc.mmp_cycle_start_rule[5] = True
        self.assertEqual(self.fc.mmp_contribution_month(record), date(2026, 10, 1))
        self.fc.mmp_cycle_start_rule[5] = False
        self.assertEqual(self.fc.mmp_contribution_month(record), date(2026, 11, 1))

    def test_mmp_rule_parsing_defaults_to_cycle_start(self):
        key = "MMP Contribution Month Based On"
        self.assertFalse(forecast.mmp_uses_cycle_start({key: "END_OF_CYCLE"}))
        self.assertFalse(forecast.mmp_uses_cycle_start({key: {"value": "End of the cycle"}}))
        self.assertTrue(forecast.mmp_uses_cycle_start({key: "Beginning of cycle"}))
        self.assertTrue(forecast.mmp_uses_cycle_start(None))


if __name__ == "__main__":
    unittest.main()
