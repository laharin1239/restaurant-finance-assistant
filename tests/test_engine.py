import unittest
from datetime import date
from decimal import Decimal

import app
from openpyxl import load_workbook
from telegram_bot import ChatRateLimiter, read_configuration, split_message


class FinanceEngineTests(unittest.TestCase):
    def test_public_host_configuration_requires_explicit_public_mode(self):
        private_config = {
            "TELEGRAM_BOT_TOKEN": "test-token",
            "TELEGRAM_ALLOWED_CHAT_IDS": "123, 456",
        }
        token, allowlist, public = read_configuration(private_config)
        self.assertEqual(token, "test-token")
        self.assertEqual(allowlist, {"123", "456"})
        self.assertFalse(public)
        with self.assertRaises(RuntimeError):
            read_configuration({"TELEGRAM_BOT_TOKEN": "test-token"})
        token, allowlist, public = read_configuration(
            {"TELEGRAM_BOT_TOKEN": "test-token", "TELEGRAM_PUBLIC_ACCESS": "true"}
        )
        self.assertEqual(allowlist, set())
        self.assertTrue(public)

    def test_public_chat_rate_limit_and_expiration(self):
        limiter = ChatRateLimiter()
        for index in range(20):
            self.assertTrue(limiter.allow("judge", now=float(index)))
        self.assertFalse(limiter.allow("judge", now=19.5))
        self.assertTrue(limiter.allow("judge", now=60))

    def test_telegram_answer_splits_under_message_limit(self):
        chunks = split_message("line\n" * 1000)
        self.assertGreater(len(chunks), 1)
        self.assertTrue(all(len(chunk) <= 3500 for chunk in chunks))

    def test_all_monthly_outlet_and_channel_sales_tie_to_summary(self):
        workbook = load_workbook(app.WORKBOOK, data_only=True, read_only=True)
        try:
            summary = workbook["Summary"]
            months = ((9, 2), (10, 3), (11, 4))
            for month, column in months:
                sales = app._sales_rows(app.DATA, 2026, month)
                by_outlet = {}
                by_channel = {}
                for row in sales:
                    outlet = str(row.get("Outlet", "")).strip()
                    channel = str(row.get("Channel", "")).strip()
                    by_outlet[outlet] = by_outlet.get(outlet, Decimal("0")) + app.decimal(row.get("Net sales"))
                    by_channel[channel] = by_channel.get(channel, Decimal("0")) + app.decimal(row.get("Net sales"))
                for row_number in range(5, 13):
                    name = summary.cell(row_number, 1).value
                    self.assertEqual(by_outlet[name], app.decimal(summary.cell(row_number, column).value))
                for row_number in range(17, 22):
                    name = summary.cell(row_number, 1).value
                    self.assertEqual(by_channel[name], app.decimal(summary.cell(row_number, column).value))
                self.assertEqual(
                    sum(by_outlet.values(), Decimal("0")),
                    app.decimal(summary.cell(13, column).value),
                )
        finally:
            workbook.close()

    def test_october_sales_detail_matches_summary_control(self):
        sales = app._sales_rows(app.DATA, 2026, 10)
        total = sum((app.decimal(row.get("Net sales")) for row in sales), Decimal("0"))
        zomato = sum(
            (
                app.decimal(row.get("Net sales"))
                for row in app._sales_rows(app.DATA, 2026, 10, "Zomato")
            ),
            Decimal("0"),
        )
        self.assertEqual(total, Decimal("16375119"))
        self.assertEqual(zomato, Decimal("2883611"))

    def test_october_zomato_answer_uses_payout_date_and_reports_exceptions(self):
        result = app.answer_question(
            "How much did Zomato pay us in October, and does it match our sales?"
        )
        self.assertIn("₹23,00,066.65", result["answer"])
        self.assertIn("₹28,83,611.00", result["answer"])
        self.assertIn("₹1,20,126.12", result["answer"])
        self.assertIn("ZMT189047360927", result["answer"])
        self.assertIn("Payout date", result["sources"][0])
        self.assertEqual(len(result["evidence"][0]["rows"]), 40)
        self.assertEqual(len(result["evidence"][1]["rows"]), 8)

    def test_open_and_short_aggregator_balances_match_summary_controls(self):
        workbook = load_workbook(app.WORKBOOK, data_only=True, read_only=True)
        try:
            summary = workbook["Summary"]
            payouts = app.DATA["Aggregator payouts"]
            open_balance = sum(
                (
                    app.decimal(row.get("Payout expected"))
                    for row in payouts
                    if row.get("Status") in ("Not received", "Pending - not yet due")
                ),
                Decimal("0"),
            )
            short_balance = sum(
                (
                    app.decimal(row.get("Payout expected")) - app.decimal(row.get("Amount received"))
                    for row in payouts
                    if row.get("Status") == "Short received"
                ),
                Decimal("0"),
            )
            self.assertEqual(open_balance, app.decimal(summary["B42"].value))
            self.assertEqual(short_balance, app.decimal(summary["B43"].value))
        finally:
            workbook.close()

    def test_vendor_id_balances_and_aging_use_november_snapshot(self):
        vendors = app._vendor_rows(app.DATA)
        outstanding = [row for row in vendors if app.decimal(row.get("Outstanding")) > 0]
        overdue = sum(
            (
                app.decimal(row.get(key))
                for row in vendors
                for key in ("Overdue 1-30 days", "Overdue 31-60 days", "Overdue 61-90 days", "Overdue 90+ days")
            ),
            Decimal("0"),
        )
        result = app.answer_question("Which vendors are overdue?")
        self.assertEqual(len(outstanding), 41)
        self.assertEqual(sum((app.decimal(row.get("Outstanding")) for row in outstanding), Decimal("0")), Decimal("4211215.5"))
        self.assertEqual(overdue, Decimal("1860082.7"))
        self.assertIn("31 vendors", result["answer"])
        self.assertIn("30 Nov 2026", result["answer"])
        self.assertNotIn("Reconciliation warning", result["answer"])
        self.assertIn("Purchase invoices", " ".join(result["sources"]))

    def test_vendor_list_includes_each_outstanding_id(self):
        result = app.answer_question("Which vendors haven't we paid?")
        self.assertEqual(result["answer"].count("(V"), 41)
        self.assertIn("₹42,11,215.50", result["answer"])
        self.assertNotIn("Reconciliation warning", result["answer"])

    def test_overdue_cash_scenario_uses_final_statement_row(self):
        result = app.answer_question(
            "Which vendors are overdue, and what happens to cash if we pay them all this week?"
        )
        self.assertIn("₹1,91,65,031.95", result["answer"])
        self.assertIn("₹1,73,04,949.25", result["answer"])
        self.assertIn("Bank statement", " ".join(result["sources"]))

    def test_vendor_follow_up_keeps_overdue_scope_for_cash_scenario(self):
        first = app.answer_question("Which vendors are overdue?")
        follow_up = app.answer_question(
            "What happens to cash if we pay them all this week?", first["context"]
        )
        self.assertIn("₹18,60,082.70", follow_up["answer"])
        self.assertIn("₹1,73,04,949.25", follow_up["answer"])

    def test_attention_brief_surfaces_reconciliation_and_data_quality_issues(self):
        result = app.answer_question("What needs attention in this workbook?")
        self.assertIn("2 not received", result["answer"])
        self.assertIn("7 short received", result["answer"])
        self.assertIn("16 payouts", result["answer"])
        self.assertIn("75 of 159", result["answer"])
        self.assertIn("30 of 150", result["answer"])
        self.assertIn("₹18,60,082.70", result["answer"])
        self.assertIn("-₹12,370.00", result["answer"])
        self.assertEqual(len(result["evidence"][0]["rows"]), 9)
        self.assertEqual(len(result["evidence"][1]["rows"]), 10)
        self.assertEqual(len(result["evidence"][2]["rows"]), 30)

    def test_best_outlet_last_month_means_latest_workbook_month(self):
        result = app.answer_question("Which outlet did best last month?")
        self.assertIn("Koramangala", result["answer"])
        self.assertIn("₹24,01,319.00", result["answer"])
        self.assertIn("November 2026", result["answer"])

    def test_outlet_gap_uses_receipts_and_names_the_largest_gap(self):
        result = app.answer_question(
            "Compare Zomato payouts to sales for each outlet in October. Which gap is biggest?"
        )
        self.assertIn("Whitefield", result["answer"])
        self.assertIn("₹1,28,473.27", result["answer"])
        self.assertIn("timing comparison", result["answer"])

    def test_follow_up_reuses_aggregator_and_updates_month(self):
        first = app.answer_question("How much did Zomato pay in October?")
        follow_up = app.answer_question("What about November?", first["context"])
        self.assertIn("November 2026", follow_up["answer"])
        self.assertIn("November 2026 receipts", follow_up["answer"])
        self.assertIn("₹18,81,799.09", follow_up["answer"])
        self.assertIn("Summary!D20", " ".join(follow_up["sources"]))

    def test_bank_balance_query_uses_last_transaction_on_snapshot_date(self):
        result = app.answer_question("What is the bank balance?")
        self.assertIn("₹1,91,65,031.95", result["answer"])
        self.assertIn("30 Nov 2026", result["answer"])
        workbook = load_workbook(app.WORKBOOK, data_only=True, read_only=True)
        try:
            self.assertEqual(app.decimal(workbook["Summary"]["B44"].value), Decimal("19165031.95"))
        finally:
            workbook.close()

    def test_mixed_invoice_date_format_is_normalized(self):
        mixed = next(
            row["Invoice date"]
            for row in app.DATA["Purchase invoices"]
            if isinstance(row.get("Invoice date"), str)
        )
        self.assertIsInstance(mixed, str)
        self.assertIsInstance(app.parse_date(mixed), date)


if __name__ == "__main__":
    unittest.main()
