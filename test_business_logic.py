import unittest

from business_logic import (
    allocate_mechanic_shares,
    calculate_transaction,
    default_extra_for_unit,
    extra_total_for_part,
    summarize_month,
)


class TransactionCalculationTests(unittest.TestCase):
    def test_part_fee_tiers_and_small_part_fee_is_per_part(self):
        self.assertEqual(default_extra_for_unit(0), 0)
        self.assertEqual(default_extra_for_unit(49_999), 5_000)
        self.assertEqual(default_extra_for_unit(50_000), 15_000)
        self.assertEqual(default_extra_for_unit(1_000_000), 25_000)
        self.assertEqual(default_extra_for_unit(1_000_001), 50_000)
        self.assertEqual(default_extra_for_unit(5_000_000), 100_000)
        self.assertEqual(extra_total_for_part(4, 25_000, 5_000), 5_000)
        self.assertEqual(extra_total_for_part(4, 50_000, 15_000), 60_000)

    def test_recommended_price_and_profit_components(self):
        result = calculate_transaction(
            parts=[{"quantity": 1, "unit_price": 645_000, "extra_manual": True, "extra_amount": 0}],
            labor=100_000,
            repaint=0,
            shipping=30_000,
            operational=20_000,
            markup_percent=25,
        )
        self.assertEqual(result["hpp"], 645_000)
        self.assertEqual(result["recommended"], 962_000)
        self.assertEqual(result["gross_profit"], 317_000)
        self.assertEqual(result["net_profit"], 297_000)

    def test_manual_part_sales_adjustment_is_accounted_for(self):
        result = calculate_transaction(
            parts=[],
            labor=10_000,
            repaint=0,
            shipping=5_000,
            operational=0,
            markup_percent=25,
            final_price=30_000,
            part_sales=20_000,
        )
        self.assertEqual(result["revenue_adjustment"], -5_000)


class MonthlySummaryTests(unittest.TestCase):
    def test_expenses_are_only_deducted_after_month_closes(self):
        records = [
            {
                "date": "2026-11-15",
                "net_profit": 500_000,
                "hpp": 200_000,
                "part_profit": 100_000,
                "operational": 20_000,
                "labor": 150_000,
                "repaint": 0,
                "mechanics": [{"name": "Ari", "hours": 2}],
            }
        ]
        expenses = {"electricity": 50_000, "rent": 100_000, "equipment": 30_000}
        closed = summarize_month(records, expenses, "2026-11", "2026-12")
        current = summarize_month(records, expenses, "2026-11", "2026-11")
        self.assertEqual(closed["monthly_expenses"], 150_000)
        self.assertEqual(current["monthly_expenses"], 0)
        self.assertEqual(closed["mechanic_pool"], 0)
        self.assertEqual(closed["workshop_net"], 350_000)

    def test_mechanic_payouts_sum_to_pool(self):
        payouts = allocate_mechanic_shares(
            100, [{"name": "Budi", "hours": 1}, {"name": "Ayu", "hours": 2}]
        )
        self.assertEqual(sum(item["payout"] for item in payouts), 100)
        self.assertEqual(payouts[1]["payout"], 67)


if __name__ == "__main__":
    unittest.main()
