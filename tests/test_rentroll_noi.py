from datetime import date
import json
from pathlib import Path
import tempfile
import unittest

import rentroll_noi as rr


SAMPLE_CSV = Path(__file__).resolve().parent.parent / "samples" / "oakwood_12unit_rentroll.csv"


class TestRentRollNoi(unittest.TestCase):
    def test_sample_12unit_underwriting_pass(self) -> None:
        units = rr.parse_rent_roll_csv(SAMPLE_CSV)
        self.assertEqual(len(units), 12)

        summary = rr.underwrite_rent_roll(
            units,
            opex_ratio_pct=38.0,
            other_income_annual=4800.0,
            purchase_price=2_250_000.0,
            loan_amount=1_575_000.0,
            interest_rate_pct=6.5,
            amort_years=30,
            dscr_min=1.25,
            as_of=date(2026, 11, 30),
        )

        # Occupancy & GPR waterfall
        self.assertEqual(summary.total_units, 12)
        self.assertEqual(summary.occupied_units, 11)
        self.assertEqual(summary.vacant_units, 1)
        self.assertAlmostEqual(summary.physical_occupancy_pct, 91.67, places=2)
        self.assertAlmostEqual(summary.economic_occupancy_pct, 88.22, places=2)
        self.assertAlmostEqual(summary.gpr_monthly, 22_500.00, places=2)
        self.assertAlmostEqual(summary.gpr_annual, 270_000.00, places=2)
        self.assertAlmostEqual(summary.vacancy_loss_annual, 25_200.00, places=2)
        self.assertAlmostEqual(summary.loss_to_lease_monthly, 550.00, places=2)
        self.assertAlmostEqual(summary.loss_to_lease_annual, 6_600.00, places=2)
        self.assertAlmostEqual(summary.in_place_rent_annual, 238_200.00, places=2)
        self.assertAlmostEqual(summary.egi_annual, 243_000.00, places=2)
        self.assertAlmostEqual(summary.opex_annual, 92_340.00, places=2)
        self.assertAlmostEqual(summary.noi_annual, 150_660.00, places=2)

        # Valuation & Debt
        self.assertAlmostEqual(summary.cap_rate_pct, 6.70, places=2)
        self.assertAlmostEqual(summary.ltv_pct, 70.00, places=2)
        self.assertAlmostEqual(summary.annual_debt_service, 119_460.86, places=2)
        self.assertAlmostEqual(summary.dscr, 1.26, places=2)
        self.assertEqual(summary.dscr_status, "PASS")

        # 90-Day Lease Rollover Risk (units 103, 201, 205 expiring <= 90d; unit 101 expired/MTM)
        self.assertEqual(summary.rollover_90d_units, 3)
        self.assertAlmostEqual(summary.rollover_90d_pct_units, 25.00, places=2)
        self.assertAlmostEqual(summary.rollover_90d_monthly_rent, 5_550.00, places=2)
        self.assertEqual(summary.expired_mtm_units, 1)
        self.assertAlmostEqual(summary.expired_mtm_monthly_rent, 1_550.00, places=2)

    def test_dscr_fail_and_interest_only(self) -> None:
        units = rr.parse_rent_roll_csv(SAMPLE_CSV)
        # Higher rate pushes amortizing DSCR below 1.25x
        fail_summary = rr.underwrite_rent_roll(
            units,
            opex_ratio_pct=40.0,
            loan_amount=1_650_000.0,
            interest_rate_pct=7.25,
            amort_years=30,
            dscr_min=1.25,
            as_of=date(2026, 11, 30),
        )
        self.assertEqual(fail_summary.dscr_status, "FAIL")
        self.assertLess(fail_summary.dscr, 1.25)

        # Interest-only debt service check: 1,500,000 * 6% = 90,000/yr
        io_summary = rr.underwrite_rent_roll(
            units,
            annual_opex=90_000.0,
            loan_amount=1_500_000.0,
            interest_rate_pct=6.0,
            io_only=True,
            dscr_min=1.25,
            as_of=date(2026, 11, 30),
        )
        self.assertAlmostEqual(io_summary.annual_debt_service, 90_000.00, places=2)
        self.assertAlmostEqual(io_summary.noi_annual, 148_200.00, places=2)
        self.assertAlmostEqual(io_summary.dscr, 1.65, places=2)
        self.assertEqual(io_summary.dscr_status, "PASS")

    def test_flexible_headers_and_cli_json_markdown(self) -> None:
        alt_csv_content = (
            "Suite,Resident,Occupancy,RSF,Asking Rent,Current Rent,Expiration Date\n"
            "A1,Acme Dental,Current,1200,$3200,$3000,01/15/2027\n"
            "A2,,Vacant-Unrented,1200,$3200,,\n"
            "Total,,,2400,$6400,$3000,\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            csv_file = tmp_dir / "commercial.csv"
            json_out = tmp_dir / "out.json"
            md_out = tmp_dir / "out.md"
            csv_file.write_text(alt_csv_content, encoding="utf-8")

            rc_json = rr.main(
                [
                    str(csv_file),
                    "--opex-ratio",
                    "30",
                    "--purchase-price",
                    "400000",
                    "--annual-debt-service",
                    "22000",
                    "--as-of",
                    "2026-11-30",
                    "--format",
                    "json",
                    "--output",
                    str(json_out),
                ]
            )
            self.assertEqual(rc_json, 0)
            payload = json.loads(json_out.read_text(encoding="utf-8"))
            self.assertEqual(payload["total_units"], 2)
            self.assertEqual(payload["occupied_units"], 1)
            self.assertAlmostEqual(payload["egi_annual"], 36_000.0, places=2)
            self.assertAlmostEqual(payload["noi_annual"], 25_200.0, places=2)
            self.assertEqual(payload["dscr_status"], "FAIL")  # 25200 / 22000 = 1.15x < 1.25x
            self.assertEqual(payload["rollover_90d_units"], 1)

            rc_md = rr.main(
                [
                    str(csv_file),
                    "--opex-ratio",
                    "30",
                    "--as-of",
                    "2026-11-30",
                    "--format",
                    "markdown",
                    "--output",
                    str(md_out),
                ]
            )
            self.assertEqual(rc_md, 0)
            md_text = md_out.read_text(encoding="utf-8")
            self.assertIn("Net Operating Income (NOI)", md_text)
            self.assertIn("Acme Dental", md_text)


if __name__ == "__main__":
    unittest.main()
