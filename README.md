# rentroll-noi-calc

A zero-dependency Python 3 CLI (`rentroll_noi.py`) for multifamily and commercial real estate analysts, brokers, and borrowers to parse any standard rent roll CSV export and compute **Physical & Economic Occupancy, GPR, Loss-to-Lease, EGI, NOI, Going-In Cap Rate, Annual Debt Service, DSCR (with 1.25x lender PASS/FAIL flag), and 90-day lease rollover risk** — outputting clean **Markdown** or **JSON** underwriting summaries.

> **Try it Free in Your Browser (100% Local, Zero Upload):** Build lender-ready multifamily & CRE Excel (`.xlsx`) rent roll workbooks, NOI/Cap Rate underwriting summaries, and interactive 1.25x DSCR stress-test PDFs without uploading tenant rolls to any server — a fast, zero-subscription alternative to ARGUS & RedIQ. Launch **[RentRollSheet (`https://rentroll.hanzilla.co`)](https://rentroll.hanzilla.co)** · [Excel Rent Roll Template](https://rentroll.hanzilla.co/rent-roll-template-excel) · [Rental Property DSCR Calculator](https://rentroll.hanzilla.co/dscr-calculator-rental-property)

> **Need Excel/PDF workpapers for your team?** This CLI is **100% free & MIT-licensed forever**.
> For teammates wanting browser-local Excel/PDF exports (0 bytes uploaded): **[RentRollSheet Free Demo](https://rentroll.hanzilla.co)** · **[Free 7-Day Firm Trial (No Card)](https://rentroll.hanzilla.co/?trial=1)** · **[One-Time Pack ($12, 25 exports, No Subscription)](https://buy.stripe.com/fZu8wReet1o18zi5CjgQE06)** · **[Firm Annual Unlimited ($179/yr, Stripe PDF Invoice)](https://buy.stripe.com/5kQ4gB9Yd2s5g1K8OvgQE07)** · Use code **`FIRM20`** at checkout for **20% off**.

## What It Computes

- **Occupancy:** Physical Occupancy (% of units occupied) and Economic Occupancy (In-Place Rent ÷ GPR).
- **Income Waterfall:** Gross Potential Rent (GPR), Vacancy Loss at Market, Loss-to-Lease (LTL), Other Income, Effective Gross Income (EGI), Operating Expenses (ratio or exact dollars), and Net Operating Income (NOI).
- **Valuation & Debt Coverage:** Going-In Cap Rate, Price/Unit, Price/SqFt, LTV, Debt Yield, Annual Debt Service (amortizing or interest-only), and **DSCR** with configurable lender threshold (default `1.25x` PASS/FAIL).
- **90-Day Lease Rollover Risk:** Counts units and monthly/annual rent expiring within 90 days of `--as-of`, plus already-expired / month-to-month leases.
- **Flexible CSV Parsing:** Automatically maps common header variations from AppFolio, Yardi, Buildium, RealPage, and custom Excel exports (`Unit`/`Suite`, `Market Rent`/`Asking Rent`, `Actual Rent`/`Current Rent`, `Lease End`/`Expiration Date`, etc.), handles `$1,650.00` formatting, and ignores footer `Total` rows.

## Quick Usage

```bash
# Run Markdown underwriting summary on the included 12-unit sample rent roll
python3 rentroll_noi.py samples/oakwood_12unit_rentroll.csv \
  --opex-ratio 38 \
  --other-income 4800 \
  --purchase-price 2250000 \
  --loan-amount 1575000 \
  --interest-rate 6.5 \
  --amort-years 30 \
  --as-of 2026-11-30

# Output structured JSON for pipelines or notebooks
python3 rentroll_noi.py samples/oakwood_12unit_rentroll.csv \
  --opex-ratio 38 --other-income 4800 \
  --purchase-price 2250000 --loan-amount 1575000 --interest-rate 6.5 \
  --as-of 2026-11-30 --format json --output underwriting.json
```

### Sample Output

```markdown
# Rent Roll Underwriting Summary

- **As-Of Date:** `2026-11-30`
- **Units:** 11 Occupied / 1 Vacant (12 Total)
- **Physical Occupancy:** 91.67% | **Economic Occupancy:** 88.22%

## Income & NOI Waterfall (Annualized)

| Line Item | Monthly | Annual | Notes |
| --- | ---: | ---: | --- |
| Gross Potential Rent (GPR) | $22,500.00 | $270,000.00 | Market rent across 12 units |
| Less: Vacancy Loss | -$2,100.00 | -$25,200.00 | 1 vacant unit(s) at market |
| Less: Loss-to-Lease (LTL) | -$550.00 | -$6,600.00 | 2.44% of GPR |
| In-Place Rental Income | $19,850.00 | $238,200.00 | 88.22% Economic Occupancy |
| Plus: Other Income | $400.00 | $4,800.00 | Parking / RUBS / fees |
| **Effective Gross Income (EGI)** | **$20,250.00** | **$243,000.00** | |
| Less: Operating Expenses | -$7,695.00 | -$92,340.00 | 38.00% OpEx ratio |
| **Net Operating Income (NOI)** | **$12,555.00** | **$150,660.00** | 62.00% margin ($12,555.00/unit) |

## Valuation & Debt Coverage

| Metric | Value |
| --- | ---: |
| Purchase Price | $2,250,000.00 |
| Going-In Cap Rate | 6.70% |
| Price per Unit | $187,500.00 |
| Price per SqFt | $220.59 |
| Loan Amount | $1,575,000.00 (6.50% / 30yr amort) |
| Loan-to-Value (LTV) | 70.00% |
| Debt Yield | 9.57% |
| Annual Debt Service (ADS) | $119,460.86 |
| **DSCR (Lender Min 1.25x)** | **1.26x — PASS** |
```

## CLI Options

| Flag | Default | Description |
| --- | --- | --- |
| `csv_path` | *(required)* | Path to rent roll CSV |
| `--opex-ratio` | `40.0` | Operating expense ratio (% of EGI) |
| `--annual-opex` | — | Exact annual operating expenses in dollars (overrides `--opex-ratio`) |
| `--other-income` | `0.0` | Annual other income (parking, laundry, RUBS) |
| `--purchase-price` | — | Acquisition price for Cap Rate, Price/Unit, Price/SqFt, and LTV |
| `--loan-amount` | — | Debt principal (paired with `--interest-rate`) |
| `--interest-rate` | — | Annual interest rate in percent (e.g., `6.5`) |
| `--amort-years` | `30` | Loan amortization term in years |
| `--io-only` | `false` | Compute interest-only Annual Debt Service |
| `--annual-debt-service` | — | Directly supply Annual Debt Service in dollars |
| `--dscr-min` | `1.25` | Minimum lender DSCR threshold for PASS/FAIL |
| `--as-of` | *(today)* | Reference date (`YYYY-MM-DD`) for 90-day rollover risk |
| `--format` | `markdown` | Output format (`markdown` or `json`) |
| `-o`, `--output` | *(stdout)* | Write output to a file path |

## Running Tests

```bash
python3 -m unittest
```

## License

MIT — see [LICENSE](LICENSE).
