#!/usr/bin/env python3
"""rentroll_noi.py — Zero-dependency multifamily & commercial rent roll underwriting CLI.

Parses standard rent roll CSV exports (AppFolio, Yardi, Buildium, Excel) and computes:
  - Physical & Economic Occupancy
  - Gross Potential Rent (GPR), Vacancy Loss, and Loss-to-Lease (LTL)
  - Effective Gross Income (EGI), Operating Expenses, and Net Operating Income (NOI)
  - Going-In Cap Rate, Annual Debt Service (ADS), and DSCR (with 1.25x lender PASS/FAIL)
  - 90-Day Lease Rollover Risk (units & rent expiring within 90 days + expired/MTM leases)

Need a browser-local Excel workbook & lender-ready PDF rent roll / DSCR underwriting package?
Visit RentRollSheet: https://rentroll.hanzilla.co
"""

from __future__ import annotations

import argparse
import csv
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta
import json
from pathlib import Path
import re
import sys
from typing import Dict, List, Optional, Sequence


HEADER_ALIASES: Dict[str, Sequence[str]] = {
    "unit": ("unit", "unit_id", "unit_number", "unit_no", "unit#", "apt", "suite", "space"),
    "unit_type": ("unit_type", "type", "floorplan", "beds_baths", "bed_bath", "bd_ba", "layout"),
    "sqft": ("sqft", "sq_ft", "square_feet", "sf", "rsf", "area", "size"),
    "tenant": ("tenant", "tenant_name", "resident", "lessee", "occupant"),
    "status": ("status", "occupancy_status", "unit_status", "occupancy", "lease_status"),
    "market_rent": (
        "market_rent",
        "market",
        "asking_rent",
        "scheduled_market_rent",
        "mkt_rent",
        "proforma_rent",
    ),
    "actual_rent": (
        "actual_rent",
        "current_rent",
        "contract_rent",
        "in_place_rent",
        "monthly_rent",
        "base_rent",
        "rent",
        "scheduled_rent",
    ),
    "lease_start": ("lease_start", "start_date", "move_in", "move_in_date", "commencement"),
    "lease_end": (
        "lease_end",
        "lease_expiration",
        "expiration_date",
        "end_date",
        "exp_date",
        "lease_exp",
        "expiration",
    ),
}

VACANT_STATUS_KEYWORDS = ("vacant", "unoccupied", "empty", "down", "model", "offline")
SUMMARY_UNIT_LABELS = {"total", "totals", "summary", "subtotal", "grand total"}

DATE_FORMATS = (
    "%Y-%m-%d",
    "%m/%d/%Y",
    "%m/%d/%y",
    "%Y/%m/%d",
    "%d-%b-%Y",
    "%b %d, %Y",
    "%B %d, %Y",
)


@dataclass
class UnitRecord:
    unit: str
    unit_type: str
    sqft: float
    tenant: str
    status: str
    is_occupied: bool
    market_rent: float
    actual_rent: float
    lease_start: Optional[str]
    lease_end: Optional[str]


@dataclass
class RolloverUnit:
    unit: str
    tenant: str
    lease_end: str
    days_remaining: int
    monthly_rent: float
    annual_rent: float
    bucket: str  # "expiring_90d" or "expired_mtm"


@dataclass
class UnderwritingSummary:
    as_of_date: str
    total_units: int
    occupied_units: int
    vacant_units: int
    total_sqft: float
    physical_occupancy_pct: float
    economic_occupancy_pct: float
    gpr_monthly: float
    gpr_annual: float
    vacancy_loss_monthly: float
    vacancy_loss_annual: float
    loss_to_lease_monthly: float
    loss_to_lease_annual: float
    loss_to_lease_pct_of_gpr: float
    in_place_rent_monthly: float
    in_place_rent_annual: float
    other_income_annual: float
    egi_annual: float
    opex_annual: float
    opex_ratio_pct: float
    noi_monthly: float
    noi_annual: float
    noi_margin_pct: float
    noi_per_unit_annual: float
    purchase_price: Optional[float]
    cap_rate_pct: Optional[float]
    price_per_unit: Optional[float]
    price_per_sqft: Optional[float]
    loan_amount: Optional[float]
    interest_rate_pct: Optional[float]
    amort_years: Optional[int]
    io_only: bool
    ltv_pct: Optional[float]
    debt_yield_pct: Optional[float]
    annual_debt_service: Optional[float]
    dscr: Optional[float]
    dscr_min_threshold: float
    dscr_status: str  # "PASS", "FAIL", or "N/A"
    rollover_90d_units: int
    rollover_90d_pct_units: float
    rollover_90d_monthly_rent: float
    rollover_90d_annual_rent: float
    rollover_90d_pct_rent: float
    expired_mtm_units: int
    expired_mtm_monthly_rent: float
    rollover_details: List[RolloverUnit]


def _normalize_header(raw: str) -> str:
    cleaned = raw.strip().lower()
    cleaned = re.sub(r"[^a-z0-9#]+", "_", cleaned).strip("_")
    return cleaned


def _resolve_columns(fieldnames: Sequence[str]) -> Dict[str, str]:
    normalized = {_normalize_header(name): name for name in fieldnames if name}
    mapping: Dict[str, str] = {}
    for canonical, aliases in HEADER_ALIASES.items():
        for alias in aliases:
            if alias in normalized:
                mapping[canonical] = normalized[alias]
                break
    return mapping


def _parse_money(value: Optional[str]) -> float:
    if value is None:
        return 0.0
    text = value.strip()
    if not text or text in {"-", "—", "N/A", "n/a", "null", "None"}:
        return 0.0
    negative = text.startswith("(") and text.endswith(")")
    cleaned = re.sub(r"[^0-9.\-]", "", text)
    if not cleaned or cleaned in {"-", "."}:
        return 0.0
    amount = float(cleaned)
    return -abs(amount) if negative else amount


def _parse_date(value: Optional[str]) -> Optional[date]:
    if not value:
        return None
    text = value.strip()
    if not text or text.upper() in {"MTM", "M-T-M", "MONTH-TO-MONTH", "N/A", "NONE", "-", "—"}:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _infer_occupied(status_raw: str, tenant: str, actual_rent: float) -> bool:
    status_l = status_raw.strip().lower()
    if status_l:
        if any(kw in status_l for kw in VACANT_STATUS_KEYWORDS):
            return False
        if any(kw in status_l for kw in ("occupied", "current", "leased", "notice", "mtm", "active")):
            return True
    if tenant.strip().lower() in {"", "vacant", "unoccupied", "n/a", "none", "-"} and actual_rent <= 0:
        return False
    return actual_rent > 0 or bool(tenant.strip())


def parse_rent_roll_csv(csv_path: Path) -> List[UnitRecord]:
    """Parse a standard multifamily or commercial rent roll CSV."""
    if not csv_path.exists():
        raise FileNotFoundError(f"Rent roll CSV not found: {csv_path}")

    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            raise ValueError("CSV file has no header row.")
        cols = _resolve_columns(reader.fieldnames)
        if "unit" not in cols:
            raise ValueError(
                f"Could not locate a Unit column in CSV headers: {list(reader.fieldnames)}"
            )
        if "actual_rent" not in cols and "market_rent" not in cols:
            raise ValueError(
                f"CSV must contain at least a rent column (actual_rent or market_rent). Found: {list(reader.fieldnames)}"
            )

        units: List[UnitRecord] = []
        for row in reader:
            unit_label = (row.get(cols["unit"]) or "").strip()
            if not unit_label or unit_label.lower() in SUMMARY_UNIT_LABELS:
                continue

            tenant = (row.get(cols["tenant"]) or "").strip() if "tenant" in cols else ""
            status = (row.get(cols["status"]) or "").strip() if "status" in cols else ""
            unit_type = (row.get(cols["unit_type"]) or "").strip() if "unit_type" in cols else ""
            sqft = _parse_money(row.get(cols["sqft"])) if "sqft" in cols else 0.0

            actual_rent = _parse_money(row.get(cols["actual_rent"])) if "actual_rent" in cols else 0.0
            market_rent = _parse_money(row.get(cols["market_rent"])) if "market_rent" in cols else 0.0
            is_occupied = _infer_occupied(status, tenant, actual_rent)

            if market_rent <= 0 and actual_rent > 0:
                market_rent = actual_rent
            if not is_occupied:
                actual_rent = 0.0

            lease_start_dt = _parse_date(row.get(cols["lease_start"])) if "lease_start" in cols else None
            lease_end_dt = _parse_date(row.get(cols["lease_end"])) if "lease_end" in cols else None

            units.append(
                UnitRecord(
                    unit=unit_label,
                    unit_type=unit_type,
                    sqft=sqft,
                    tenant=tenant,
                    status=status or ("Occupied" if is_occupied else "Vacant"),
                    is_occupied=is_occupied,
                    market_rent=market_rent,
                    actual_rent=actual_rent,
                    lease_start=lease_start_dt.isoformat() if lease_start_dt else None,
                    lease_end=lease_end_dt.isoformat() if lease_end_dt else None,
                )
            )

    if not units:
        raise ValueError("No unit rows were found in the rent roll CSV.")
    return units


def compute_annual_debt_service(
    loan_amount: float,
    interest_rate_pct: float,
    amort_years: int = 30,
    io_only: bool = False,
) -> float:
    """Compute annual debt service for an amortizing or interest-only loan."""
    if loan_amount <= 0:
        raise ValueError("Loan amount must be positive.")
    if interest_rate_pct < 0:
        raise ValueError("Interest rate cannot be negative.")
    if not io_only and amort_years <= 0:
        raise ValueError("Amortization period must be positive.")

    annual_rate = interest_rate_pct / 100.0
    if io_only:
        return loan_amount * annual_rate

    monthly_rate = annual_rate / 12.0
    n_payments = amort_years * 12
    if monthly_rate == 0:
        monthly_pmt = loan_amount / n_payments
    else:
        factor = (1.0 + monthly_rate) ** n_payments
        monthly_pmt = loan_amount * (monthly_rate * factor) / (factor - 1.0)
    return monthly_pmt * 12.0


def underwrite_rent_roll(
    units: Sequence[UnitRecord],
    *,
    opex_ratio_pct: float = 40.0,
    annual_opex: Optional[float] = None,
    other_income_annual: float = 0.0,
    purchase_price: Optional[float] = None,
    loan_amount: Optional[float] = None,
    interest_rate_pct: Optional[float] = None,
    amort_years: int = 30,
    io_only: bool = False,
    annual_debt_service: Optional[float] = None,
    dscr_min: float = 1.25,
    as_of: Optional[date] = None,
) -> UnderwritingSummary:
    """Compute multifamily/commercial underwriting KPIs from parsed unit records."""
    if not units:
        raise ValueError("At least one unit is required for underwriting.")
    if opex_ratio_pct < 0 or opex_ratio_pct > 100:
        raise ValueError("--opex-ratio must be between 0 and 100.")
    if purchase_price is not None and purchase_price <= 0:
        raise ValueError("--purchase-price must be positive.")
    if annual_debt_service is not None and annual_debt_service <= 0:
        raise ValueError("--annual-debt-service must be positive.")

    ref_date = as_of or date.today()
    horizon_90d = ref_date + timedelta(days=90)

    total_units = len(units)
    occupied_list = [u for u in units if u.is_occupied]
    vacant_list = [u for u in units if not u.is_occupied]
    occupied_units = len(occupied_list)
    vacant_units = len(vacant_list)
    total_sqft = sum(u.sqft for u in units)

    gpr_monthly = sum(u.market_rent for u in units)
    gpr_annual = gpr_monthly * 12.0

    vacancy_loss_monthly = sum(u.market_rent for u in vacant_list)
    vacancy_loss_annual = vacancy_loss_monthly * 12.0

    loss_to_lease_monthly = sum(u.market_rent - u.actual_rent for u in occupied_list)
    loss_to_lease_annual = loss_to_lease_monthly * 12.0
    loss_to_lease_pct_of_gpr = (loss_to_lease_annual / gpr_annual * 100.0) if gpr_annual > 0 else 0.0

    in_place_rent_monthly = sum(u.actual_rent for u in occupied_list)
    in_place_rent_annual = in_place_rent_monthly * 12.0

    physical_occupancy_pct = occupied_units / total_units * 100.0
    economic_occupancy_pct = (in_place_rent_annual / gpr_annual * 100.0) if gpr_annual > 0 else 0.0

    egi_annual = in_place_rent_annual + other_income_annual
    if annual_opex is not None:
        opex_val = annual_opex
        effective_opex_ratio = (opex_val / egi_annual * 100.0) if egi_annual > 0 else 0.0
    else:
        effective_opex_ratio = opex_ratio_pct
        opex_val = egi_annual * (opex_ratio_pct / 100.0)

    noi_annual = egi_annual - opex_val
    noi_monthly = noi_annual / 12.0
    noi_margin_pct = (noi_annual / egi_annual * 100.0) if egi_annual > 0 else 0.0
    noi_per_unit_annual = noi_annual / total_units

    cap_rate_pct: Optional[float] = None
    price_per_unit: Optional[float] = None
    price_per_sqft: Optional[float] = None
    if purchase_price is not None:
        cap_rate_pct = noi_annual / purchase_price * 100.0
        price_per_unit = purchase_price / total_units
        if total_sqft > 0:
            price_per_sqft = purchase_price / total_sqft

    ads_val = annual_debt_service
    if ads_val is None and loan_amount is not None and interest_rate_pct is not None:
        ads_val = compute_annual_debt_service(
            loan_amount=loan_amount,
            interest_rate_pct=interest_rate_pct,
            amort_years=amort_years,
            io_only=io_only,
        )

    dscr: Optional[float] = None
    dscr_status = "N/A"
    if ads_val is not None and ads_val > 0:
        dscr = noi_annual / ads_val
        dscr_status = "PASS" if dscr >= dscr_min else "FAIL"

    ltv_pct: Optional[float] = None
    if loan_amount is not None and purchase_price is not None:
        ltv_pct = loan_amount / purchase_price * 100.0

    debt_yield_pct: Optional[float] = None
    if loan_amount is not None and loan_amount > 0:
        debt_yield_pct = noi_annual / loan_amount * 100.0

    rollover_details: List[RolloverUnit] = []
    for u in occupied_list:
        if not u.lease_end:
            continue
        exp_dt = date.fromisoformat(u.lease_end)
        days_rem = (exp_dt - ref_date).days
        if exp_dt < ref_date:
            rollover_details.append(
                RolloverUnit(
                    unit=u.unit,
                    tenant=u.tenant or "(Unnamed)",
                    lease_end=u.lease_end,
                    days_remaining=days_rem,
                    monthly_rent=u.actual_rent,
                    annual_rent=u.actual_rent * 12.0,
                    bucket="expired_mtm",
                )
            )
        elif exp_dt <= horizon_90d:
            rollover_details.append(
                RolloverUnit(
                    unit=u.unit,
                    tenant=u.tenant or "(Unnamed)",
                    lease_end=u.lease_end,
                    days_remaining=days_rem,
                    monthly_rent=u.actual_rent,
                    annual_rent=u.actual_rent * 12.0,
                    bucket="expiring_90d",
                )
            )

    rollover_details.sort(key=lambda item: (item.days_remaining, item.unit))

    rolling_90 = [r for r in rollover_details if r.bucket == "expiring_90d"]
    expired_mtm = [r for r in rollover_details if r.bucket == "expired_mtm"]

    rollover_90d_units = len(rolling_90)
    rollover_90d_pct_units = rollover_90d_units / total_units * 100.0
    rollover_90d_monthly = sum(r.monthly_rent for r in rolling_90)
    rollover_90d_annual = rollover_90d_monthly * 12.0
    rollover_90d_pct_rent = (
        rollover_90d_annual / in_place_rent_annual * 100.0 if in_place_rent_annual > 0 else 0.0
    )

    return UnderwritingSummary(
        as_of_date=ref_date.isoformat(),
        total_units=total_units,
        occupied_units=occupied_units,
        vacant_units=vacant_units,
        total_sqft=round(total_sqft, 2),
        physical_occupancy_pct=round(physical_occupancy_pct, 2),
        economic_occupancy_pct=round(economic_occupancy_pct, 2),
        gpr_monthly=round(gpr_monthly, 2),
        gpr_annual=round(gpr_annual, 2),
        vacancy_loss_monthly=round(vacancy_loss_monthly, 2),
        vacancy_loss_annual=round(vacancy_loss_annual, 2),
        loss_to_lease_monthly=round(loss_to_lease_monthly, 2),
        loss_to_lease_annual=round(loss_to_lease_annual, 2),
        loss_to_lease_pct_of_gpr=round(loss_to_lease_pct_of_gpr, 2),
        in_place_rent_monthly=round(in_place_rent_monthly, 2),
        in_place_rent_annual=round(in_place_rent_annual, 2),
        other_income_annual=round(other_income_annual, 2),
        egi_annual=round(egi_annual, 2),
        opex_annual=round(opex_val, 2),
        opex_ratio_pct=round(effective_opex_ratio, 2),
        noi_monthly=round(noi_monthly, 2),
        noi_annual=round(noi_annual, 2),
        noi_margin_pct=round(noi_margin_pct, 2),
        noi_per_unit_annual=round(noi_per_unit_annual, 2),
        purchase_price=round(purchase_price, 2) if purchase_price is not None else None,
        cap_rate_pct=round(cap_rate_pct, 2) if cap_rate_pct is not None else None,
        price_per_unit=round(price_per_unit, 2) if price_per_unit is not None else None,
        price_per_sqft=round(price_per_sqft, 2) if price_per_sqft is not None else None,
        loan_amount=round(loan_amount, 2) if loan_amount is not None else None,
        interest_rate_pct=round(interest_rate_pct, 4) if interest_rate_pct is not None else None,
        amort_years=amort_years if (loan_amount is not None and not io_only) else None,
        io_only=io_only,
        ltv_pct=round(ltv_pct, 2) if ltv_pct is not None else None,
        debt_yield_pct=round(debt_yield_pct, 2) if debt_yield_pct is not None else None,
        annual_debt_service=round(ads_val, 2) if ads_val is not None else None,
        dscr=round(dscr, 2) if dscr is not None else None,
        dscr_min_threshold=round(dscr_min, 2),
        dscr_status=dscr_status,
        rollover_90d_units=rollover_90d_units,
        rollover_90d_pct_units=round(rollover_90d_pct_units, 2),
        rollover_90d_monthly_rent=round(rollover_90d_monthly, 2),
        rollover_90d_annual_rent=round(rollover_90d_annual, 2),
        rollover_90d_pct_rent=round(rollover_90d_pct_rent, 2),
        expired_mtm_units=len(expired_mtm),
        expired_mtm_monthly_rent=round(sum(r.monthly_rent for r in expired_mtm), 2),
        rollover_details=rollover_details,
    )


def _fmt_currency(value: float) -> str:
    return f"-${abs(value):,.2f}" if value < 0 else f"${value:,.2f}"


def format_markdown(summary: UnderwritingSummary, title: str = "Rent Roll Underwriting Summary") -> str:
    """Format an underwriting summary as clean Markdown tables."""
    lines = [
        f"# {title}",
        "",
        f"- **As-Of Date:** `{summary.as_of_date}`",
        f"- **Units:** {summary.occupied_units} Occupied / {summary.vacant_units} Vacant ({summary.total_units} Total)",
        f"- **Physical Occupancy:** {summary.physical_occupancy_pct:.2f}% | **Economic Occupancy:** {summary.economic_occupancy_pct:.2f}%",
        "",
        "## Income & NOI Waterfall (Annualized)",
        "",
        "| Line Item | Monthly | Annual | Notes |",
        "| --- | ---: | ---: | --- |",
        f"| Gross Potential Rent (GPR) | {_fmt_currency(summary.gpr_monthly)} | {_fmt_currency(summary.gpr_annual)} | Market rent across {summary.total_units} units |",
        f"| Less: Vacancy Loss | {_fmt_currency(-summary.vacancy_loss_monthly)} | {_fmt_currency(-summary.vacancy_loss_annual)} | {summary.vacant_units} vacant unit(s) at market |",
        f"| Less: Loss-to-Lease (LTL) | {_fmt_currency(-summary.loss_to_lease_monthly)} | {_fmt_currency(-summary.loss_to_lease_annual)} | {summary.loss_to_lease_pct_of_gpr:.2f}% of GPR |",
        f"| In-Place Rental Income | {_fmt_currency(summary.in_place_rent_monthly)} | {_fmt_currency(summary.in_place_rent_annual)} | {summary.economic_occupancy_pct:.2f}% Economic Occupancy |",
    ]

    if summary.other_income_annual != 0:
        lines.append(
            f"| Plus: Other Income | {_fmt_currency(summary.other_income_annual / 12.0)} | {_fmt_currency(summary.other_income_annual)} | Parking / RUBS / fees |"
        )

    lines.extend(
        [
            f"| **Effective Gross Income (EGI)** | **{_fmt_currency(summary.egi_annual / 12.0)}** | **{_fmt_currency(summary.egi_annual)}** | |",
            f"| Less: Operating Expenses | {_fmt_currency(-summary.opex_annual / 12.0)} | {_fmt_currency(-summary.opex_annual)} | {summary.opex_ratio_pct:.2f}% OpEx ratio |",
            f"| **Net Operating Income (NOI)** | **{_fmt_currency(summary.noi_monthly)}** | **{_fmt_currency(summary.noi_annual)}** | {summary.noi_margin_pct:.2f}% margin ({_fmt_currency(summary.noi_per_unit_annual)}/unit) |",
            "",
        ]
    )

    if summary.purchase_price is not None or summary.annual_debt_service is not None:
        lines.extend(["## Valuation & Debt Coverage", "", "| Metric | Value |", "| --- | ---: |"])
        if summary.purchase_price is not None:
            lines.append(f"| Purchase Price | {_fmt_currency(summary.purchase_price)} |")
            lines.append(f"| Going-In Cap Rate | {summary.cap_rate_pct:.2f}% |")
            lines.append(f"| Price per Unit | {_fmt_currency(summary.price_per_unit or 0.0)} |")
            if summary.price_per_sqft is not None:
                lines.append(f"| Price per SqFt | {_fmt_currency(summary.price_per_sqft)} |")
        if summary.loan_amount is not None:
            terms = (
                f"{summary.interest_rate_pct:.2f}% IO"
                if summary.io_only
                else f"{summary.interest_rate_pct:.2f}% / {summary.amort_years}yr amort"
            )
            lines.append(f"| Loan Amount | {_fmt_currency(summary.loan_amount)} ({terms}) |")
            if summary.ltv_pct is not None:
                lines.append(f"| Loan-to-Value (LTV) | {summary.ltv_pct:.2f}% |")
            if summary.debt_yield_pct is not None:
                lines.append(f"| Debt Yield | {summary.debt_yield_pct:.2f}% |")
        if summary.annual_debt_service is not None:
            lines.append(f"| Annual Debt Service (ADS) | {_fmt_currency(summary.annual_debt_service)} |")
            lines.append(
                f"| **DSCR (Lender Min {summary.dscr_min_threshold:.2f}x)** | **{summary.dscr:.2f}x — {summary.dscr_status}** |"
            )
        lines.append("")

    lines.extend(
        [
            "## 90-Day Lease Rollover Risk",
            "",
            f"- **Expiring in ≤ 90 Days:** {summary.rollover_90d_units} unit(s) ({summary.rollover_90d_pct_units:.2f}% of units) — {_fmt_currency(summary.rollover_90d_monthly_rent)}/mo ({summary.rollover_90d_pct_rent:.2f}% of in-place rent)",
            f"- **Expired / Month-to-Month:** {summary.expired_mtm_units} unit(s) — {_fmt_currency(summary.expired_mtm_monthly_rent)}/mo",
            "",
        ]
    )

    if summary.rollover_details:
        lines.extend(
            [
                "| Unit | Tenant | Lease End | Days Remaining | Monthly Rent | Risk Bucket |",
                "| --- | --- | --- | ---: | ---: | --- |",
            ]
        )
        for item in summary.rollover_details:
            label = "Expiring ≤ 90d" if item.bucket == "expiring_90d" else "Expired / MTM"
            lines.append(
                f"| {item.unit} | {item.tenant} | {item.lease_end} | {item.days_remaining} | {_fmt_currency(item.monthly_rent)} | {label} |"
            )
        lines.append("")

    return "\n".join(lines)


def format_json(summary: UnderwritingSummary) -> str:
    return json.dumps(asdict(summary), indent=2) + "\n"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="rentroll_noi.py",
        description=(
            "Parse a multifamily/commercial rent roll CSV and compute Occupancy, GPR, "
            "Loss-to-Lease, EGI, NOI, Cap Rate, Debt Service, DSCR, and 90-day lease rollover risk."
        ),
    )
    parser.add_argument("csv_path", type=Path, help="Path to the rent roll CSV file.")
    parser.add_argument(
        "--opex-ratio",
        type=float,
        default=40.0,
        help="Operating expense ratio as a percentage of EGI (default: 40.0). Ignored if --annual-opex is set.",
    )
    parser.add_argument(
        "--annual-opex",
        type=float,
        default=None,
        help="Exact annual operating expenses in dollars (overrides --opex-ratio).",
    )
    parser.add_argument(
        "--other-income",
        type=float,
        default=0.0,
        help="Annual other income (parking, laundry, RUBS) in dollars (default: 0).",
    )
    parser.add_argument(
        "--purchase-price",
        type=float,
        default=None,
        help="Acquisition price in dollars for Cap Rate and Price/Unit calculations.",
    )
    parser.add_argument(
        "--loan-amount",
        type=float,
        default=None,
        help="Debt principal in dollars (used with --interest-rate and --amort-years).",
    )
    parser.add_argument(
        "--interest-rate",
        type=float,
        default=None,
        help="Annual mortgage interest rate in percent (e.g., 6.5).",
    )
    parser.add_argument(
        "--amort-years",
        type=int,
        default=30,
        help="Amortization period in years (default: 30).",
    )
    parser.add_argument(
        "--io-only",
        action="store_true",
        help="Treat loan as interest-only when computing Annual Debt Service.",
    )
    parser.add_argument(
        "--annual-debt-service",
        type=float,
        default=None,
        help="Override Annual Debt Service directly in dollars.",
    )
    parser.add_argument(
        "--dscr-min",
        type=float,
        default=1.25,
        help="Lender minimum DSCR threshold for PASS/FAIL flag (default: 1.25).",
    )
    parser.add_argument(
        "--as-of",
        default=None,
        help="Reference date (YYYY-MM-DD) for 90-day lease rollover risk (default: today).",
    )
    parser.add_argument(
        "--format",
        choices=["markdown", "json"],
        default="markdown",
        dest="output_format",
        help="Output format: 'markdown' or 'json' (default: markdown).",
    )
    parser.add_argument(
        "--title",
        default="Rent Roll Underwriting Summary",
        help="Heading title for Markdown output.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Optional output file path (defaults to stdout).",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        ref_date = date.fromisoformat(args.as_of) if args.as_of else date.today()
    except ValueError:
        print(f"Error: --as-of must be in YYYY-MM-DD format, got '{args.as_of}'.", file=sys.stderr)
        return 2

    if (args.loan_amount is not None) ^ (args.interest_rate is not None):
        if args.annual_debt_service is None:
            print(
                "Error: Provide both --loan-amount and --interest-rate (or pass --annual-debt-service directly).",
                file=sys.stderr,
            )
            return 2

    try:
        units = parse_rent_roll_csv(args.csv_path)
        summary = underwrite_rent_roll(
            units,
            opex_ratio_pct=args.opex_ratio,
            annual_opex=args.annual_opex,
            other_income_annual=args.other_income,
            purchase_price=args.purchase_price,
            loan_amount=args.loan_amount,
            interest_rate_pct=args.interest_rate,
            amort_years=args.amort_years,
            io_only=args.io_only,
            annual_debt_service=args.annual_debt_service,
            dscr_min=args.dscr_min,
            as_of=ref_date,
        )
    except (FileNotFoundError, ValueError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2

    rendered = (
        format_json(summary)
        if args.output_format == "json"
        else format_markdown(summary, title=args.title)
    )

    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(rendered, encoding="utf-8")
    else:
        sys.stdout.write(rendered)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
