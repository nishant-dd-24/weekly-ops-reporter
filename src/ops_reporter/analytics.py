"""Week-over-week KPIs and the anomaly rules."""

from dataclasses import dataclass
from datetime import date
from decimal import Decimal

import pandas as pd

from ops_reporter.cleaner import CURRENT, PREVIOUS, CleaningResult

STALLED_ORDER = "STALLED_ORDER"
INVALID_AMOUNT = "INVALID_AMOUNT"
UNREADABLE_RECORD = "UNREADABLE_RECORD"
WOW_REVENUE_DROP = "WOW_REVENUE_DROP"

HIGH = "HIGH"
MEDIUM = "MEDIUM"

ZERO = Decimal(0)


@dataclass(frozen=True)
class WeekMetrics:
    total_revenue: Decimal
    order_count: int
    avg_order_value: Decimal
    fulfillment_rate_pct: Decimal


@dataclass(frozen=True)
class KpiReport:
    current: WeekMetrics
    previous: WeekMetrics
    # Relative change per metric. None when the previous week is zero.
    wow_delta_pct: dict[str, Decimal | None]


@dataclass(frozen=True)
class CategoryRevenue:
    category: str
    current: Decimal
    previous: Decimal


@dataclass(frozen=True)
class Anomaly:
    severity: str
    anomaly_type: str
    details: str
    recommended_action: str
    order_id: str = ""
    period: str = CURRENT
    order_date: str = ""
    customer: str = ""
    # Text when the source value could not be read as a number.
    amount: Decimal | str | None = None
    status: str = ""


def compute_kpis(orders: pd.DataFrame) -> KpiReport:
    current = _week_metrics(orders[orders["period"] == CURRENT])
    previous = _week_metrics(orders[orders["period"] == PREVIOUS])
    deltas = {
        metric: _change_pct(value, getattr(previous, metric))
        for metric, value in vars(current).items()
    }
    return KpiReport(current=current, previous=previous, wow_delta_pct=deltas)


def revenue_by_category(orders: pd.DataFrame) -> list[CategoryRevenue]:
    """Revenue per category in both weeks, largest current week first."""
    totals: dict[tuple[str, str], Decimal] = {}
    for period, category, amount in zip(orders["period"], orders["category"], orders["amount"]):
        totals[period, category] = totals.get((period, category), ZERO) + amount
    rows = [
        CategoryRevenue(
            category=category,
            current=totals.get((CURRENT, category), ZERO),
            previous=totals.get((PREVIOUS, category), ZERO),
        )
        for category in {category for _, category in totals}
    ]
    return sorted(rows, key=lambda row: (-row.current, -row.previous, row.category))


def detect_anomalies(
    cleaned: CleaningResult,
    kpis: KpiReport,
    as_of: date,
    stalled_days_threshold: int,
    revenue_drop_threshold_pct: float,
) -> list[Anomaly]:
    """Apply every rule, most urgent first."""
    anomalies = [
        *_stalled_orders(cleaned.orders, as_of, stalled_days_threshold),
        *_quarantined_rows(cleaned.quarantined),
        *_revenue_drop(kpis, revenue_drop_threshold_pct),
    ]
    type_order = [STALLED_ORDER, INVALID_AMOUNT, UNREADABLE_RECORD, WOW_REVENUE_DROP]
    return sorted(
        anomalies,
        key=lambda item: (type_order.index(item.anomaly_type), item.order_date, item.order_id),
    )


def format_money(value: Decimal) -> str:
    sign = "-" if value < 0 else ""
    return f"{sign}${abs(value):,.2f}"


def format_change(delta_pct: Decimal | None) -> str:
    return "n/a" if delta_pct is None else f"{delta_pct:+.1f}%"


def _week_metrics(orders: pd.DataFrame) -> WeekMetrics:
    revenue = sum(orders["amount"], ZERO)
    count = len(orders)
    shipped = int((orders["status"] == "SHIPPED").sum())
    return WeekMetrics(
        total_revenue=revenue,
        order_count=count,
        avg_order_value=revenue / count if count else ZERO,
        fulfillment_rate_pct=Decimal(shipped) * 100 / count if count else ZERO,
    )


def _change_pct(current: Decimal | int, previous: Decimal | int) -> Decimal | None:
    if previous == 0:
        return None
    return (Decimal(current) - previous) * 100 / previous


def _stalled_orders(orders: pd.DataFrame, as_of: date, threshold: int) -> list[Anomaly]:
    # The previous week is a past snapshot. Orders still open today are in the current export.
    pending = orders[(orders["period"] == CURRENT) & (orders["status"] == "PENDING")]
    anomalies = []
    for order in pending.itertuples():
        age_days = (as_of - date.fromisoformat(order.order_date)).days
        if age_days > threshold:
            anomalies.append(
                Anomaly(
                    severity=HIGH,
                    anomaly_type=STALLED_ORDER,
                    details=f"Pending for {age_days} days (limit {threshold})",
                    recommended_action="Confirm stock and ship date, then update the customer.",
                    order_id=order.order_id,
                    period=order.period,
                    order_date=order.order_date,
                    customer=order.customer,
                    amount=order.amount,
                    status=order.status,
                )
            )
    return anomalies


def _quarantined_rows(quarantined: pd.DataFrame) -> list[Anomaly]:
    anomalies = []
    for row in quarantined.itertuples():
        has_bad_amount = isinstance(row.amount, Decimal) and row.amount <= 0
        reason = row.reason[0].upper() + row.reason[1:]
        anomalies.append(
            Anomaly(
                severity=HIGH,
                anomaly_type=INVALID_AMOUNT if has_bad_amount else UNREADABLE_RECORD,
                details=(
                    f"{reason}. Excluded from all KPIs ({row.source_file} line {row.source_line})"
                ),
                recommended_action=(
                    "Check the invoice. Correct the amount or record it as a refund."
                    if has_bad_amount
                    else "Correct the row in the source system and export again."
                ),
                order_id=row.order_id,
                period=row.period,
                order_date=row.order_date,
                customer=row.customer,
                amount=row.amount,
                status=row.status,
            )
        )
    return anomalies


def _revenue_drop(kpis: KpiReport, threshold_pct: float) -> list[Anomaly]:
    delta = kpis.wow_delta_pct["total_revenue"]
    if delta is None or delta >= -Decimal(str(threshold_pct)):
        return []
    return [
        Anomaly(
            severity=MEDIUM,
            anomaly_type=WOW_REVENUE_DROP,
            details=(
                f"Revenue fell {abs(delta):.1f}% week over week, from "
                f"{format_money(kpis.previous.total_revenue)} to "
                f"{format_money(kpis.current.total_revenue)} (limit {threshold_pct:g}%)"
            ),
            recommended_action="Find the categories that fell on the Executive_KPIs tab.",
        )
    ]
