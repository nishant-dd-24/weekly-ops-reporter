"""End-to-end checks on the generated samples, plus one KPI fixture worked out by hand."""

import json
import re
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from generate_messy_csvs import write_samples
from openpyxl import load_workbook

from ops_reporter.analytics import build_report, compute_kpis
from ops_reporter.cleaner import clean_orders
from ops_reporter.cli import main
from ops_reporter.config import Settings

AS_OF = date(2026, 12, 23)


@pytest.fixture
def samples(tmp_path: Path) -> Path:
    folder = tmp_path / "samples"
    write_samples(folder)
    return folder


@pytest.fixture
def output(samples: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """Files from one mock run of the command line, whatever the local .env says."""
    monkeypatch.chdir(tmp_path)
    monkeypatch.setenv("MODE", "mock")
    folder = tmp_path / "output"
    arguments = ["--input-dir", str(samples), "--output-dir", str(folder)]
    assert main([*arguments, "--as-of", AS_OF.isoformat()]) == 0
    return folder


def test_dirty_csv_cleaning_and_dedupe(samples: Path) -> None:
    result = clean_orders(samples)
    orders, audit = result.orders, result.audit

    assert audit.raw_rows == 55
    assert audit.blank_rows_dropped == 3
    assert audit.duplicates_removed == 2
    assert audit.invalid_rows_quarantined == 1
    assert audit.clean_rows == len(orders) == 55 - 3 - 2 - 1

    assert all(re.fullmatch(r"\d{4}-\d{2}-\d{2}", text) for text in orders["order_date"])
    assert set(orders["status"]) == {"SHIPPED", "PENDING", "CANCELLED", "REFUNDED"}
    assert not orders.duplicated(["period", "order_id"]).any()
    assert "Uncategorized" not in set(orders["category"])

    # SO-10439 was exported as pending and again once shipped. The later row wins.
    repeated = orders[orders["order_id"] == "SO-10439"].iloc[0]
    assert (repeated["status"], repeated["order_date"]) == ("SHIPPED", "2026-12-21")


def test_wow_kpi_calculations_exact(tmp_path: Path) -> None:
    header = "order_id,order_date,customer,sku,amount,status\n"
    (tmp_path / "categories_lookup.csv").write_text("sku,product,category\nA1,Desk,Furniture\n")
    (tmp_path / "orders_current_week.csv").write_text(
        header
        + "C1,2026-12-21,Ironside Machine Works,A1,100.00,shipped\n"
        + 'C2,12/21/2026,Maple Street Books,A1,"$250.50",PENDING\n'
        + "C3,21-Dec-2026,Cedar & Pine Architects,A1,99.50,Shipped\n"
        + "C4,2026-12-22,Harborview Dental Group,A1,200.00,cancelled\n"
    )
    (tmp_path / "orders_prev_week.csv").write_text(
        header
        + "P1,2026-12-14,Ironside Machine Works,A1,400.00,SHIPPED\n"
        + "P2,2026-12-14,Maple Street Books,A1,200.00,SHIPPED\n"
        + "P3,2026-12-15,Cedar & Pine Architects,A1,100.00,SHIPPED\n"
        + "P4,2026-12-15,Harborview Dental Group,A1,100.00,SHIPPED\n"
        + "P5,2026-12-16,Harborview Dental Group,A1,40.00,REFUNDED\n"
    )

    kpis = compute_kpis(clean_orders(tmp_path).orders)

    # 100.00 + 250.50 + 99.50 = 450.00 over 3 orders. The cancelled 200.00 is not revenue,
    # but it is one of the 4 orders, 2 of which shipped.
    assert kpis.current.total_revenue == Decimal("450.00")
    assert kpis.current.order_count == 4
    assert kpis.current.avg_order_value == Decimal("150.00")
    assert kpis.current.fulfillment_rate_pct == Decimal("50")

    # 400 + 200 + 100 + 100 = 800.00 over 4 orders. The refunded 40.00 is not revenue,
    # but it is one of the 5 orders, 4 of which shipped.
    assert kpis.previous.total_revenue == Decimal("800.00")
    assert kpis.previous.order_count == 5
    assert kpis.previous.avg_order_value == Decimal("200.00")
    assert kpis.previous.fulfillment_rate_pct == Decimal("80")

    assert kpis.wow_delta_pct == {
        "total_revenue": Decimal("-43.75"),  # 450 / 800
        "order_count": Decimal("-20"),  # 4 / 5
        "avg_order_value": Decimal("-25"),  # 150 / 200
        "fulfillment_rate_pct": Decimal("-37.5"),  # 50 / 80
    }


def test_anomaly_detection_flags_stalled_and_invalid(samples: Path) -> None:
    report = build_report(Settings(_env_file=None, input_dir=samples), AS_OF)
    found = {(item.anomaly_type, item.order_id): item for item in report.anomalies}

    # SO-10429 is pending for exactly 5 days, so it must not be here.
    assert set(found) == {
        ("STALLED_ORDER", "SO-10421"),
        ("STALLED_ORDER", "SO-10424"),
        ("INVALID_AMOUNT", "SO-10438"),
        ("WOW_REVENUE_DROP", ""),
    }
    assert found["STALLED_ORDER", "SO-10421"].severity == "HIGH"
    assert found["INVALID_AMOUNT", "SO-10438"].severity == "HIGH"
    assert found["INVALID_AMOUNT", "SO-10438"].amount == Decimal("-50.00")
    assert found["WOW_REVENUE_DROP", ""].severity == "MEDIUM"

    # The invalid row is left out of revenue. Stalled orders are valid, so they still count.
    assert "SO-10438" not in set(report.orders["order_id"])
    assert {"SO-10421", "SO-10424"} <= set(report.orders["order_id"])
    current = report.orders[report.orders["period"] == "current"]
    assert (current["amount"] > 0).all()
    paying = current[current["status"].isin(["SHIPPED", "PENDING"])]
    assert report.kpis.current.total_revenue == sum(paying["amount"])


def test_workbook_tabs_formulas_and_chart(output: Path) -> None:
    workbook = load_workbook(output / "weekly_ops_dashboard.xlsx", data_only=False)
    assert workbook.sheetnames == ["Executive_KPIs", "Anomalies_Action_List", "Cleaned_Orders"]

    sheet = workbook["Executive_KPIs"]
    rows = {row[0].value: row for row in sheet.iter_rows(min_row=5) if row[0].value}
    for metric in ("Total revenue", "Orders", "Average order value", "Fulfillment rate"):
        _, current, previous, change, _ = rows[metric]
        assert current.value.startswith("=") and "Cleaned_Orders!" in current.value
        assert previous.value.startswith("=") and "Cleaned_Orders!" in previous.value
        assert change.value.startswith("=")
    assert len(sheet._charts) >= 1

    assert workbook["Anomalies_Action_List"].max_row == 1 + 4
    assert workbook["Cleaned_Orders"].max_row == 1 + 49
    assert all(tab.freeze_panes for tab in workbook)


def test_html_digest_rendered_and_logged(output: Path) -> None:
    digest = (output / "weekly_digest.html").read_text(encoding="utf-8")
    assert "$13,172.51" in digest
    assert "4 items need attention" in digest
    assert "SO-10421" in digest

    entries = (output / "sent_log.jsonl").read_text(encoding="utf-8").splitlines()
    assert len(entries) == 1
    entry = json.loads(entries[0])
    assert entry["status"] == "mock"
    assert entry["total_revenue"] == "13172.51"
    assert entry["anomaly_count"] == 4
