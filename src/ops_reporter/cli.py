"""Command line entry point: python -m ops_reporter.cli --input-dir ./samples"""

import argparse
import sys
from datetime import date
from pathlib import Path

from pydantic import ValidationError

from ops_reporter.analytics import (
    METRIC_LABELS,
    Report,
    build_report,
    format_change,
    format_metric,
)
from ops_reporter.config import (
    DIGEST_FILE,
    SENT_LOG_FILE,
    WORKBOOK_FILE,
    ReportError,
    Settings,
)
from ops_reporter.digest import dispatch, render_digest
from ops_reporter.workbook import write_workbook


def main(argv: list[str] | None = None) -> int:
    args = _parse_args(argv)
    try:
        settings = Settings(**{key: value for key, value in vars(args).items() if key != "as_of"})
        _run(settings, args.as_of)
    except ValidationError as error:
        for problem in error.errors():
            name = ".".join(str(part) for part in problem["loc"]).upper()
            message = problem["msg"].removeprefix("Value error, ")
            print(f"error: {f'{name}: ' if name else ''}{message}", file=sys.stderr)
        return 2
    except ReportError as error:
        print(f"error: {error}", file=sys.stderr)
        return 1
    return 0


def _parse_args(argv: list[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="python -m ops_reporter.cli",
        description="Build the weekly operations workbook and email digest from CSV exports.",
        argument_default=argparse.SUPPRESS,
    )
    parser.add_argument(
        "--input-dir", type=Path, help="folder with the three CSV exports (default: ./samples)"
    )
    parser.add_argument(
        "--output-dir", type=Path, help="folder for the generated files (default: ./output)"
    )
    parser.add_argument(
        "--as-of",
        type=date.fromisoformat,
        default=date.today(),
        metavar="YYYY-MM-DD",
        help="report date, used to age pending orders (default: today)",
    )
    return parser.parse_args(argv)


def _run(settings: Settings, as_of: date) -> None:
    report = build_report(settings, as_of)
    try:
        settings.output_dir.mkdir(parents=True, exist_ok=True)
    except OSError as error:
        raise ReportError(f"{settings.output_dir} could not be created: {error}") from error
    workbook_path = settings.output_dir / WORKBOOK_FILE
    digest_path = settings.output_dir / DIGEST_FILE
    log_path = settings.output_dir / SENT_LOG_FILE

    write_workbook(report, workbook_path)
    html = render_digest(report)
    digest_path.write_text(html, encoding="utf-8")
    _print_summary(report)
    print(f"\nWorkbook  {workbook_path}\nDigest    {digest_path}")

    dispatch(report, html, workbook_path, settings)
    if settings.mode == "live":
        print(f"Sent to   {', '.join(settings.recipients)}")
    else:
        print(f"Send log  {log_path} (mock mode, no email sent)")


def _print_summary(report: Report) -> None:
    print(f"Weekly operations report, as of {report.as_of.isoformat()}\n{report.headline}\n")
    print(f"{'':<20}{'This week':>14}{'Previous week':>16}{'Change':>10}")
    for metric, label in METRIC_LABELS.items():
        current = format_metric(metric, getattr(report.kpis.current, metric))
        previous = format_metric(metric, getattr(report.kpis.previous, metric))
        change = format_change(report.kpis.wow_delta_pct[metric])
        print(f"{label:<20}{current:>14}{previous:>16}{change:>10}")

    audit = report.audit
    print(
        f"\nCleaning: {audit.raw_rows} rows read, {audit.blank_rows_dropped} blank, "
        f"{audit.duplicates_removed} duplicate, {audit.invalid_rows_quarantined} quarantined, "
        f"{audit.clean_rows} clean"
    )
    if report.anomalies:
        print()
    for item in report.anomalies:
        print(f"{item.severity:<8}{item.anomaly_type:<19}{item.order_id:<10}{item.details}")


if __name__ == "__main__":
    sys.exit(main())
