"""Executive email digest: rendering, the send log, and mock or SMTP delivery."""

import json
import smtplib
import ssl
from datetime import UTC, datetime
from email.message import EmailMessage
from email.utils import formatdate, make_msgid, parseaddr
from pathlib import Path

from jinja2 import Environment, StrictUndefined

from ops_reporter import theme
from ops_reporter.analytics import (
    ANOMALY_LABELS,
    METRIC_DEFINITIONS,
    METRIC_LABELS,
    WOW_REVENUE_DROP,
    Report,
    format_change,
    format_metric,
    format_money,
)
from ops_reporter.config import SENT_LOG_FILE, ReportError, Settings

MAX_ANOMALIES = 5
SMTP_TIMEOUT_SECONDS = 30
XLSX_SUBTYPE = "vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# Tables and inline styles, because Outlook and Gmail ignore most other layout CSS.
TEMPLATE = """\
{%- set text = "font-family:" ~ theme.EMAIL_FONT_STACK ~ ";color:#" ~ theme.INK ~ ";" -%}
{%- set muted = "font-family:" ~ theme.EMAIL_FONT_STACK ~ ";color:#" ~ theme.MUTED ~ ";" -%}
{%- set rule = "border-bottom:1px solid #" ~ theme.RULE ~ ";" -%}
{%- set number = "text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums;" -%}
{%- set h2 = text ~ "margin:0;padding:32px 0 8px;font-size:18px;line-height:24px;" -%}
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="color-scheme" content="light">
<title>{{ subject }}</title>
</head>
<body style="margin:0;padding:0;background-color:#{{ theme.SURFACE }};">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
<tr><td align="center" style="padding:24px 16px 40px;">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" \
style="max-width:640px;text-align:left;">
<tr><td>
<h1 style="{{ text }}margin:0;font-size:24px;line-height:30px;color:#{{ theme.ACCENT }};">\
Weekly operations report</h1>
<p style="{{ muted }}margin:4px 0 0;font-size:14px;line-height:20px;">\
As of {{ report.as_of.isoformat() }}</p>
<p style="{{ text }}margin:20px 0 20px;font-size:18px;line-height:26px;">{{ report.headline }}</p>

<table width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">
<tr>
{%- for label in ["Metric", "This week", "Previous week", "Change"] %}
<th scope="col" style="{{ muted }}{{ rule }}padding:8px 0 8px {{ 0 if loop.first else 12 }}px;\
font-size:14px;line-height:18px;font-weight:normal;vertical-align:bottom;\
text-align:{{ 'left' if loop.first else 'right' }};">{{ label }}</th>
{%- endfor %}
</tr>
{%- for row in metrics %}
<tr>
<th scope="row" style="{{ text }}{{ rule }}padding:10px 0;font-size:16px;line-height:20px;\
font-weight:normal;text-align:left;">{{ row.label }}</th>
<td style="{{ text }}{{ rule }}{{ number }}padding:10px 0 10px 12px;font-size:16px;\
line-height:20px;font-weight:bold;">{{ row.current }}</td>
<td style="{{ muted }}{{ rule }}{{ number }}padding:10px 0 10px 12px;font-size:16px;\
line-height:20px;">{{ row.previous }}</td>
<td style="{{ text }}{{ rule }}{{ number }}padding:10px 0 10px 12px;font-size:16px;\
line-height:20px;{% if row.is_flagged %}font-weight:bold;color:#{{ theme.CAUTION }};{% endif %}">\
{{ row.change }}</td>
</tr>
{%- endfor %}
</table>

<h2 style="{{ h2 }}">Needs attention ({{ report.anomalies | length }})</h2>
{%- if anomalies %}
<table width="100%" cellpadding="0" cellspacing="0" border="0" \
style="border-collapse:collapse;border-top:1px solid #{{ theme.RULE }};">
{%- for item in anomalies %}
<tr>
<td style="{{ text }}{{ rule }}padding:12px 0;font-size:16px;line-height:22px;\
vertical-align:top;overflow-wrap:anywhere;">
<strong>{{ labels[item.anomaly_type] }}{% if item.order_id %} {{ item.order_id }}{% endif %}\
</strong><span style="color:#{{ severity_colors[item.severity][0] }};"> ({{ item.severity | lower }})</span>
{%- if item.customer %}<br>{{ item.customer }}{% endif %}
<br><span style="color:#{{ theme.MUTED }};">{{ item.details }}</span>
<br>{{ item.recommended_action }}</td>
<td style="{{ text }}{{ rule }}{{ number }}padding:12px 0 12px 16px;font-size:16px;\
line-height:22px;vertical-align:top;">{{ item.amount | amount }}</td>
</tr>
{%- endfor %}
</table>
{%- if hidden_count %}
<p style="{{ muted }}margin:8px 0 0;font-size:14px;line-height:20px;">\
{{ hidden_count }} more on the Anomalies_Action_List tab of the workbook.</p>
{%- endif %}
{%- else %}
<p style="{{ text }}margin:0;font-size:16px;line-height:22px;">\
No stalled orders, invalid rows or large revenue drop this week.</p>
{%- endif %}

<h2 style="{{ h2 }}">Data cleaning</h2>
<table width="100%" cellpadding="0" cellspacing="0" border="0" \
style="border-collapse:collapse;border-top:1px solid #{{ theme.RULE }};">
{%- for label, value in audit_rows %}
<tr>
<th scope="row" style="{{ text }}{{ rule }}padding:6px 0;font-size:16px;line-height:20px;\
font-weight:{{ 'bold' if loop.last else 'normal' }};text-align:left;">{{ label }}</th>
<td style="{{ text }}{{ rule }}{{ number }}padding:6px 0 6px 12px;font-size:16px;\
line-height:20px;font-weight:{{ 'bold' if loop.last else 'normal' }};">\
{{ "{:,}".format(value) }}</td>
</tr>
{%- endfor %}
</table>

<p style="{{ muted }}margin:24px 0 0;font-size:14px;line-height:20px;">\
Revenue: {{ definitions.total_revenue }}<br>\
Fulfillment rate: {{ definitions.fulfillment_rate_pct }}</p>
</td></tr>
</table>
</td></tr>
</table>
</body>
</html>
"""


def _format_amount(value) -> str:
    if value is None:
        return ""
    return value if isinstance(value, str) else format_money(value)


_environment = Environment(autoescape=True, undefined=StrictUndefined, keep_trailing_newline=True)
_environment.filters["amount"] = _format_amount
_template = _environment.from_string(TEMPLATE)


def build_subject(report: Report) -> str:
    count = len(report.anomalies)
    return (
        f"Weekly ops report {report.as_of.isoformat()}: "
        f"{format_money(report.kpis.current.total_revenue)} revenue "
        f"({format_change(report.kpis.wow_delta_pct['total_revenue'])}), "
        f"{count} {'anomaly' if count == 1 else 'anomalies'}"
    )


def render_digest(report: Report) -> str:
    audit = report.audit
    return _template.render(
        theme=theme,
        report=report,
        subject=build_subject(report),
        metrics=_metric_rows(report),
        anomalies=report.anomalies[:MAX_ANOMALIES],
        hidden_count=max(0, len(report.anomalies) - MAX_ANOMALIES),
        audit_rows=[
            ("Rows read", audit.raw_rows),
            ("Blank rows dropped", audit.blank_rows_dropped),
            ("Duplicates removed", audit.duplicates_removed),
            ("Invalid rows quarantined", audit.invalid_rows_quarantined),
            ("Clean orders", audit.clean_rows),
        ],
        labels=ANOMALY_LABELS,
        severity_colors=theme.SEVERITY_COLORS,
        definitions=METRIC_DEFINITIONS,
    )


def dispatch(report: Report, html: str, workbook_path: Path, settings: Settings) -> None:
    """Log the digest in mock mode, or email it in live mode and log it once accepted."""
    entry = {
        "logged_at": datetime.now(UTC).isoformat(timespec="seconds"),
        "mode": settings.mode,
        "status": "mock",
        "as_of": report.as_of.isoformat(),
        "subject": build_subject(report),
        "recipients": settings.recipients,
        "total_revenue": str(report.kpis.current.total_revenue),
        "anomaly_count": len(report.anomalies),
        "attachment": workbook_path.name,
    }
    refused: list[str] = []
    if settings.mode == "live":
        refused = _send(_build_message(report, html, workbook_path, settings), settings)
        entry["status"] = "sent"
        entry["recipients"] = [name for name in settings.recipients if name not in refused]
        entry["refused_recipients"] = refused

    with (settings.output_dir / SENT_LOG_FILE).open("a", encoding="utf-8") as log:
        log.write(json.dumps(entry) + "\n")
    if refused:
        raise ReportError(
            f"The digest was sent, but {settings.smtp_host} refused: {', '.join(refused)}."
        )


def _metric_rows(report: Report) -> list[dict]:
    flagged = any(item.anomaly_type == WOW_REVENUE_DROP for item in report.anomalies)
    return [
        {
            "label": label,
            "current": format_metric(metric, getattr(report.kpis.current, metric)),
            "previous": format_metric(metric, getattr(report.kpis.previous, metric)),
            "change": format_change(report.kpis.wow_delta_pct[metric]),
            "is_flagged": flagged and metric == "total_revenue",
        }
        for metric, label in METRIC_LABELS.items()
    ]


def _build_message(
    report: Report, html: str, workbook_path: Path, settings: Settings
) -> EmailMessage:
    message = EmailMessage()
    message["Subject"] = build_subject(report)
    message["From"] = settings.smtp_from
    message["To"] = ", ".join(settings.recipients)
    message["Date"] = formatdate()
    message["Message-ID"] = make_msgid(domain=parseaddr(settings.smtp_from)[1].partition("@")[2])

    lines = [report.headline, ""]
    lines += [f"{row['label']}: {row['current']} ({row['change']})" for row in _metric_rows(report)]
    lines += ["", "The attached workbook has the full anomaly list and all cleaned orders."]
    message.set_content("\n".join(lines))
    message.add_alternative(html, subtype="html")
    message.add_attachment(
        workbook_path.read_bytes(),
        maintype="application",
        subtype=XLSX_SUBTYPE,
        filename=workbook_path.name,
    )
    return message


def _send(message: EmailMessage, settings: Settings) -> list[str]:
    """Send over SMTP and return the recipients the server refused."""
    address = (settings.smtp_host, settings.smtp_port)
    try:
        if settings.smtp_security == "ssl":
            connection = smtplib.SMTP_SSL(
                *address, timeout=SMTP_TIMEOUT_SECONDS, context=ssl.create_default_context()
            )
        else:
            connection = smtplib.SMTP(*address, timeout=SMTP_TIMEOUT_SECONDS)
        with connection as smtp:
            if settings.smtp_security == "starttls":
                smtp.starttls(context=ssl.create_default_context())
            if settings.smtp_username:
                smtp.login(settings.smtp_username, settings.smtp_password.get_secret_value())
            return list(smtp.send_message(message))
    except smtplib.SMTPAuthenticationError:
        raise ReportError(
            f"{settings.smtp_host} rejected the login. Check SMTP_USERNAME and SMTP_PASSWORD. "
            "The digest was not sent."
        ) from None
    except smtplib.SMTPRecipientsRefused as error:
        raise ReportError(
            f"{settings.smtp_host} refused every recipient: {', '.join(error.recipients)}. "
            "Check SMTP_TO. The digest was not sent."
        ) from None
    except (smtplib.SMTPException, OSError) as error:
        raise ReportError(
            f"The digest was not sent through {settings.smtp_host}:{settings.smtp_port}: {error}"
        ) from error
