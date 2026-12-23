"""Runtime settings, read from environment variables or a local .env file."""

from pathlib import Path
from typing import Literal, Self

from pydantic import Field, SecretStr, model_validator
from pydantic_settings import BaseSettings, SettingsConfigDict

CURRENT_WEEK_FILE = "orders_current_week.csv"
PREVIOUS_WEEK_FILE = "orders_prev_week.csv"
CATEGORY_FILE = "categories_lookup.csv"

WORKBOOK_FILE = "weekly_ops_dashboard.xlsx"
DIGEST_FILE = "weekly_digest.html"
SENT_LOG_FILE = "sent_log.jsonl"


class ReportError(Exception):
    """A problem the operator can fix. The message says how."""


class Settings(BaseSettings):
    model_config = SettingsConfigDict(
        env_file=".env",
        env_ignore_empty=True,
        extra="ignore",
        hide_input_in_errors=True,
    )

    mode: Literal["mock", "live"] = "mock"
    input_dir: Path = Path("samples")
    output_dir: Path = Path("output")

    stalled_days_threshold: int = Field(default=5, ge=0)
    revenue_drop_threshold_pct: float = Field(default=10, ge=0, le=100)

    smtp_host: str = ""
    smtp_port: int = Field(default=587, ge=1, le=65535)
    smtp_security: Literal["starttls", "ssl", "none"] = "starttls"
    smtp_username: str = ""
    smtp_password: SecretStr = SecretStr("")
    smtp_from: str = ""
    smtp_to: str = ""

    @property
    def recipients(self) -> list[str]:
        return [address.strip() for address in self.smtp_to.split(",") if address.strip()]

    @model_validator(mode="after")
    def _check_smtp(self) -> Self:
        if self.mode != "live":
            return self
        required = {
            "SMTP_HOST": self.smtp_host,
            "SMTP_FROM": self.smtp_from,
            "SMTP_TO": self.recipients,
        }
        missing = [name for name, value in required.items() if not value]
        if missing:
            raise ValueError(f"MODE=live needs {', '.join(missing)}. Set them in .env.")
        if bool(self.smtp_username) != bool(self.smtp_password.get_secret_value()):
            raise ValueError("Set both SMTP_USERNAME and SMTP_PASSWORD, or neither.")
        if self.smtp_security == "none" and self.smtp_username:
            raise ValueError(
                "SMTP_SECURITY=none would send the password unencrypted. Use starttls or ssl."
            )
        return self
