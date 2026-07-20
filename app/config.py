from __future__ import annotations

from functools import lru_cache
from pathlib import Path

from pydantic import Field, SecretStr
from pydantic_settings import BaseSettings, SettingsConfigDict


PROJECT_ROOT = Path(__file__).resolve().parents[1]


class Settings(BaseSettings):
    gemini_api_key: SecretStr | None = None
    gemini_model: str = ""
    excel_file_path: Path = Path("./data/Gun_Sonu_Raporu_Calisma.xlsx")
    backup_dir: Path = Path("./backups")
    excel_lock_timeout: float = Field(default=10.0, ge=0.1, le=60.0)
    mail_sender: str = ""
    mail_allowed_recipients: str = ""
    mail_smtp_host: str = "smtp.gmail.com"
    mail_smtp_port: int = Field(default=587, ge=1, le=65535)
    mail_smtp_username: str = ""
    mail_smtp_app_password: SecretStr | None = None
    mail_smtp_timeout: float = Field(default=20.0, ge=3.0, le=60.0)

    model_config = SettingsConfigDict(
        env_file=PROJECT_ROOT / ".env",
        env_file_encoding="utf-8",
        case_sensitive=False,
        extra="ignore",
    )

    def resolve_project_path(self, path: Path) -> Path:
        return path if path.is_absolute() else (PROJECT_ROOT / path).resolve()

    @property
    def resolved_excel_path(self) -> Path:
        return self.resolve_project_path(self.excel_file_path)

    @property
    def resolved_backup_dir(self) -> Path:
        return self.resolve_project_path(self.backup_dir)

    @property
    def mail_recipient_list(self) -> list[str]:
        recipients: list[str] = []
        for value in self.mail_allowed_recipients.split(","):
            address = value.strip().lower()
            if address and address not in recipients:
                recipients.append(address)
        return recipients

    @property
    def resolved_mail_username(self) -> str:
        return self.mail_smtp_username.strip() or self.mail_sender.strip()

    @property
    def mail_is_configured(self) -> bool:
        app_password = (
            "".join(self.mail_smtp_app_password.get_secret_value().split())
            if self.mail_smtp_app_password
            else ""
        )
        return bool(
            self.mail_sender.strip()
            and self.mail_recipient_list
            and self.resolved_mail_username
            and len(app_password) == 16
            and app_password.isascii()
        )


@lru_cache
def get_settings() -> Settings:
    return Settings()
