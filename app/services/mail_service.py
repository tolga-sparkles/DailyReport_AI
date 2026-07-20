from __future__ import annotations

from email.message import EmailMessage
from pathlib import Path
import smtplib
import ssl

from app.config import Settings


class MailServiceError(Exception):
    """Kullanıcıya güvenli mesajla aktarılabilen mail hatalarının üst sınıfı."""


class MailConfigurationError(MailServiceError):
    pass


class MailDeliveryError(MailServiceError):
    pass


class MailService:
    def __init__(self, settings: Settings) -> None:
        self.settings = settings

    def _credentials(self) -> tuple[str, str]:
        password = (
            "".join(self.settings.mail_smtp_app_password.get_secret_value().split())
            if self.settings.mail_smtp_app_password
            else ""
        )
        username = self.settings.resolved_mail_username
        if not self.settings.mail_is_configured or not password:
            raise MailConfigurationError(
                "Mail gönderimi için 16 karakterlik Gmail uygulama şifresi yapılandırılmamış."
            )
        return username, password

    def send_excel(
        self,
        recipient: str,
        subject: str,
        body: str,
        attachment_path: Path,
        attachment_filename: str,
    ) -> None:
        username, password = self._credentials()
        message = EmailMessage()
        message["From"] = self.settings.mail_sender.strip()
        message["To"] = recipient
        message["Subject"] = subject
        message.set_content(body)
        try:
            attachment = attachment_path.read_bytes()
            message.add_attachment(
                attachment,
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=attachment_filename,
            )
            context = ssl.create_default_context()
            with smtplib.SMTP(
                self.settings.mail_smtp_host,
                self.settings.mail_smtp_port,
                timeout=self.settings.mail_smtp_timeout,
            ) as smtp:
                smtp.ehlo()
                smtp.starttls(context=context)
                smtp.ehlo()
                smtp.login(username, password)
                smtp.send_message(message)
        except (OSError, smtplib.SMTPException, ValueError) as exc:
            raise MailDeliveryError(
                "Mail şu anda gönderilemedi. Gmail ayarlarını kontrol edip yeniden deneyin."
            ) from exc
