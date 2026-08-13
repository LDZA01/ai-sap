from __future__ import annotations

import smtplib
from email.message import EmailMessage
from pathlib import Path

from app.models import EmailConfig


def send_result_email(config: EmailConfig, attachment_path: Path) -> bool:
    if not config.sender_email or not config.sender_password or not config.recipients:
        return False

    message = EmailMessage()
    message["From"] = config.sender_email
    message["To"] = ", ".join(config.recipients)
    message["Subject"] = config.subject
    message.set_content(config.body)

    data = attachment_path.read_bytes()
    message.add_attachment(
        data,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=attachment_path.name,
    )

    with smtplib.SMTP(config.smtp_host, config.smtp_port, timeout=60) as smtp:
        smtp.starttls()
        smtp.login(config.sender_email, config.sender_password)
        smtp.send_message(message)
    return True
