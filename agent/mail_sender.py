import smtplib
import time
from datetime import datetime, timezone
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText


def _send_once(to_email: str, subject: str, body: str, smtp_cfg: dict):
    msg = MIMEMultipart()
    msg["From"] = smtp_cfg["user"]
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain", "utf-8"))

    with smtplib.SMTP(smtp_cfg["host"], int(smtp_cfg["port"])) as server:
        server.ehlo()
        server.starttls()
        server.login(smtp_cfg["user"], smtp_cfg["password"])
        server.send_message(msg)


def send_email(
    to_email: str,
    subject: str,
    body: str,
    smtp_cfg: dict,
    max_retries: int = 1,
) -> tuple[bool, str | None]:
    for attempt in range(max_retries + 1):
        try:
            _send_once(to_email, subject, body, smtp_cfg)
            return True, None
        except Exception as exc:
            if attempt < max_retries:
                time.sleep(3)
            else:
                return False, str(exc)
    return False, "Unknown error"


def build_result_record(
    manager: str,
    email: str,
    success: bool,
    error: str | None,
) -> dict:
    return {
        "담당자명": manager,
        "이메일": email,
        "발송상태": "성공" if success else "실패",
        "실패사유": error or "",
        "발송시각": datetime.now(timezone.utc).isoformat(),
    }
