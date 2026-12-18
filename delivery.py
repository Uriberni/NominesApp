"""One TLS-only SMTP implementation. No retries after uncertain delivery."""

from contextlib import contextmanager
from email.message import EmailMessage
from email.utils import formataddr
import json
import os
from pathlib import Path
import smtplib
import ssl

from identity import address, ReviewError


def config():
    root = os.environ.get("APPDATA")
    if not root:
        raise ReviewError("Cal configurar APPDATA.")
    path = Path(root) / "NominesApp" / "smtp_config.json"
    return json.loads(path.read_text(encoding="utf-8-sig"))


@contextmanager
def connection(cfg):
    port = int(cfg.get("smtp_port", 587))
    host = cfg["smtp_host"].strip()
    if not host or not cfg["smtp_user"] or not cfg["smtp_pass"]:
        raise ReviewError("Configuració SMTP incompleta.")
    context = ssl.create_default_context()
    if port == 465:
        server = smtplib.SMTP_SSL(host, port, context=context, timeout=30)
    elif port in (25, 587) and cfg.get("use_starttls", True) is True:
        server = smtplib.SMTP(host, port, timeout=30)
    else:
        raise ReviewError("Cal TLS al port 465 o STARTTLS al 587 o 25.")
    with server:
        if port != 465:
            server.ehlo()
            server.starttls(context=context)
            server.ehlo()
        server.login(cfg["smtp_user"], cfg["smtp_pass"])
        yield server


def message(cfg, email, subject, body, data, month):
    msg = EmailMessage()
    msg["From"] = formataddr((cfg.get("from_name", "Nòmines"), address(cfg["from_email"])))
    msg["To"] = address(email)
    msg["Subject"] = subject
    msg.set_content(body)
    msg.add_attachment(data, maintype="application", subtype="pdf",
                       filename=f"Nomina-{month:02d}.pdf")
    return msg
