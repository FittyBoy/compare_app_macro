"""Send the comparison report by e-mail over SMTP.

Kept UI-free and with an injectable SMTP factory so it can be unit tested
without touching a real mail server.

Config comes from config.ini ([smtp] and [email] sections).
Auth is used only when a password is provided (internal relays on port 25
usually need none).
"""

from __future__ import annotations

import configparser
import os
import smtplib
from dataclasses import dataclass, field
from email.message import EmailMessage
from email.utils import formataddr
from typing import Callable, List, Optional


@dataclass
class EmailConfig:
    host: str = "localhost"
    port: int = 25
    user: str = ""
    password: str = ""
    sender: str = "noreply@localhost"
    sender_name: str = ""
    timeout: int = 20
    default_to: List[str] = field(default_factory=list)
    subject_prefix: str = "[Macro Check]"


def _split_addrs(raw: str) -> List[str]:
    if not raw:
        return []
    parts = raw.replace(";", ",").split(",")
    return [p.strip() for p in parts if p.strip()]


def load_config(path: str = "config.ini") -> EmailConfig:
    cfg = EmailConfig()
    if not os.path.exists(path):
        return cfg
    cp = configparser.ConfigParser()
    cp.read(path, encoding="utf-8")
    if cp.has_section("smtp"):
        s = cp["smtp"]
        cfg.host = s.get("host", cfg.host)
        cfg.port = s.getint("port", cfg.port)
        cfg.user = s.get("user", cfg.user)
        cfg.password = s.get("password", cfg.password)
        cfg.sender = s.get("from", cfg.sender)
        cfg.sender_name = s.get("from_name", cfg.sender_name)
        cfg.timeout = s.getint("timeout", cfg.timeout)
    if cp.has_section("email"):
        e = cp["email"]
        cfg.default_to = _split_addrs(e.get("to", ""))
        cfg.subject_prefix = e.get("subject_prefix", cfg.subject_prefix)
    return cfg


def save_config(cfg: EmailConfig, path: str = "config.ini") -> None:
    """Write the config back, keeping the readable comment layout."""
    to = ", ".join(cfg.default_to)
    content = f"""; Settings for AGC Microglass - Macro VBA Compare
; Edit values here, or use the Settings button in the app.

[smtp]
host = {cfg.host}
port = {cfg.port}
; leave user/password blank for an internal relay that needs no login
user = {cfg.user}
password = {cfg.password}
from = {cfg.sender}
from_name = {cfg.sender_name}
; connection timeout in seconds
timeout = {cfg.timeout}

[email]
; default recipients (comma or semicolon separated)
to = {to}
subject_prefix = {cfg.subject_prefix}
"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(content)


def build_message(cfg: EmailConfig, to: List[str], subject: str,
                  html_body: str, attachments: Optional[List[str]] = None) -> EmailMessage:
    msg = EmailMessage()
    msg["From"] = formataddr((cfg.sender_name or None, cfg.sender))
    msg["To"] = ", ".join(to)
    msg["Subject"] = subject
    # plain-text fallback then the HTML alternative
    msg.set_content("This report is best viewed in an HTML-capable mail client.")
    msg.add_alternative(html_body, subtype="html")

    for ap in attachments or []:
        if not os.path.exists(ap):
            continue
        with open(ap, "rb") as f:
            data = f.read()
        name = os.path.basename(ap)
        if name.lower().endswith((".html", ".htm")):
            maintype, subtype = "text", "html"
        elif name.lower().endswith(".xlsx"):
            maintype, subtype = ("application",
                                 "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        else:
            maintype, subtype = "application", "octet-stream"
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=name)
    return msg


def send_message(cfg: EmailConfig, msg: EmailMessage,
                 smtp_factory: Optional[Callable] = None) -> None:
    """Open an SMTP connection and send. `smtp_factory` lets tests inject a fake."""
    factory = smtp_factory or smtplib.SMTP
    with factory(cfg.host, cfg.port, timeout=cfg.timeout) as server:
        if cfg.password:                      # only authenticate when a password is set
            try:
                server.starttls()
            except Exception:                 # relay without TLS -> continue plain
                pass
            server.login(cfg.user, cfg.password)
        server.send_message(msg)


def make_subject(cfg: EmailConfig, data) -> str:
    """data is a report_export.ReportData."""
    return (f"{cfg.subject_prefix} DIFF {data.n_diff} / ERROR {data.n_error} "
            f"- {data.source} - {data.generated}")
