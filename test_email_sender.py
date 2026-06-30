"""Checks for the email sender. Uses a fake SMTP - no real mail is sent."""

import os
import tempfile

from email_sender import (EmailConfig, build_message, load_config, make_subject,
                          send_message, _split_addrs)


class FakeSMTP:
    """Stand-in for smtplib.SMTP that records what would have been sent."""
    last = {}

    def __init__(self, host, port, timeout=0):
        FakeSMTP.last = {"host": host, "port": port, "timeout": timeout,
                         "login": None, "tls": False, "sent": None}

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False

    def starttls(self):
        FakeSMTP.last["tls"] = True

    def login(self, user, pw):
        FakeSMTP.last["login"] = (user, pw)

    def send_message(self, msg):
        FakeSMTP.last["sent"] = msg


def test_split_addrs():
    assert _split_addrs("a@x.com, b@x.com; c@x.com") == ["a@x.com", "b@x.com", "c@x.com"]
    assert _split_addrs("") == []


def test_load_config_reads_ini():
    cfg = load_config("config.ini")
    assert cfg.host == "agcmgw.agc.jp"
    assert cfg.port == 25
    assert cfg.sender == "noreply@agc.com"
    assert cfg.sender_name == "Macro Check"


def test_build_message_has_html_and_attachment():
    cfg = EmailConfig(sender="noreply@agc.com", sender_name="Macro Check")
    with tempfile.TemporaryDirectory() as td:
        att = os.path.join(td, "report.html")
        open(att, "w", encoding="utf-8").write("<html>hi</html>")
        msg = build_message(cfg, ["qc@agc.com"], "subject", "<b>body</b>", [att])
    assert msg["To"] == "qc@agc.com"
    assert msg["Subject"] == "subject"
    assert "Macro Check" in msg["From"]
    assert any(p.get_content_type() == "text/html" for p in msg.walk())
    assert any(p.get_filename() == "report.html" for p in msg.walk())


def test_send_without_password_does_not_login():
    cfg = EmailConfig(host="h", port=25, password="")
    msg = build_message(cfg, ["x@y.com"], "s", "<i>b</i>")
    send_message(cfg, msg, smtp_factory=FakeSMTP)
    assert FakeSMTP.last["login"] is None
    assert FakeSMTP.last["sent"] is msg
    assert FakeSMTP.last["host"] == "h"


def test_send_with_password_logs_in():
    cfg = EmailConfig(host="h", port=587, user="u@y.com", password="secret")
    msg = build_message(cfg, ["x@y.com"], "s", "<i>b</i>")
    send_message(cfg, msg, smtp_factory=FakeSMTP)
    assert FakeSMTP.last["login"] == ("u@y.com", "secret")


def test_save_config_round_trip():
    from email_sender import save_config
    cfg = EmailConfig(host="mail.x", port=2525, user="u", password="p",
                      sender="from@x", sender_name="Name",
                      default_to=["a@x.com", "b@x.com"], subject_prefix="[P]")
    with tempfile.TemporaryDirectory() as td:
        p = os.path.join(td, "config.ini")
        save_config(cfg, p)
        back = load_config(p)
    assert back.host == "mail.x"
    assert back.port == 2525
    assert back.default_to == ["a@x.com", "b@x.com"]
    assert back.subject_prefix == "[P]"
    assert back.password == "p"


def test_make_subject():
    from report_export import ReportData
    d = ReportData("2026-06-26 10:00:00", "tester", "src.xlsx",
                   10, 7, 2, 1, 0, [], [])
    cfg = EmailConfig(subject_prefix="[Macro Check]")
    assert make_subject(cfg, d) == "[Macro Check] DIFF 2 / ERROR 1 - src.xlsx - 2026-06-26 10:00:00"


if __name__ == "__main__":
    import sys
    funcs = [v for k, v in sorted(globals().items()) if k.startswith("test_")]
    failed = 0
    for fn in funcs:
        try:
            fn()
            print(f"PASS  {fn.__name__}")
        except AssertionError as e:
            failed += 1
            print(f"FAIL  {fn.__name__}: {e}")
    print(f"\n{len(funcs) - failed}/{len(funcs)} passed")
    sys.exit(1 if failed else 0)
