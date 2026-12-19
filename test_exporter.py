from datetime import datetime
from types import SimpleNamespace

import pandas as pd

from outlook_exporter.cli import build_parser
from outlook_exporter.exporter import (
    COLUMNS,
    build_restrict_filter,
    collect_emails,
    sanitize_text,
    to_naive_datetime,
    write_excel,
)


def fake_mail(**overrides):
    base = dict(
        Class=43,
        ReceivedTime=datetime(2024, 5, 2, 9, 30),
        SenderName="Alice",
        SenderEmailAddress="alice@example.com",
        SenderEmailType="SMTP",
        Subject="Hello",
        Body="Body text\x00 with junk",
        Attachments=SimpleNamespace(Count=2),
    )
    base.update(overrides)
    return SimpleNamespace(**base)


def test_restrict_filter_start_only():
    assert build_restrict_filter(datetime(2024, 4, 1)) == "[ReceivedTime] >= '04/01/2024 12:00 AM'"


def test_restrict_filter_with_end():
    f = build_restrict_filter(datetime(2024, 4, 1), datetime(2024, 5, 1))
    assert "AND [ReceivedTime] < '05/01/2024 12:00 AM'" in f


def test_sanitize_removes_illegal_chars_and_truncates():
    assert sanitize_text("a\x00b") == "ab"
    assert sanitize_text(None) == ""
    assert sanitize_text("x" * 50, limit=10).startswith("x" * 10)


def test_naive_datetime_strips_tz():
    aware = pd.Timestamp("2024-05-01 10:00", tz="UTC")
    assert to_naive_datetime(aware).tzinfo is None


def test_collect_skips_non_mail_and_bad_items():
    items = [fake_mail(), fake_mail(Class=26), SimpleNamespace(Class=43)]
    df = collect_emails(items)
    assert len(df) == 1
    assert list(df.columns) == COLUMNS
    assert df.loc[0, "Attachments"] == 2
    assert "\x00" not in df.loc[0, "Body"]


def test_no_body_option():
    df = collect_emails([fake_mail()], include_body=False)
    assert df.loc[0, "Body"] == ""


def test_write_excel_roundtrip(tmp_path):
    df = collect_emails([fake_mail()])
    out = write_excel(df, tmp_path / "nested" / "out.xlsx")
    assert out.exists()
    assert len(pd.read_excel(out)) == 1


def test_cli_defaults():
    args = build_parser().parse_args([])
    assert args.start_date == datetime(2024, 4, 1)
    assert args.folder == "inbox"
