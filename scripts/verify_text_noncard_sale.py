#!/usr/bin/env python3
"""Verify one finalized text-only non-card sale by exact source keys.

Run with the ledger's Python environment (the interpreter that provides
openpyxl), after the store's finalize_batch.py has completed.
"""

from __future__ import annotations

import argparse
import json
import sqlite3
import subprocess
import sys
import zipfile
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import ledger_env


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser()
    p.add_argument("--base", required=True, help="Store ledger directory")
    p.add_argument("--platform", default="feishu")
    p.add_argument("--chat-id", required=True)
    p.add_argument("--message-id", required=True)
    p.add_argument("--record-id", required=True)
    p.add_argument("--transaction-id", required=True)
    p.add_argument("--raw", required=True)
    p.add_argument("--item", required=True)
    p.add_argument("--amount", required=True)
    p.add_argument("--payment", default="")
    p.add_argument("--status", default="已确认")
    p.add_argument("--customer", default="")
    p.add_argument("--event-time", default="")
    p.add_argument("--attachments-json", default="[]")
    p.add_argument("--private", default="")
    p.add_argument("--public", default="")
    p.add_argument("--inbox", default="")
    p.add_argument("--hub", default=str(ledger_env.hub_workbook()))
    p.add_argument("--privacy-scan", default="")
    p.add_argument("--allow-card-flow", action="store_true")
    p.add_argument("--allow-hub-pending", action="store_true")
    return p.parse_args()


def is_blank(value: object) -> bool:
    return value is None or str(value).strip() == ""


def number(value: object) -> Decimal:
    try:
        return Decimal(str(value))
    except (InvalidOperation, ValueError) as exc:
        raise AssertionError(f"not numeric: {value!r}") from exc


def rows_by_header(book, sheet: str) -> list[dict[str, object]]:
    ws = book[sheet]
    it = ws.iter_rows(values_only=True)
    headers = next(it)
    return [dict(zip(headers, row)) for row in it]


def exact(rows: list[dict[str, object]], field: str, value: str) -> dict[str, object]:
    found = [row for row in rows if str(row.get(field) or "") == value]
    if len(found) != 1:
        raise AssertionError(f"expected one {field}={value}, found {len(found)}")
    return found[0]


def parse_array(text: object) -> list[dict]:
    if is_blank(text):
        return []
    data = json.loads(str(text))
    if not isinstance(data, list):
        raise AssertionError("attachment metadata is not an array")
    return data


def contains_key(book, sheet: str, *keys: str) -> bool:
    if sheet not in book.sheetnames:
        return False
    for row in book[sheet].iter_rows(values_only=True):
        values = {str(value) for value in row if value is not None}
        if any(key in values for key in keys):
            return True
    return False


def main() -> int:
    args = parse_args()
    base = Path(args.base)
    store = base.name
    private_path = Path(args.private) if args.private else base / f"{store}.xlsx"
    public_path = Path(args.public) if args.public else base / f"{store}_群公开记录.xlsx"
    inbox_path = Path(args.inbox) if args.inbox else base / "bookkeeping_inbox.sqlite3"
    source_key = f"{args.platform}|{args.chat_id}|{args.message_id}"
    expected_attachments = parse_array(args.attachments_json)

    private = load_workbook(private_path, read_only=True, data_only=True)
    tx = exact(rows_by_header(private, "账目明细"), "流水号", args.transaction_id)
    chat = exact(rows_by_header(private, "群聊记录"), "记录号", args.record_id)
    index = exact(rows_by_header(private, "消息索引"), "来源键", source_key)

    assert str(tx.get("收支类型") or "") == "收入"
    assert str(tx.get("项目") or "") == args.item
    assert number(tx.get("金额")) == number(args.amount)
    assert str(tx.get("支付方式") or "") == args.payment
    assert str(tx.get("状态") or "") == args.status
    assert str(tx.get("客户") or "") == args.customer
    assert is_blank(tx.get("卡片ID")), "non-card sale unexpectedly has a card ID"
    assert str(tx.get("来源记录号") or "") == args.record_id

    expected_raw = args.raw + "\n原始图片：无（本条未关联原始图片）"
    assert str(chat.get("原始内容") or "") == expected_raw
    assert str(chat.get("关联流水号") or "") == args.transaction_id

    assert str(index.get("消息ID") or "") == args.message_id
    assert str(index.get("记录号") or "") == args.record_id
    assert str(index.get("流水号") or "") == args.transaction_id
    assert str(index.get("状态") or "") == "POSTED"
    assert parse_array(index.get("附件元数据")) == expected_attachments

    if not args.allow_card_flow:
        assert not contains_key(private, "卡片流转", args.record_id, args.transaction_id), (
            "non-card sale unexpectedly has a card-flow relation"
        )
        assert not contains_key(private, "断号异常", args.record_id, args.transaction_id), (
            "non-card sale unexpectedly has a continuity exception"
        )
    private.close()

    con = sqlite3.connect(f"file:{inbox_path}?mode=ro", uri=True)
    con.row_factory = sqlite3.Row
    inbox_rows = [
        dict(row)
        for row in con.execute(
            "SELECT * FROM inbound_messages WHERE source_key=?", (source_key,)
        )
    ]
    con.close()
    assert len(inbox_rows) == 1, f"expected one Inbox row, found {len(inbox_rows)}"
    inbox = inbox_rows[0]
    assert inbox.get("state") == "POSTED"
    assert inbox.get("record_id") == args.record_id
    assert inbox.get("transaction_id") == args.transaction_id
    assert inbox.get("text") == args.raw
    assert parse_array(inbox.get("attachments_json")) == expected_attachments
    if args.event_time:
        assert str(inbox.get("event_time") or "") == args.event_time

    public = load_workbook(public_path, read_only=True, data_only=True)
    public_tx = exact(rows_by_header(public, "账目明细"), "流水号", args.transaction_id)
    public_chat = exact(rows_by_header(public, "群聊记录"), "记录号", args.record_id)
    assert str(public_tx.get("项目") or "") == args.item
    assert str(public_tx.get("支付方式") or "") == args.payment
    assert is_blank(public_tx.get("金额")), "public amount column is not redacted"
    assert str(public_chat.get("关联流水号") or "") == args.transaction_id
    for row in (public_tx, public_chat):
        if "飞书用户ID" in row:
            assert is_blank(row.get("飞书用户ID")), "public platform ID is not redacted"
    public.close()

    with zipfile.ZipFile(public_path) as archive:
        assert archive.testzip() is None, "public workbook ZIP is corrupt"

    if not args.allow_hub_pending and args.status.startswith("已确认"):
        hub = load_workbook(Path(args.hub), read_only=True, data_only=True)
        assert not contains_key(hub, "待确认队列", args.transaction_id), (
            "confirmed sale unexpectedly remains in the hub pending queue"
        )
        hub.close()

    scan_script = (
        Path(args.privacy_scan)
        if args.privacy_scan
        else Path(__file__).with_name("scan_public_privacy.py")
    )
    scan = subprocess.run(
        [sys.executable, str(scan_script), str(public_path)],
        capture_output=True,
        text=True,
        timeout=120,
    )
    assert scan.returncode == 0, scan.stderr or scan.stdout
    scan_result = json.loads(scan.stdout)

    print(
        json.dumps(
            {
                "verified": True,
                "source_key": source_key,
                "record_id": args.record_id,
                "transaction_id": args.transaction_id,
                "item": args.item,
                "amount": str(number(args.amount)),
                "payment": args.payment,
                "status": args.status,
                "privacy_scan": scan_result,
                "public_workbook": str(public_path),
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
