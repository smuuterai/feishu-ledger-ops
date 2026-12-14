#!/usr/bin/env python3
"""Verify an evidence-only ledger append for one native Feishu message.

Purpose: the recurring image-only (or bare-text) intake produces a record that must
close the message chain while creating NO business rows. Hand-written asserts for
this get re-typed every message; run this instead.

Checks, for one exact `platform + chat_id + message_id`:
  1. Inbox row exists and is `POSTED`, with the expected record id and (empty or
     expected) transaction id.
  2. `群聊记录` has exactly one row for that record id; its `关联流水号` matches the
     expectation and, when `--archive` is given, its attachment field equals the
     archived original path.
  3. `消息索引` has exactly one row for that message id with the matching 流水号.
  4. No new business rows: `账目明细` by 来源记录号, `卡片流转` by 母记录号,
     `客户兑换货`/`取货明细` by 来源记录号, `断号异常` by 来源记录号.
  5. The private workbook and the public copy pass a ZIP/openability check.

Prints a masked JSON summary only (no card IDs, codes, passwords or amounts) and
exits nonzero on any failure, so a non-zero exit forbids the completion reply.
"""
from __future__ import annotations

import argparse
import json
import sqlite3
import sys
import zipfile
from pathlib import Path

from openpyxl import load_workbook

ATTACHMENT_COLUMNS = ("图片/附件", "图片附件", "附件", "原图")
BUSINESS_ABSENCE = (
    ("账目明细", "来源记录号"),
    ("卡片流转", "母记录号"),
    ("客户兑换货", "来源记录号"),
    ("取货明细", "来源记录号"),
    ("断号异常", "来源记录号"),
)


def sheet_rows(ws) -> list[dict]:
    headers = [str(c.value or "") for c in ws[1]]
    out = []
    for values in ws.iter_rows(min_row=2, values_only=True):
        out.append({headers[i]: values[i] for i in range(min(len(headers), len(values)))})
    return out


def fail(errors: list[str], message: str) -> None:
    errors.append(message)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--inbox", required=True)
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--public", default="")
    ap.add_argument("--platform", default="feishu")
    ap.add_argument("--chat-id", required=True)
    ap.add_argument("--message-id", required=True)
    ap.add_argument("--record-id", required=True)
    ap.add_argument("--transaction-id", default="")
    ap.add_argument("--archive", default="")
    ap.add_argument("--expect-state", default="POSTED")
    ap.add_argument("--require-event-time", default="")
    args = ap.parse_args()

    errors: list[str] = []
    expected_tx = args.transaction_id.strip()

    # 1. Inbox source key.
    with sqlite3.connect(args.inbox) as conn:
        row = conn.execute(
            "SELECT state, record_id, transaction_id, event_time FROM inbound_messages "
            "WHERE platform=? AND chat_id=? AND message_id=?",
            (args.platform, args.chat_id, args.message_id),
        ).fetchone()
    if row is None:
        fail(errors, "inbox_row_missing")
        inbox_state = None
    else:
        inbox_state, inbox_record, inbox_tx, inbox_time = row
        if inbox_state != args.expect_state:
            fail(errors, f"inbox_state={inbox_state}")
        if str(inbox_record or "") != args.record_id:
            fail(errors, "inbox_record_mismatch")
        if str(inbox_tx or "") != expected_tx:
            fail(errors, "inbox_transaction_mismatch")
        if args.require_event_time and str(inbox_time or "") != args.require_event_time:
            fail(errors, "inbox_event_time_mismatch")

    wb = load_workbook(args.workbook, read_only=True, data_only=True)
    summary: dict = {"inbox_state": inbox_state}

    # 2. Chat record.
    if "群聊记录" not in wb.sheetnames:
        fail(errors, "sheet_missing:群聊记录")
    else:
        hits = [r for r in sheet_rows(wb["群聊记录"]) if str(r.get("记录号") or "") == args.record_id]
        if len(hits) != 1:
            fail(errors, f"chat_rows={len(hits)}")
        else:
            chat = hits[0]
            if str(chat.get("关联流水号") or "") != expected_tx:
                fail(errors, "chat_transaction_link_mismatch")
            if args.archive:
                col = next((c for c in ATTACHMENT_COLUMNS if c in chat), None)
                if col is None:
                    fail(errors, "chat_attachment_column_missing")
                elif str(chat.get(col) or "") != args.archive:
                    fail(errors, "chat_attachment_mismatch")
            summary["chat_minute"] = str(chat.get("北京时间") or "")

    # 3. Message index.
    if "消息索引" not in wb.sheetnames:
        fail(errors, "sheet_missing:消息索引")
    else:
        hits = [r for r in sheet_rows(wb["消息索引"]) if str(r.get("消息ID") or "") == args.message_id]
        if len(hits) != 1:
            fail(errors, f"index_rows={len(hits)}")
        else:
            if str(hits[0].get("流水号") or "") != expected_tx:
                fail(errors, "index_transaction_link_mismatch")
            summary["index_record"] = str(hits[0].get("记录号") or "")

    # 4. No business rows may reference this record.
    leaked = {}
    for sheet, key in BUSINESS_ABSENCE:
        if sheet not in wb.sheetnames:
            continue
        count = 0
        for r in sheet_rows(wb[sheet]):
            if args.record_id in str(r.get(key) or ""):
                count += 1
        if count:
            leaked[sheet] = count
            fail(errors, f"business_rows:{sheet}={count}")
    summary["business_rows"] = leaked
    wb.close()

    # 5. Workbook integrity.
    for path in [args.workbook] + ([args.public] if args.public else []):
        try:
            with zipfile.ZipFile(path) as zf:
                if zf.testzip() is not None:
                    fail(errors, f"zip_bad:{Path(path).name}")
        except Exception as exc:  # noqa: BLE001 - report, never raise a traceback
            fail(errors, f"zip_unreadable:{Path(path).name}:{type(exc).__name__}")

    summary.update(
        {
            "ok": not errors,
            "record": args.record_id,
            "transaction": expected_tx,
            "errors": errors,
        }
    )
    print(json.dumps(summary, ensure_ascii=False))
    return 0 if not errors else 1


if __name__ == "__main__":
    sys.exit(main())
