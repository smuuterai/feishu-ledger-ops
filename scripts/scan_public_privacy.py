#!/usr/bin/env python3
"""Canonical release-gate privacy scan for the public ledgers.

Run before attaching any public workbook or 公开账快照 to a business group.
Scans per cell; reports locations/kinds only, never matched values.
Exits with AssertionError if any release-gate pattern is found.

Usage: scan_public_privacy.py [file ...]   (defaults to both stores' public files)
"""
import json
import os
import re
import sys
import zipfile
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import ledger_env

ledger_env.ensure_shared_scripts_on_path()

try:
    from public_pickup_sheet import collect_public_pickup_rows, collect_public_pickup_registration_rows
except ImportError:
    collect_public_pickup_rows = None
    collect_public_pickup_registration_rows = None

stores = {
    'BJ': ledger_env.public_workbook('北京路店'),
    'ZH': ledger_env.public_workbook('中环店'),
}
if len(sys.argv) > 1:
    stores = {f'S{i}': Path(a) for i, a in enumerate(sys.argv[1:])}

patterns = {
    'path_or_file': re.compile(r'/opt/data|/Users/|/Volumes/|/home/|\.(?:jpe?g|png|webp)', re.I),
    'platform_id': re.compile(r'(?<![A-Za-z0-9_])(?:om|oc|ou|on)_[A-Za-z0-9]+|img_v3_', re.I),
    'pickup_code': re.compile(r'(?<!\d)(?:\d{8}|\d{16})(?!\d)'),
    'password_prose': re.compile(r'(?:提货密码|密码)[^\d\n；;，,。]{0,16}\d{4,}'),
    'bare_payment_amount': re.compile(
        r'(?:现金|微信(?:支付)?|支付宝|转账|对公(?:收款)?|刷卡)'
        r'[ \t]*[:：]?[ \t]*[¥￥]?[ \t]*\d+(?:\.\d+)?'
    ),
}


def _find_manifest() -> Path:
    return ledger_env.manifest_path()


def _load_allowed_pickup_ids(manifest_path: Path) -> dict[str, set[str]]:
    allowed: dict[str, set[str]] = {'北京路提货记录': set(), '中环提货记录': set()}
    if manifest_path.exists():
        if collect_public_pickup_registration_rows and collect_public_pickup_rows:
            allowed['北京路提货记录'] = {
                str(row['卡片ID']) for row in collect_public_pickup_registration_rows('北京路店', manifest_path)
            }
            allowed['中环提货记录'] = {
                str(row['卡片ID']) for row in collect_public_pickup_rows('中环店', manifest_path)
            }
            return allowed
        try:
            raw = json.loads(manifest_path.read_text(encoding='utf-8'))
            rows = raw.get('rows', raw) if isinstance(raw, dict) else raw
            if isinstance(rows, list):
                for row in rows:
                    if not isinstance(row, dict):
                        continue
                    if row.get('active') is False or str(row.get('状态') or '') in ('已作废', '已删除'):
                        continue
                    store_val = str(row.get('门店') or row.get('store') or '')
                    card_id = str(row.get('卡片ID') or row.get('identifier_value') or row.get('card_id') or '').strip()
                    if not card_id:
                        continue
                    if '北京路' in store_val:
                        allowed['北京路提货记录'].add(card_id)
                    elif '中环' in store_val:
                        allowed['中环提货记录'].add(card_id)
                if allowed['北京路提货记录'] or allowed['中环提货记录']:
                    return allowed
        except Exception:
            pass

    hub_path = ledger_env.hub_workbook()
    if hub_path.exists():
        try:
            hub_wb = load_workbook(hub_path, read_only=True, data_only=True)
            for sheet_name in ('北京路提货记录', '中环提货记录'):
                if sheet_name not in hub_wb.sheetnames:
                    continue
                ws_hub = hub_wb[sheet_name]
                rows_iter = ws_hub.iter_rows(values_only=True)
                headers = next(rows_iter, None)
                if not headers or len(headers) < 4 or str(headers[3] or '').strip() != '卡片ID':
                    continue
                for row in rows_iter:
                    if len(row) >= 4 and row[3] is not None:
                        val = str(row[3]).strip()
                        if val:
                            allowed[sheet_name].add(val)
            hub_wb.close()
        except Exception:
            pass
    return allowed


manifest = _find_manifest()
allowed_pickup_ids = _load_allowed_pickup_ids(manifest)


def allowed_pickup_identifier(sheet_name, cell, kind):
    """Permit verified legacy 8-digit IDs only in the pickup ID column."""
    return (
        kind == 'pickup_code'
        and sheet_name in allowed_pickup_ids
        and cell.column == 4
        and str(cell.value) in allowed_pickup_ids[sheet_name]
    )

summary = {}
for name, path in stores.items():
    wb = load_workbook(path, read_only=False, data_only=False)
    hits = []
    for ws in wb:
        for row in ws:
            for cell in row:
                for value, is_comment in ((cell.value, False), (cell.comment.text if cell.comment else None, True), (cell.hyperlink.target if cell.hyperlink else None, True)):
                    if cell.data_type == 'f' or cell.hyperlink or (is_comment and isinstance(value,str) and 'https://' in value):
                        hits.append((ws.title,cell.coordinate,'formula_or_link'))
                    if not isinstance(value, str):
                        continue
                    for kind, pattern in patterns.items():
                        if pattern.search(value) and (is_comment or not allowed_pickup_identifier(ws.title, cell, kind)):
                            hits.append((ws.title, cell.coordinate, kind))
    with zipfile.ZipFile(path) as z:
        assert z.testzip() is None
    wb.close()
    summary[name] = {'hits': hits, 'count': len(hits)}
    assert not hits, (name, hits[:10])
print(json.dumps(summary, ensure_ascii=False))
