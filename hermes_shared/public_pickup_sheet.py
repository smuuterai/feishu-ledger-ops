#!/opt/data/.venvs/xlsx/bin/python
# -*- coding: utf-8 -*-
"""Build privacy-safe, store-scoped pickup sheets for public ledgers."""
from __future__ import annotations

import hashlib
import json
import math
import re
from collections import Counter
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

MANIFEST = Path('/opt/data/我的文档/记账/提货卡逐卡图片/提货卡逐卡清单.json')
PUBLIC_PICKUP_HEADERS = ['门店', '提货时间', '卡面值', '卡片ID']
ALLOWED_STORES = {'北京路店', '中环店'}
PUBLIC_PICKUP_PAYMENT_METHODS = {
    '无现金流（客户提货）',
    '无现金流（客户部分提货）',
    '无现金流（取货，关联待确认）',
    '无现金流（提货核销）',
    '无现金流（取货）',
    '无现金流（提货/兑换）',
    '无现金流（提货）',
    '不适用（卡兑货）',
}
TZ = ZoneInfo('Asia/Shanghai')
HEADER_FILL = PatternFill('solid', fgColor='1F4E78')
HEADER_FONT = Font(color='FFFFFF', bold=True)
PENDING_FILL = PatternFill('solid', fgColor='FFEB9C')


def _identifier(value) -> str:
    text = str(value or '').strip()
    if not text:
        return ''
    if len(text) > 64 or any(ord(char) < 32 for char in text):
        raise RuntimeError('提货卡/券编号格式错误')
    if text[0] in '=+@':
        raise RuntimeError('提货卡/券编号不能是Excel公式')
    return text


def _source_time(value) -> str:
    text = str(value or '').strip()
    if not text:
        raise RuntimeError('提货时间缺失')
    try:
        parsed = datetime.fromisoformat(text.replace('Z', '+00:00'))
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=TZ)
        return parsed.astimezone(TZ).strftime('%Y-%m-%d %H:%M')
    except ValueError:
        for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M'):
            try:
                return datetime.strptime(text, fmt).strftime('%Y-%m-%d %H:%M')
            except ValueError:
                continue
    raise RuntimeError(f'提货时间格式错误: {text}')


LEDGER_ROOT = Path('/opt/data/我的文档/记账')


def _resolve_data_path(value) -> Path | None:
    text = str(value or '').strip()
    if not text or text.startswith('待'):
        return None
    norm = text.replace('\\', '/')
    if norm.startswith('/opt/data/我的文档/记账/'):
        return LEDGER_ROOT / norm[len('/opt/data/我的文档/记账/'):]
    if norm.startswith('我的文档/记账/'):
        return LEDGER_ROOT / norm[len('我的文档/记账/'):]
    if '/记账/' in norm:
        parts = norm.split('/记账/')
        first_mapped = None
        for idx in range(1, len(parts)):
            suffix = '/记账/'.join(parts[idx:]).lstrip('/')
            if not suffix:
                continue
            cand = LEDGER_ROOT / suffix
            if first_mapped is None:
                first_mapped = cand
            if cand.exists():
                return cand
        if first_mapped is not None:
            return first_mapped
    return Path(text)


def _validate_optional_file(value, label: str) -> None:
    text = str(value or '').strip()
    if not text or text.startswith('待'):
        return
    if label == '提货单卡图片' and '/opt/data/releases/' in text:
        return
    resolved = _resolve_data_path(text)
    if resolved is not None and not resolved.is_file():
        raise FileNotFoundError(f'{label}不存在: {resolved}')


def _load_manifest(path: Path) -> list[dict]:
    if not path.is_file():
        raise FileNotFoundError(f'提货卡逐卡清单不存在: {path}')
    raw_bytes = path.read_bytes()
    meta_path = path.with_name(path.stem + '.meta.json')
    if not meta_path.is_file():
        raise FileNotFoundError(f'提货卡逐卡清单元数据不存在: {meta_path}')
    try:
        meta = json.loads(meta_path.read_text(encoding='utf-8'))
        data = json.loads(raw_bytes.decode('utf-8'))
    except (json.JSONDecodeError, UnicodeDecodeError) as exc:
        raise RuntimeError('提货卡逐卡清单或元数据格式错误') from exc
    if not isinstance(data, list) or not all(isinstance(item, dict) for item in data):
        raise RuntimeError('提货卡逐卡清单格式错误')
    if meta.get('sha256') != hashlib.sha256(raw_bytes).hexdigest():
        raise RuntimeError('提货卡逐卡清单哈希校验失败')
    if meta.get('row_count') != len(data):
        raise RuntimeError('提货卡逐卡清单行数校验失败')
    active = [item for item in data if not item.get('pending_event')]
    if meta.get('active_row_count') != len(active):
        raise RuntimeError('提货卡逐卡清单有效行数校验失败')
    actual_stores = dict(Counter(str(item.get('store') or '') for item in active))
    if meta.get('stores') != actual_stores:
        raise RuntimeError('提货卡逐卡清单门店计数校验失败')
    return data


def collect_public_pickup_rows(store: str, manifest_path: Path = MANIFEST) -> list[dict]:
    """Return one privacy-safe row per physical pickup card for one store."""
    if store not in ALLOWED_STORES:
        raise ValueError(f'不支持的门店: {store}')
    rows = []
    for index, item in enumerate(_load_manifest(Path(manifest_path)), 1):
        if item.get('pending_event') or str(item.get('store') or '') != store:
            continue
        _validate_optional_file(item.get('original_path'), '提货原图')
        _validate_optional_file(item.get('card_image_path'), '提货单卡图片')
        identifier = _identifier(item.get('identifier_value') or item.get('card_id'))
        slot = item.get('slot') or index
        record = _identifier(item.get('record') or '记录')
        face = item.get('face')
        if face in (None, ''):
            face = '待核'
        elif isinstance(face, bool) or not isinstance(face, (int, float)):
            raise RuntimeError('卡面值必须为数字或待核')
        elif face <= 0:
            raise RuntimeError('卡面值必须为正数')
        rows.append({
            '门店': store,
            '提货时间': _source_time(item.get('time')),
            '卡面值': face,
            '卡片ID': identifier or f'待补-{record}-{slot}',
        })
    rows.sort(key=lambda row: (row['提货时间'], row['卡片ID']))
    return rows


PUBLIC_PENDING_PICKUP_HEADERS = ['门店', '提货时间', '来源记录', '状态']
# Only these codes/labels may cross the public boundary; never emit reason prose.
_PUBLIC_PENDING_REASON_LABELS = {
    'missing_original': '原图待补',
    'missing_crop': '单卡裁图待补',
    'unread_card': '逐卡证据待核',
    'missing_identifier': '卡号待核',
    'unknown_quantity': '卡数待核',
    'model_face_pending': '型号/面值待核',
    'business_conflict': '业务关系待核',
    '业务关系冲突': '业务关系待核',
    'missing_image': '原图待补',
    'identifier_unverified': '卡号待核',
    'quantity_unverified': '卡数待核',
    'model_unverified': '型号/面值待核',
    'history_conflict': '业务关系待核',
    'image_ownership': '图片归属待核',
    'image_ambiguous': '图片归属待核',
    'source_recalled': '原消息已撤回，业务关系待核',
    'source_identity': '来源待核',
    'multiple_cards': '多卡对应关系待核',
    'historical_read_unverified': '历史读数待复核',
}
_PUBLIC_PENDING_REASON_LABELS.update({label: label for label in _PUBLIC_PENDING_REASON_LABELS.values()})


def _pending_value_missing(value) -> bool:
    text = str(value or '').strip()
    return not text or any(token in text for token in ('待', '未知', '未核', '未识别'))


def _pending_image_available(value) -> bool:
    resolved = _resolve_data_path(value)
    if resolved is None:
        return False
    try:
        return resolved.is_file()
    except (OSError, ValueError):
        return False


def _pending_evidence_reasons(item: dict) -> set[str]:
    """Inspect fields and allowlisted reasons; verified never hides missing data."""
    supplied = item.get('pending_reasons')
    if supplied is None:
        supplied = []
    elif not isinstance(supplied, (list, tuple)):
        supplied = [supplied]
    reasons = {_PUBLIC_PENDING_REASON_LABELS.get(reason, '其他事项待核')
               if isinstance(reason, str) else '其他事项待核' for reason in supplied}
    # Old schemas have no redemption_state; only recognize the established
    # business-state labels, not arbitrary notes or a generic pending flag.
    status = str(item.get('status') or '')
    legacy_conflict = any(status == label or status.startswith(label + '；')
                          for label in ('重复卡/业务关系待核', '业务关系待核', '业务关系冲突'))
    if item.get('redemption_state') == 'conflict' or legacy_conflict:
        reasons.add('业务关系待核')
    original_available = _pending_image_available(item.get('original_path'))
    group_images = item.get('evidence_images')
    group_original_available = (isinstance(group_images, list) and any(
        isinstance(edge, dict) and _pending_image_available(edge.get('original_path'))
        for edge in group_images
    ))
    original_available = original_available or group_original_available
    if group_original_available:
        reasons.discard('原图待补')
    if not original_available:
        reasons.add('原图待补')
    if not original_available and not _pending_image_available(item.get('card_image_path')):
        reasons.add('单卡裁图待补')
    identifier = item.get('identifier_value') or item.get('card_id')
    try:
        identifier_ok = (type(identifier) in (str, int)
                         and not _pending_value_missing(_identifier(identifier)))
    except RuntimeError:
        identifier_ok = False
    if not identifier_ok:
        reasons.add('卡号待核')
    if type(item.get('quantity')) is not int or item['quantity'] != 1:
        reasons.add('卡数待核')
    face = item.get('face')
    if (type(face) not in (int, float) or not 0 < face < math.inf
            or ('model' in item and _pending_value_missing(item['model']))):
        reasons.add('型号/面值待核')
    if item.get('evidence_state') != 'verified':
        reasons.add('逐卡证据待核')
    if '逐卡证据待核' in reasons and original_available and '原图待补' not in reasons:
        reasons.remove('逐卡证据待核')
        reasons.add('原图已关联，待识卡/复核')
    return reasons


def collect_public_pending_pickup_rows(store: str, manifest_path: Path = MANIFEST) -> list[dict]:
    """Expose unresolved source records, never pretend they are physical cards."""
    import re
    if store not in ALLOWED_STORES:
        raise ValueError('不支持的门店')
    grouped = {}
    items = [item for item in _load_manifest(Path(manifest_path))
             if item.get('store') == store and not item.get('voided')
             and item.get('redemption_state') != 'voided'
             and '作废' not in str(item.get('status') or '')]
    pending_records = {str(item.get('record') or '') for item in items if item.get('pending_event')}
    for item in items:
        record = str(item.get('record') or '')
        if record not in pending_records:
            continue
        status = str(item.get('status') or '')
        if not re.fullmatch(r'(?:REDEEM|PK|MSG|BJ-TXN|ZH-TXN)-[0-9]{1,12}', record):
            raise ValueError('待核来源记录格式错误')
        minute = _source_time(item.get('time'))
        partial = item.get('redemption_state') == 'partial' or any(
            text in status for text in ('部分提货', '提一半', '提了一半', '半份')
        )
        if record in grouped and grouped[record]['time'] != minute:
            raise ValueError('同一待核来源时间不一致')
        previous = grouped.get(record, {})
        grouped[record] = {
            'time': minute, 'partial': previous.get('partial', False) or partial,
            'reasons': previous.get('reasons', set()) | _pending_evidence_reasons(item),
        }
    result = []
    for record, item in grouped.items():
        reasons = item['reasons']
        evidence_reasons = reasons - {'业务关系待核'}
        evidence = '；'.join(sorted(evidence_reasons)) or '卡片证据已核实'
        if '业务关系待核' in reasons:
            evidence += '；业务关系待核'
        status = (f'部分提货，整卡未核销；{evidence}；不计卡数' if item['partial']
                  else f'提货已登记，{evidence}；不计卡数、不确认整卡核销')
        result.append(dict(zip(PUBLIC_PENDING_PICKUP_HEADERS, [store, item['time'], record, status])))
    return sorted(result, key=lambda row: (row['提货时间'], row['来源记录']))


def add_public_pending_pickup_sheet(workbook, sheet_name: str, rows: list[dict], table_name: str) -> None:
    """Separate unresolved source events from the existing four-column card view."""
    if sheet_name in workbook.sheetnames:
        del workbook[sheet_name]
    active_name = '北京路提货记录' if sheet_name.startswith('北京路') else '中环提货记录'
    index = workbook.sheetnames.index(active_name) + 1 if active_name in workbook.sheetnames else len(workbook.sheetnames)
    ws = workbook.create_sheet(sheet_name, index)
    ws.append(PUBLIC_PENDING_PICKUP_HEADERS)
    for item in rows:
        ws.append([item.get(header, '') for header in PUBLIC_PENDING_PICKUP_HEADERS])
        ws.cell(ws.max_row, 3).number_format = '@'
        for cell in ws[ws.max_row]:
            cell.fill = PENDING_FILL
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center')
    for col, width in zip('ABCD', (12, 22, 24, 72)):
        ws.column_dimensions[col].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    if rows:
        table = Table(displayName=table_name, ref=f'A1:D{ws.max_row}')
        table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        ws.add_table(table)
    if '使用说明' in workbook.sheetnames:
        intro = workbook['使用说明']
        note = '逐卡记录见“'+active_name+'”；未核清来源见“'+sheet_name+'”。待核行数不是卡数，不代表整卡核销。'
        found = [cell.row for cell in intro['A'] if cell.value == '提货查询']
        if found:
            intro.cell(found[0], 2, note)
        else:
            intro.append(['提货查询', note])


def is_public_pickup_ledger_row(row, headers) -> bool:
    """True only for a pure zero-cash pickup lifecycle ledger row.

    Public workbooks show these rows on their dedicated pickup sheet.  Private
    ledgers retain the source transaction for audit and lifecycle history.
    """
    values = dict(zip(headers, row))
    amount = values.get('金额')
    if isinstance(amount, bool):
        return False
    item = str(values.get('项目') or '')
    payment = str(values.get('支付方式') or '')
    note = str(values.get('备注') or '')
    if amount in (None, ''):
        zero_cash = payment == '无现金流（置换）' and '客户兑换货' in item
    else:
        try:
            zero_cash = float(amount) == 0
        except (TypeError, ValueError):
            zero_cash = False
    if not zero_cash:
        return False
    if payment in PUBLIC_PICKUP_PAYMENT_METHODS:
        return True
    if payment == '非现金兑换' and any(token in item + note for token in ('提货', '兑换')):
        return True
    return any(token in item for token in (
        '客户提货/兑换',
        '客户部分提货/兑换',
        '提货/兑换',
        '客户兑换货',
        '提货核销',
    ))


def add_public_pickup_sheet(workbook, sheet_name: str, rows: list[dict], table_name: str) -> None:
    """Replace one public pickup sheet without exposing evidence locations."""
    if sheet_name in workbook.sheetnames:
        del workbook[sheet_name]
    position = workbook.sheetnames.index('账目明细') + 1 if '账目明细' in workbook.sheetnames else len(workbook.sheetnames)
    ws = workbook.create_sheet(sheet_name, position)
    ws.append(PUBLIC_PICKUP_HEADERS)
    for row in rows:
        ws.append([row.get(header, '') for header in PUBLIC_PICKUP_HEADERS])
        current = ws.max_row
        ws.cell(current, 4).number_format = '@'
        if isinstance(row.get('卡面值'), (int, float)):
            ws.cell(current, 3).number_format = '0'
        if str(row.get('卡面值') or '') == '待核' or str(row.get('卡片ID') or '').startswith('待补'):
            for cell in ws[current]:
                cell.fill = PENDING_FILL
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    widths = (12, 20, 14, 28)
    for index, width in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + index)].width = width
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center')
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    if rows:
        table = Table(displayName=table_name, ref=f'A1:D{ws.max_row}')
        table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        ws.add_table(table)


def write_public_pickup_sheet(output: Path, sheet_name: str, rows: list[dict]) -> None:
    """Test/support helper for writing a pickup sheet to a workbook path."""
    output = Path(output)
    if output.exists():
        workbook = load_workbook(output)
    else:
        workbook = Workbook()
        workbook.active.title = '使用说明'
    table_name = 'PublicPickupBeijing' if sheet_name.startswith('北京路') else 'PublicPickupZhonghuan'
    add_public_pickup_sheet(workbook, sheet_name, rows, table_name)
    workbook.save(output)
    workbook.close()


def _pending_registration_field_verified(item: dict, field: str, cache: dict) -> bool:
    """Reuse exact persisted field certificates, without changing card status."""
    value = item.get('identifier_value') or item.get('card_id') if field == 'identifier_value' else item.get(field)
    def document(path, expected=None):
        key = (str(path),expected)
        if key in cache:
            return cache[key]
        target = Path(str(path or ''))
        if not target.is_file():
            cache[key] = None
            return None
        raw = target.read_bytes()
        if expected and hashlib.sha256(raw).hexdigest() != expected:
            raise RuntimeError('提货字段证明摘要不一致')
        try:
            answer = json.loads(raw.decode('utf-8'))
        except json.JSONDecodeError:
            answer = [json.loads(line) for line in raw.decode('utf-8').splitlines() if line.strip()]
        cache[key] = answer
        return answer
    def matches(fields):
        return isinstance(fields,dict) and fields.get(field) == value
    # A summary state is not a field certificate. Partial or pending events
    # must resolve each displayed value through its exact persisted proof.
    if item.get('enrichment_proof') and item.get('enrichment_proof_sha256'):
        proof = document(item['enrichment_proof'],item['enrichment_proof_sha256'])
        if isinstance(proof,dict) and proof.get('record') == item.get('record') and matches(proof.get('fields')):
            return True
    attribute = item.get('attribute_enrichment')
    if isinstance(attribute,dict) and attribute.get('proof_path') and attribute.get('sha256'):
        proof = document(attribute['proof_path'],attribute['sha256'])
        image_hashes = {item.get('sha256')} | {edge.get('sha256') for edge in item.get('evidence_images',[]) if isinstance(edge,dict)}
        if isinstance(proof,dict) and matches(proof.get('fields')) and proof.get('image_sha256') in image_hashes and proof.get('image_sha256'):
            return True
    identity = item.get('identity_field_proof')
    if field == 'identifier_value' and isinstance(identity,dict):
        refs = identity.get('refs') or identity.get('evidence_refs')
        if (identity.get('record') == item.get('record') and identity.get('identifier_value') == value
                and identity.get('slot') == item.get('slot') and isinstance(refs,list) and refs):
            if all(isinstance(ref,dict) and isinstance(ref.get('sha256'),str) and len(ref['sha256'])==64
                   and document(ref.get('path'),ref['sha256']) is not None for ref in refs):
                return True
    # Reviewed fixed physical maps preserve their independent, per-field proof.
    physical = item.get('physical_map')
    if field == 'identifier_value' and isinstance(physical,dict) and physical.get('mapping_kind') == 'new_row_major_definition_not_historical_reconstruction':
        root = Path(__file__).resolve().parent
        # This durable existing certificate is data, not executable code.
        certificate = Path('/opt/data/我的文档/记账/操作审计/北京路旧记录补证/20261112_234446/batch15-commit-candidate/prepared-live-v2/fieldproof.json')
        proof = document(certificate,'211c727ff565eebf350655570dd5d7064a10eb62f8bd6dcbd29cbfeaf9b345ac')
        if isinstance(proof,list) and any(z.get('record') == item.get('record') and z.get('qualified') is True and z.get('identifier_value') == value for z in proof):
            return True
    if field == 'identifier_value' and item.get('historical_restore_proof') and item.get('historical_restore_proof_sha256'):
        proof = document(item['historical_restore_proof'],item['historical_restore_proof_sha256'])
        if (isinstance(proof,dict) and proof.get('native_image_bytes_match') is True
                and proof.get('source_record') == 'MSG-000160' and item.get('transaction_id') == 'BJ-TXN-000072'
                and proof.get('flow_id','FLOW-001007') == item.get('flow_id')
                and proof.get('archived_image_sha256') == item.get('sha256') and value == '36200'):
            return True
    if field == 'identifier_value':
        history_root = Path('/opt/data/我的文档/记账/操作审计/北京路旧记录补证/20261112_234446')
        legacy = document(history_root/'five-legacy-id-amendments/plan.json','80ad7bfeab91be7b9992dd36da10c7cae466dd247889a6466640c96fd54edb49')
        if isinstance(legacy,dict):
            for target in legacy.get('targets',[]):
                if (target.get('record') == item.get('record') and target.get('identifier_value') == value
                        and target.get('image_sha256') == item.get('sha256')
                        and document(target.get('proof_path'),target.get('proof_sha256')) is not None):
                    return True
        correction = document(history_root/'record165-correction/prepared-live-v2/phase2/plan.json','514b895e1f8ad5d9bf254951c376f79c669c9efec5aa92c7741d7204b115f452')
        if isinstance(correction,dict):
            scope=correction.get('scope',{})
            if scope.get('record')==item.get('record') and scope.get('identifier_value')==value:
                receipt=document(history_root/'record165-correction/prepared-live-v2/committed-readback.json','f04a59894ff10c5635c14b1594496fd8648e39d10084752881eae993232a2f88')
                if isinstance(receipt,dict) and receipt.get('exact_after_hashes') is True:
                    return True
    return False


# Registration visibility is separate from complete-card eligibility. Preserve
# collect_public_pickup_rows as the active-card contract for existing consumers.
def collect_public_pickup_registration_rows(store: str, manifest_path: Path = MANIFEST) -> list[dict]:
    """BJ registration visibility; active-card consumers retain their contract."""
    if store != '北京路店':
        return [dict(row, 来源记录='', 状态='原提货记录')
                for row in collect_public_pickup_rows(store, manifest_path)]
    pending = {r['来源记录']: r['状态'] for r in collect_public_pending_pickup_rows(store, manifest_path)}
    # Validate active evidence exactly as before, and retain every historical
    # four-column value (including the established 待补 placeholder).
    collect_public_pickup_rows(store, manifest_path)
    result = []
    field_cache = {}
    for index, item in enumerate(_load_manifest(Path(manifest_path)), 1):
        if item.get('store') != store or item.get('voided') or item.get('redemption_state') == 'voided' or '作废' in str(item.get('status') or ''):
            continue
        record = str(item.get('record') or '')
        if not re.fullmatch(r'(?:REDEEM|PK|MSG|BJ-TXN|ZH-TXN)-[0-9]{1,12}', record):
            raise ValueError('提货登记来源格式错误')
        supplied = item.get('pending_reasons') or []
        reasons = set(r for r in (supplied if isinstance(supplied, (list, tuple)) else [supplied]) if isinstance(r, str))
        pending_event = bool(item.get('pending_event'))
        raw_id = _identifier(item.get('identifier_value') or item.get('card_id'))
        unsafe_identifier = bool(reasons & {'identifier_unverified', 'source_identity', 'image_ownership', 'image_ambiguous', 'missing_identifier'})
        if pending_event and (not raw_id or _pending_value_missing(raw_id)):
            unsafe_identifier = True
        identifier = '' if pending_event and unsafe_identifier else raw_id
        if pending_event and (not identifier or _pending_value_missing(identifier)):
            quantity_unknown = type(item.get('quantity')) is not int or item.get('quantity') < 1 or bool(reasons & {'quantity_unverified', 'unknown_quantity'})
            identifier = ('卡号/数量待核-' if quantity_unknown else '卡号待核-') + record + '-' + str(item.get('slot') or 1)
        elif not pending_event and not identifier:
            identifier = f'待补-{record}-{item.get("slot") or index}'
        face = item.get('face')
        if pending_event and (reasons & {'model_unverified', 'model_face_pending'}):
            face = '待核'
        elif face in (None, ''):
            face = '待核'
        elif type(face) not in (int, float) or not 0 < face < math.inf:
            raise RuntimeError('卡面值必须为正数或待核')
        result.append({'门店': store, '提货时间': _source_time(item.get('time')),
                       '卡面值': face, '卡片ID': identifier,
                       '来源记录': record, '状态': pending.get(record, '历史提货记录；具体核销状态见原记录')})
    # Six historical image-event aliases already own real card rows. Link the
    # primary event to those exact rows rather than adding another placeholder
    # or a second copy of a real identifier. Never deduplicate distinct events
    # by identifier alone.
    by_record = {}
    for row in result:
        by_record.setdefault(row['来源记录'], []).append(row)
    remove_aliases = set()
    for item in _load_manifest(Path(manifest_path)):
        if item.get('store') != store or item.get('existing_card_relation_verified') is not True:
            continue
        alias = str(item.get('record') or '')
        linked = item.get('linked_card_source_records')
        proof_raw = str(item.get('existing_card_relation_proof') or '')
        proof_path = _resolve_data_path(proof_raw) or Path(proof_raw)
        if not isinstance(linked,list) or not linked or not proof_path.is_file():
            continue
        proof = json.loads(proof_path.read_text(encoding='utf-8'))
        groups = proof.get('groups',[]) if isinstance(proof,dict) else []
        matching = [g for g in groups if g.get('redemption_id') == alias
                    and g.get('source_join_verified') is True
                    and g.get('image_record') in linked]
        if len(matching) != 1:
            continue
        targets = [row for source in linked for row in by_record.get(source,[])]
        if not targets or alias not in by_record:
            continue
        for row in targets:
            row.setdefault('关联来源记录',[]).append(alias)
        remove_aliases.add(alias)
    result = [row for row in result if row['来源记录'] not in remove_aliases]
    result.sort(key=lambda row: (row['提货时间'], row['卡片ID']))
    return result


def is_public_pickup_flow_row(row, headers, pickup_record_ids=(), pickup_transaction_ids=()) -> bool:
    """Hide only exact pickup relations; historical prose is never a join key."""
    values = dict(zip(headers, row))
    direction = str(values.get('流转方向') or '')
    # These lifecycles remain public even when they mention a later pickup.
    if any(token in direction for token in ('销售', '送礼', '赠送', '库存', '入库', '换卡', '旧卡', '新卡换', '退卡', '退货', '退款', '退回', '销毁', '置换')):
        # A pickup placeholder may explicitly say 不计库存; it is not inventory.
        if not (any(token in direction for token in ('客户提货', '部分提货', '提货证据生命周期'))
                and not any(token in direction for token in ('销售', '送礼', '赠送', '入库', '换卡', '旧卡', '退卡', '退款', '销毁', '置换'))):
            return False
    child = str(values.get('子记录号') or '')
    if child in set(pickup_record_ids) or child in set(pickup_transaction_ids):
        return True
    # A keyword only describes intent. Do not remove an uncovered relation.
    return False


def add_public_pickup_registration_sheet(workbook, sheet_name: str, rows: list[dict], table_name: str) -> None:
    """Keep four public columns; annotate pending facts without certifying them."""
    from openpyxl.comments import Comment
    add_public_pickup_sheet(workbook, sheet_name, rows, table_name)
    ws = workbook[sheet_name]
    for number, item in enumerate(rows, 2):
        state = str(item.get('状态') or '')
        record = str(item.get('来源记录') or '')
        if record and __import__('re').fullmatch(r'(?:REDEEM|PK|MSG|BJ-TXN|ZH-TXN)-[0-9]{1,12}', record):
            aliases = [x for x in item.get('关联来源记录',[]) if isinstance(x,str) and re.fullmatch(r'(?:REDEEM|PK|MSG|BJ-TXN|ZH-TXN)-[0-9]{1,12}',x)]
            note = '来源记录：'+record+'；'+state
            if aliases:
                note += '；关联来源：'+'、'.join(aliases)
            ws.cell(number,4).comment = Comment(note,'提货登记')
        if record and any(token in state for token in ('待核','未核销','部分提货')):
            for cell in ws[number]:
                cell.fill = PENDING_FILL
    if '使用说明' in workbook.sheetnames:
        workbook['使用说明'].append(['北京路提货口径','提货记录展示已查明的卡片信息；黄色行及单元格批注说明尚待核实事项，不代表整卡已核销。未取得可靠卡号的业务见北京路提货待核。不能把本页行数作为已核销卡数。'])
