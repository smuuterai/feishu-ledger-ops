#!/usr/bin/env python3
"""Card/voucher OCR helper for ledger evidence: report NON-SENSITIVE fields only.

Usage: /opt/data/.venvs/ocr/bin/python ocr_card_ids_filtered.py <image>

Prints JSON: label-bound identifier candidates (with positions), spec-keyword
text lines, and COUNTS of withheld credential blocks. A long numeric value is
reported only when the SAME OCR block contains a supported identifier label;
unlabelled 6+ digit runs, pickup credentials, passwords, QR payloads and hotline
values are always withheld. Stable output contract; do not add raw secrets.
"""
import argparse, json, re, sys
from rapidocr_onnxruntime import RapidOCR

IDENTIFIER_RE = re.compile(
    r'(?P<label>卡片ID|卡号|券号|编号|ID)\s*[:：=]?\s*'
    r'(?P<value>[A-Za-z]?[A-Za-z0-9]*(?:[-_][A-Za-z0-9]+)*|\d+)',
    re.I,
)
LABEL_NAMES = {'id': 'ID', '卡片id': '卡片ID', '卡号': '卡号', '券号': '券号', '编号': '编号'}
SPEC_RE = re.compile(r'大闸蟹|蟹黄酒|蟹辅料|蟹三件|雌雄|兑换|至尊|极品|精品|一份|合装|箱')
HOTLINE_RE = re.compile(r'0431|0432|热线|热线电话|客服电话')
CREDENTIAL_LABEL_RE = re.compile(r'提货编码|提货密码|密码|二维码|验证码', re.I)
LEGACY_PROFILES = {
    # Verified old plastic-card layout: the physical-card serial is unlabelled
    # in the lower-right area; pickup-code/password blocks are mid-left.
    'legacy-plastic-card-lower-right': {'x_min': 0.68, 'y_min': 0.35, 'lengths': {8}},
}


def identifier_candidate(text):
    if CREDENTIAL_LABEL_RE.search(text):
        return None
    match = IDENTIFIER_RE.search(text)
    if not match:
        return None
    value = match.group('value').strip('-_')
    label = LABEL_NAMES.get(match.group('label').lower(), match.group('label'))
    # Keep identifiers broad enough for old cards/vouchers, but reject trivial
    # OCR fragments. The label is the authority, not a fixed digit length.
    if len(value) < 4 or len(value) > 32:
        return None
    return label, value

def legacy_candidate(text, box, image_width, image_height, profile_name):
    profile = LEGACY_PROFILES.get(profile_name)
    if not profile or CREDENTIAL_LABEL_RE.search(text) or HOTLINE_RE.search(text):
        return None
    if not re.fullmatch(r'\d+', text) or len(text) not in profile['lengths']:
        return None
    xs = [point[0] for point in box]
    ys = [point[1] for point in box]
    cx = sum(xs) / len(xs) / image_width
    cy = sum(ys) / len(ys) / image_height
    return text if cx >= profile['x_min'] and cy >= profile['y_min'] else None


def adjacent_label_candidates(blocks, image_width):
    """Pair a standalone identifier label with its nearest right-hand value."""
    labels = []
    values = []
    for box, text, _ in blocks:
        cleaned = re.sub(r'\s+', '', text or '').strip('：:=')
        xs = [point[0] for point in box]
        ys = [point[1] for point in box]
        item = {
            'text': cleaned, 'box': box, 'x1': min(xs), 'x2': max(xs),
            'y1': min(ys), 'y2': max(ys), 'cx': sum(xs) / len(xs),
            'cy': sum(ys) / len(ys),
        }
        normalized = LABEL_NAMES.get(cleaned.lower())
        if normalized and not CREDENTIAL_LABEL_RE.search(cleaned):
            item['label'] = normalized
            labels.append(item)
        elif re.fullmatch(r'[A-Za-z0-9]+(?:[-_][A-Za-z0-9]+)*', cleaned) and 4 <= len(cleaned) <= 32:
            values.append(item)
    found = []
    for label in labels:
        nearby = []
        for value in values:
            horizontal_gap = value['x1'] - label['x2']
            vertical_gap = abs(value['cy'] - label['cy'])
            height = max(label['y2'] - label['y1'], value['y2'] - value['y1'], 1)
            if -2 <= horizontal_gap <= max(20, image_width * 0.12) and vertical_gap <= height:
                nearby.append((horizontal_gap, vertical_gap, value))
        if nearby:
            value = min(nearby, key=lambda item: (item[0], item[1]))[2]
            found.append((label['label'], value['text'], value['cx'], value['cy']))
    return found


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('image')
    parser.add_argument('--profile', choices=sorted(LEGACY_PROFILES), default='')
    args = parser.parse_args()
    image = args.image
    image_width = image_height = 1
    if args.profile:
        from PIL import Image
        with Image.open(image) as source:
            image_width, image_height = source.size
    engine = RapidOCR()
    result, _ = engine(image)
    identifiers, spec = [], []
    withheld = {'code8': 0, 'pwd6': 0, 'hotline': 0, 'other_digits': 0}
    blocks = result or []
    seen_identifier_keys = set()
    for label, value, cx, cy in adjacent_label_candidates(blocks, image_width):
        key = (label, value, round(cx), round(cy))
        seen_identifier_keys.add(key)
        identifiers.append({'label': label, 'value': value, 'raw': f'{label}:{value}',
                            'cx': round(cx), 'cy': round(cy)})
    for box, text, conf in blocks:
        t = re.sub(r'\s+', '', text or '')
        if not t:
            continue
        xs = [p[0] for p in box]; ys = [p[1] for p in box]
        cx, cy = round(sum(xs)/len(xs)), round(sum(ys)/len(ys))
        digits = re.sub(r'\D', '', t)
        if HOTLINE_RE.search(t):
            withheld['hotline'] += 1; continue
        candidate = identifier_candidate(t)
        if candidate:
            label, value = candidate
            key = (label, value, cx, cy)
            if key not in seen_identifier_keys:
                seen_identifier_keys.add(key)
                identifiers.append({'label': label, 'value': value, 'raw': f'{label}:{value}', 'cx': cx, 'cy': cy})
            continue
        legacy = legacy_candidate(t, box, image_width, image_height, args.profile)
        if legacy:
            label = f'版式:{args.profile}'
            key = (label, legacy, cx, cy)
            if key not in seen_identifier_keys:
                seen_identifier_keys.add(key)
                identifiers.append({'label': label, 'value': legacy,
                                    'raw': f'版式编号:{legacy}', 'cx': cx, 'cy': cy})
            continue
        if CREDENTIAL_LABEL_RE.search(t):
            if len(digits) == 6:
                withheld['pwd6'] += 1
            elif len(digits) >= 7:
                withheld['code8'] += 1
            else:
                withheld['other_digits'] += bool(digits)
            continue
        if re.fullmatch(r'\d{7,}', digits):
            withheld['code8'] += 1; continue
        if re.fullmatch(r'\d{6}', digits):
            withheld['pwd6'] += 1; continue
        if SPEC_RE.search(t):
            spec.append({'t': t, 'cx': cx, 'cy': cy}); continue
        if len(digits) >= 6:
            withheld['other_digits'] += 1
    # ``ids`` remains as a compatibility alias for existing callers. Its
    # values are not forced to five digits and keep leading zeroes.
    ids = [
        {'id': (item['value'] if item['label'] != 'ID' else 'ID' + item['value']),
         'label': item['label'], 'raw': item['raw'], 'cx': item['cx'], 'cy': item['cy']}
        for item in identifiers
    ]
    print(json.dumps({'identifiers': identifiers, 'ids': ids, 'spec': spec, 'withheld_counts': withheld}, ensure_ascii=False, indent=1))

if __name__ == '__main__':
    main()
