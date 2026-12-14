#!/usr/bin/env python3
"""Unified, deadlock-free Feishu bookkeeping intake, finalization, and omission audit CLI.

Portable across Antigravity (macOS SMB workspace) and Hermes (Linux /opt/data).
Subcommands:
  ocr              Run secret-free multi-rotation OCR + price_list + cross-store history check.
  pickup           Book one pickup/redemption (same-message post or adjacent image+text pair).
  evidence         Book one pure-image or archival-summary evidence record (0 transactions).
  batch            Execute a JSON plan of pickup/evidence items atomically per store.
  finalize         Refresh derived views, sync total ledger, regenerate public ledgers, snapshot & scan.
  audit-omissions  Compare live Feishu group history vs 消息索引 and optionally emit a batch plan.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import time
import urllib.parse
import urllib.request
import uuid
import zipfile
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))
import ledger_env
import ocr_card_ids_filtered as ocr_filter

ledger_env.ensure_shared_scripts_on_path()
import bookkeeping_inbox as bi
from ledger_lock import file_locks, workbook_lock, workbook_lock_paths

TZ = ledger_env.TZ
STATUS_MAP = {
    "complete": "已完成提货核销",
    "partial": "部分提货；整卡未核销",
    "conflict": "重复卡/业务关系待核；整卡未核销",
    "pending": "待关联/待核",
}
CLEAR_FILL = PatternFill(fill_type=None)
DEFAULT_FONT = Font()
BUSINESS_KW = re.compile(
    r"提货|核销|兑换|卖|实收|收款|微信|支付宝|现金|刷卡|对公|转账|美团|入库|到货|调拨|退卡|退回|退款|换卡|拿走|提走|取走|寄|发往|现货|礼盒|海参|干参|燕窝|蟹卡|型|未结|浩哥|借出"
)
QUERY_KW = re.compile(
    r"查询|查一下|多少|汇总|统计|排名|列出|发送|发一下|所有.*文件|备份|核对|检查|测试|在吗|收到|好的|谢谢|明白|\?|？"
)
HISTORICAL_SUMMARY_RE = re.compile(r"\d{1,2}月\d{1,2}日\s*提货卡")
PARTIAL_RE = re.compile(r"半份|一半|部分提货|先提")
TOPUP_RE = re.compile(r"(?:添|补|加收|另付|补差价?)\s*(微扫|微信(?:支付)?|支付宝|现金|刷卡|转账)?\s*(\d+(?:\.\d+)?)\s*元?")
CN_QTY_MAP = {"一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
STD_NONCARD_UNIT_PRICE = {"干海参": 2980.0, "即食海参": 598.0, "燕窝粥": 498.0}


def now_minute() -> str:
    return datetime.now(TZ).strftime("%Y-%m-%d %H:%M")


def sha256_bytes(raw: bytes) -> str:
    return hashlib.sha256(raw).hexdigest()


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def redact_preview(text: str) -> str:
    s = str(text or "")
    s = re.sub(r"(?:提货密码|密码)[^\d\n；;，,。]{0,16}\d{4,}", "[密码已脱敏]", s)
    s = re.sub(r"(?<!ID)\d{7,}(?!\d)", "[长数字已脱敏]", s)
    return s.replace("\r", " ").strip()[:200]


# ---------------------------------------------------------------------------
# Feishu native API reader (read-only)
# ---------------------------------------------------------------------------
class FeishuClient:
    def __init__(self, extra_env_files: list[str] | None = None):
        env = ledger_env.load_feishu_env(extra_env_files)
        self.app_id = env["FEISHU_APP_ID"]
        self.app_secret = env["FEISHU_APP_SECRET"]
        self.root = (
            "https://open.larksuite.com/open-apis"
            if env.get("FEISHU_DOMAIN", "").lower() == "lark"
            else "https://open.feishu.cn/open-apis"
        )
        self._token: str | None = None

    @property
    def token(self) -> str:
        if self._token is None:
            data = self.call(
                "/auth/v3/tenant_access_token/internal",
                {"app_id": self.app_id, "app_secret": self.app_secret},
                auth=False,
            )
            self._token = data["tenant_access_token"]
        return self._token

    def call(self, path: str, body: dict | None = None, *, auth: bool = True, raw: bool = False, timeout: int = 60):
        headers = {"Content-Type": "application/json; charset=utf-8"}
        if auth:
            headers["Authorization"] = f"Bearer {self.token}"
        req = urllib.request.Request(
            self.root + path,
            data=json.dumps(body, ensure_ascii=False).encode("utf-8") if body is not None else None,
            headers=headers,
            method="POST" if body is not None else "GET",
        )
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = resp.read()
        if raw:
            return data
        parsed = json.loads(data.decode("utf-8"))
        if parsed.get("code", 0) != 0:
            raise RuntimeError(f"Feishu API error {parsed.get('code')} on {path}: {parsed.get('msg')}")
        return parsed

    def get_message(self, mid: str) -> dict:
        items = self.call(f"/im/v1/messages/{urllib.parse.quote(mid, safe='')}").get("data", {}).get("items", [])
        if len(items) != 1:
            raise RuntimeError(f"原生消息不存在或不唯一: {mid}")
        return items[0]

    def list_messages(
        self,
        chat_id: str,
        *,
        since_ms: int = 0,
        max_pages: int = 160,
        stop_when_found: set[str] | None = None,
    ) -> list[dict]:
        items: list[dict] = []
        found_ids: set[str] = set()
        page_token = ""
        for _ in range(max_pages):
            q = (
                f"/im/v1/messages?container_id_type=chat&container_id={chat_id}"
                "&sort_type=ByCreateTimeDesc&page_size=50"
            )
            if page_token:
                q += "&page_token=" + urllib.parse.quote(page_token)
            data = self.call(q).get("data", {})
            batch = data.get("items", [])
            items.extend(batch)
            if stop_when_found:
                for x in batch:
                    mid = x.get("message_id")
                    if mid:
                        found_ids.add(mid)
                if stop_when_found <= found_ids:
                    break
            if since_ms and batch:
                oldest = min(int(x.get("create_time") or 0) for x in batch)
                if oldest < since_ms:
                    break
            page_token = data.get("page_token", "")
            if not data.get("has_more") or not page_token:
                break
        items.sort(key=lambda x: int(x.get("create_time") or 0))
        return items

    def download_image(self, mid: str, image_key: str, attempts: int = 4) -> bytes:
        path = f"/im/v1/messages/{urllib.parse.quote(mid, safe='')}/resources/{urllib.parse.quote(image_key, safe='')}?type=image"
        last_err = ""
        for i in range(attempts):
            try:
                raw = self.call(path, raw=True, timeout=120)
                if raw[:2] == b"\xff\xd8" or raw[:8] == b"\x89PNG\r\n\x1a\n" or (raw[:4] == b"RIFF" and raw[8:12] == b"WEBP"):
                    return raw
                last_err = f"non-image bytes ({len(raw)})"
            except Exception as exc:
                last_err = repr(exc)
            time.sleep(1 + i)
        raise RuntimeError(f"下载原图失败 ({mid}): {last_err}")


def extract_native_fields(native: dict) -> dict:
    msg_type = str(native.get("msg_type") or "")
    body_raw = native.get("body", {}).get("content", "") or "{}"
    try:
        body = json.loads(body_raw)
    except Exception:
        body = {"text": body_raw}

    images: list[str] = []

    def walk_imgs(node):
        if isinstance(node, dict):
            for k, v in node.items():
                if k in ("image_key", "imageKey") and isinstance(v, str) and v:
                    images.append(v)
                else:
                    walk_imgs(v)
        elif isinstance(node, list):
            for v in node:
                walk_imgs(v)

    walk_imgs(body)
    if msg_type == "image" and not images and isinstance(body, dict) and body.get("image_key"):
        images.append(body["image_key"])
    images = list(dict.fromkeys(images))

    if msg_type == "text" and isinstance(body, dict):
        text = str(body.get("text") or "")
    elif msg_type == "post" and isinstance(body, dict):
        rich = body
        if "content" not in rich:
            rich = rich.get("zh_cn") or rich.get("en_us") or next(
                (v for v in rich.values() if isinstance(v, dict) and "content" in v), {}
            )
        lines: list[str] = [str(rich["title"])] if rich.get("title") else []
        for line in rich.get("content", []):
            if isinstance(line, list) and any(isinstance(v, dict) and "text" in v for v in line):
                lines.append("".join(str(v.get("text", "")) for v in line if isinstance(v, dict)))
        text = "\n".join(lines).strip()
    else:
        frags: list[str] = []

        def walk_txt(node):
            if isinstance(node, dict):
                if isinstance(node.get("text"), str):
                    frags.append(node["text"])
                for v in node.values():
                    walk_txt(v)
            elif isinstance(node, list):
                for v in node:
                    walk_txt(v)

        walk_txt(body)
        dedup: list[str] = []
        for f in frags:
            s = f.strip()
            if s and (not dedup or dedup[-1] != s):
                dedup.append(s)
        text = "\n".join(dedup)

    when = datetime.fromtimestamp(int(native["create_time"]) / 1000, TZ)
    sender_id = str(native.get("sender", {}).get("id") or "")
    chat_id = str(native.get("chat_id") or "")
    mid = str(native.get("message_id") or "")
    return {
        "platform": "feishu",
        "chat_id": chat_id,
        "message_id": mid,
        "source_key": f"feishu|{chat_id}|{mid}",
        "sender_id": sender_id,
        "sender_type": str(native.get("sender", {}).get("sender_type") or ""),
        "deleted": bool(native.get("deleted")),
        "reply_to_id": str(native.get("parent_id") or ""),
        "message_type": msg_type,
        "text": text.strip(),
        "image_keys": images,
        "create_time_ms": int(native.get("create_time") or 0),
        "event_time": when.isoformat(),
        "minute": when.strftime("%Y-%m-%d %H:%M"),
        "when": when,
    }


def find_or_archive_images(store: str, parsed: dict, client: FeishuClient | None = None) -> list[dict]:
    """Locate already-archived image(s) by message_id in 图片凭证/YYYY/MM/DD or download from Feishu."""
    when: datetime = parsed["when"]
    mid = parsed["message_id"]
    day_dir = ledger_env.store_dir(store) / "图片凭证" / when.strftime("%Y/%m/%d")
    results: list[dict] = []

    existing_matches: list[Path] = []
    if day_dir.is_dir():
        existing_matches = sorted(
            p for p in day_dir.iterdir()
            if p.is_file() and not p.name.startswith("._") and mid in p.name and os.access(p, os.R_OK)
        )

    image_keys = parsed.get("image_keys") or []
    if existing_matches and (len(existing_matches) == len(image_keys) or not image_keys):
        for idx, fp in enumerate(existing_matches):
            results.append({
                "message_id": mid,
                "image_key": image_keys[idx] if idx < len(image_keys) else "",
                "original_path": str(fp),
                "sha256": sha256_file(fp),
            })
        return results

    if not image_keys:
        return results

    if client is None:
        client = FeishuClient()
    day_dir.mkdir(parents=True, exist_ok=True)
    for key in image_keys:
        raw = client.download_image(mid, key)
        sha = sha256_bytes(raw)
        dst = day_dir / f"{when.strftime('%Y%m%d_%H%M%S')}_图片证据_{mid}_{sha[:12]}.jpg"
        if dst.exists():
            if os.access(dst, os.R_OK):
                if sha256_file(dst) != sha:
                    raise RuntimeError(f"归档原图哈希冲突: {dst.name}")
            else:
                # Existing SMB file was created with 0600 by an old Linux container UID;
                # save a clean readable copy beside it without modifying the old file.
                dst = day_dir / f"{when.strftime('%Y%m%d_%H%M%S')}_图片证据_{mid}_{sha[:12]}_local.jpg"
                if not dst.exists() or not os.access(dst, os.R_OK):
                    tmp = day_dir / f".tmp_{uuid.uuid4().hex}.jpg"
                    tmp.write_bytes(raw)
                    os.replace(tmp, dst)
        else:
            tmp = day_dir / f".tmp_{uuid.uuid4().hex}.jpg"
            tmp.write_bytes(raw)
            os.replace(tmp, dst)
        results.append({
            "message_id": mid,
            "image_key": key,
            "original_path": str(dst),
            "sha256": sha,
        })
    return results


# ---------------------------------------------------------------------------
# Secret-free multi-rotation OCR + price_list inference
# ---------------------------------------------------------------------------
_OCR_ENGINE = None
_PRECOMPUTED_LABELS: dict[str, dict] | None = None


def _get_precomputed_labels() -> dict[str, dict]:
    global _PRECOMPUTED_LABELS
    if _PRECOMPUTED_LABELS is not None:
        return _PRECOMPUTED_LABELS
    _PRECOMPUTED_LABELS = {}
    lbl_dir = ledger_env.LEDGER_ROOT / "操作审计/双店补录/20261214_113318/receipt98/labels"
    if lbl_dir.is_dir():
        for fp in lbl_dir.glob("*.json"):
            if fp.name.startswith("._"):
                continue
            try:
                obj = json.loads(fp.read_text(encoding="utf-8"))
                if obj.get("sha256"):
                    _PRECOMPUTED_LABELS[obj["sha256"]] = obj
            except Exception:
                pass
    return _PRECOMPUTED_LABELS


def _run_rapidocr_blocks(img_input):
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        from rapidocr_onnxruntime import RapidOCR
        _OCR_ENGINE = RapidOCR()
    res, _ = _OCR_ENGINE(img_input)
    return res or []


def _filter_blocks(blocks, image_width: int = 1, image_height: int = 1) -> dict:
    identifiers = []
    spec = []
    withheld = {"code8": 0, "pwd6": 0, "hotline": 0, "other_digits": 0}
    seen_keys = set()
    for label, value, cx, cy in ocr_filter.adjacent_label_candidates(blocks, image_width):
        key = (label, value)
        if key not in seen_keys:
            seen_keys.add(key)
            identifiers.append({"label": label, "value": value, "cx": round(cx), "cy": round(cy)})
    for box, text, conf in blocks:
        t = re.sub(r"\s+", "", text or "")
        if not t:
            continue
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        cx, cy = round(sum(xs) / len(xs)), round(sum(ys) / len(ys))
        digits = re.sub(r"\D", "", t)
        if ocr_filter.HOTLINE_RE.search(t):
            withheld["hotline"] += 1
            continue
        cand = ocr_filter.identifier_candidate(t)
        if cand:
            label, value = cand
            if (label, value) not in seen_keys:
                seen_keys.add((label, value))
                identifiers.append({"label": label, "value": value, "cx": cx, "cy": cy})
            continue
        if ocr_filter.CREDENTIAL_LABEL_RE.search(t):
            if len(digits) == 6:
                withheld["pwd6"] += 1
            elif len(digits) >= 7:
                withheld["code8"] += 1
            else:
                withheld["other_digits"] += int(bool(digits))
            continue
        if re.fullmatch(r"\d{7,}", digits):
            withheld["code8"] += 1
            continue
        if re.fullmatch(r"\d{6}", digits):
            withheld["pwd6"] += 1
            continue
        if ocr_filter.SPEC_RE.search(t):
            spec.append(t)
            continue
        if len(digits) >= 6:
            withheld["other_digits"] += 1
    return {"identifiers": identifiers, "spec": spec, "withheld_counts": withheld}


def infer_model_from_spec(spec_lines: list[str]) -> tuple[str | None, int | None]:
    joined = " ".join(spec_lines)
    if not joined:
        return None, None
    has_3set = "三件" in joined or "3件" in joined
    has_8set = "八件" in joined or "8件" in joined
    if "蟹王" in joined or "蟹后" in joined:
        return "蟹卡5000型", 5000
    if "贡品" in joined or (has_8set and "16只" in joined):
        return "蟹卡3000型", 3000
    if "16只" in joined or "8对" in joined:
        if "至尊" in joined or has_3set:
            return "蟹卡2000型", 2000
    if "12只" in joined or "6对" in joined:
        if "至尊" in joined or has_3set:
            return "蟹卡1588型", 1588
        if "极品" in joined:
            return "蟹卡1000型", 1000
    if "10只" in joined or "5对" in joined:
        return "蟹卡888型", 888
    if "8只" in joined or "4对" in joined:
        return "蟹卡500型", 500
    if "6只" in joined or "3对" in joined:
        return "蟹卡398型", 398
    return None, None


def ocr_image_safe(image_path: Path, sha: str = "") -> dict:
    """Secret-free multi-rotation OCR + precomputed label cross-check."""
    if not sha:
        sha = sha256_file(image_path)

    # Start with precomputed safe label cache if available
    pre = _get_precomputed_labels().get(sha)
    ids_map: dict[str, dict] = {}
    spec_lines: list[str] = []
    withheld_counts = {"code8": 0, "pwd6": 0, "hotline": 0, "other_digits": 0}
    rotations_tried: list[int] = []

    if pre:
        for item in pre.get("ids") or []:
            val = str(item.get("value") or "").strip()
            lbl = str(item.get("label") or "ID").strip()
            if val and val not in ids_map:
                ids_map[val] = {"label": lbl, "value": val, "source": "precomputed"}
        for s in pre.get("spec") or []:
            if s and s not in spec_lines:
                spec_lines.append(str(s))

    # Run RapidOCR when precomputed has no ID or no spec (or isn't present)
    need_live_ocr = (not ids_map) or (not spec_lines)
    if need_live_ocr:
        try:
            from PIL import Image
            import numpy as np

            with Image.open(image_path) as im:
                rgb = im.convert("RGB")
                for angle in (0, 90, 270, 180):
                    rotations_tried.append(angle)
                    work = rgb if angle == 0 else rgb.rotate(angle, expand=True)
                    blocks = _run_rapidocr_blocks(np.array(work))
                    parsed = _filter_blocks(blocks, work.width, work.height)
                    for k, v in parsed["withheld_counts"].items():
                        withheld_counts[k] = max(withheld_counts[k], v)
                    for item in parsed["identifiers"]:
                        val = item["value"]
                        if val not in ids_map:
                            ids_map[val] = {"label": item["label"], "value": val, "rotation": angle}
                    for s in parsed["spec"]:
                        if s not in spec_lines:
                            spec_lines.append(s)
                    if ids_map and spec_lines:
                        break
        except ImportError:
            # Split venv fallback (e.g. Hermes /opt/data/.venvs/ocr/bin/python)
            proc = subprocess.run(
                [ledger_env.OCR_PYTHON, str(SCRIPT_DIR / "ocr_card_ids_filtered.py"), str(image_path)],
                capture_output=True,
                text=True,
                timeout=90,
            )
            if proc.returncode == 0:
                parsed = json.loads(proc.stdout)
                for item in parsed.get("identifiers", []):
                    val = item["value"]
                    if val not in ids_map:
                        ids_map[val] = {"label": item["label"], "value": val, "rotation": 0}
                for s in parsed.get("spec", []):
                    t = s.get("t", "") if isinstance(s, dict) else str(s)
                    if t and t not in spec_lines:
                        spec_lines.append(t)
                withheld_counts = parsed.get("withheld_counts", withheld_counts)

    # Normalize ID values: strip leading "ID" if label is ID
    clean_ids: list[dict] = []
    seen_norm = set()
    for item in ids_map.values():
        val = str(item["value"]).strip()
        lbl = str(item["label"]).strip() or "ID"
        if lbl.upper() == "ID" and val.upper().startswith("ID") and len(val) > 2:
            val = val[2:]
        if not val or len(val) < 4 or val in seen_norm:
            continue
        seen_norm.add(val)
        clean_ids.append({"label": lbl, "value": val})

    spec_model, spec_face = infer_model_from_spec(spec_lines)
    return {
        "sha256": sha,
        "identifiers": clean_ids,
        "spec_lines": spec_lines[:16],
        "spec_model": spec_model,
        "spec_face": spec_face,
        "rotations_tried": rotations_tried,
        "withheld_counts": withheld_counts,
    }


# ---------------------------------------------------------------------------
# Cross-store completed-redemption history loader
# ---------------------------------------------------------------------------
def load_completed_redemption_ids() -> set[str]:
    completed: set[str] = set()
    mf_path = ledger_env.manifest_path()
    if mf_path.is_file():
        for row in json.loads(mf_path.read_text(encoding="utf-8")):
            if row.get("pending_event") or row.get("voided") or row.get("redemption_state") == "voided":
                continue
            cid = str(row.get("identifier_value") or row.get("card_id") or "").strip()
            if cid and "待" not in cid:
                completed.add(cid.removeprefix("ID"))

    for path, sheet in (
        (ledger_env.private_workbook("北京路店"), "客户兑换货"),
        (ledger_env.pickup_workbook(), "取货明细"),
    ):
        if not path.is_file():
            continue
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            if sheet not in wb.sheetnames:
                continue
            it = wb[sheet].iter_rows(values_only=True)
            headers = [str(c or "").strip() for c in next(it, [])]
            if "卡片ID" not in headers:
                continue
            id_i = headers.index("卡片ID")
            st_i = headers.index("状态") if "状态" in headers else -1
            for r in it:
                cid = str(r[id_i] or "").strip() if len(r) > id_i else ""
                st = str(r[st_i] or "").strip() if st_i >= 0 and len(r) > st_i else ""
                if not cid or "待" in cid:
                    continue
                if any(bad in st for bad in ("作废", "取消", "部分", "未核销", "待核", "待关联", "重复卡")):
                    continue
                for tok in re.split(r"[、,，;；\s]+", cid):
                    tok = tok.strip().removeprefix("ID")
                    if tok and "待" not in tok:
                        completed.add(tok)
        finally:
            wb.close()
    return completed


def load_member_names(store: str) -> dict[str, str]:
    fp = ledger_env.store_dir(store) / "member_names.json"
    if not fp.is_file():
        return {}
    try:
        return json.loads(fp.read_text(encoding="utf-8"))
    except Exception:
        return {}


# ---------------------------------------------------------------------------
# Excel workbook safe helpers (append-only, table growth, clear red fill)
# ---------------------------------------------------------------------------
def sheet_headers(ws) -> list[str]:
    return [str(c.value or "").strip() for c in ws[1]]


def next_prefixed_id(ws, prefix: str) -> str:
    greatest = 0
    for (val,) in ws.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True):
        m = re.fullmatch(re.escape(prefix) + r"(\d+)", str(val or ""))
        if m:
            greatest = max(greatest, int(m.group(1)))
    return f"{prefix}{greatest + 1:06d}"


def grow_sheet_tables(ws) -> None:
    if ws.max_row < 2:
        return
    ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    for tbl in ws.tables.values():
        tbl.ref = ref
        if tbl.autoFilter:
            tbl.autoFilter.ref = ref
    if ws.auto_filter and ws.auto_filter.ref:
        ws.auto_filter.ref = ref


def append_mapped_row(ws, mapping: dict, *, clear_style: bool = True) -> int:
    headers = sheet_headers(ws)
    row_vals = [mapping.get(h, "") for h in headers]
    ws.append(row_vals)
    row_idx = ws.max_row
    if clear_style:
        for cell in ws[row_idx]:
            cell.fill = CLEAR_FILL
            cell.font = DEFAULT_FONT
    grow_sheet_tables(ws)
    return row_idx


def find_index_row_by_source_key(ws, source_key: str) -> tuple[int | None, dict | None]:
    headers = sheet_headers(ws)
    for row_idx in range(2, ws.max_row + 1):
        val = str(ws.cell(row_idx, 1).value or "")
        if val == source_key:
            return row_idx, {headers[c - 1]: ws.cell(row_idx, c).value for c in range(1, len(headers) + 1)}
    return None, None


def find_chat_row_by_record_id(ws, record_id: str) -> tuple[int | None, dict | None]:
    headers = sheet_headers(ws)
    for row_idx in range(2, ws.max_row + 1):
        val = str(ws.cell(row_idx, 1).value or "")
        if val == record_id:
            return row_idx, {headers[c - 1]: ws.cell(row_idx, c).value for c in range(1, len(headers) + 1)}
    return None, None


def save_workbook_atomic(wb, target_path: Path) -> None:
    tmp = target_path.with_name(f".{target_path.name}.{uuid.uuid4().hex}.tmp")
    try:
        wb.save(tmp)
        with zipfile.ZipFile(tmp) as zf:
            if zf.testzip() is not None:
                raise RuntimeError(f"保存后的工作簿 ZIP 损坏: {target_path.name}")
        os.replace(tmp, target_path)
    finally:
        if tmp.exists():
            tmp.unlink(missing_ok=True)


def write_manifest_atomic(mf_path: Path, data: list[dict]) -> dict:
    active = [row for row in data if not row.get("pending_event")]
    encoded = (json.dumps(data, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
    meta = {
        "sha256": sha256_bytes(encoded),
        "row_count": len(data),
        "active_row_count": len(active),
        "stores": dict(Counter(str(row.get("store") or "") for row in active)),
    }
    meta_bytes = (json.dumps(meta, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
    tmp_mf = mf_path.with_name(f".{mf_path.name}.{uuid.uuid4().hex}.tmp")
    tmp_meta = mf_path.with_name(f".{mf_path.stem}.meta.{uuid.uuid4().hex}.tmp")
    try:
        tmp_mf.write_bytes(encoded)
        os.replace(tmp_mf, mf_path)
        tmp_meta.write_bytes(meta_bytes)
        os.replace(tmp_meta, mf_path.with_suffix(".meta.json"))
    finally:
        for t in (tmp_mf, tmp_meta):
            if t.exists():
                t.unlink(missing_ok=True)
    return meta


def upsert_inbox_posted(
    inbox_conn: sqlite3.Connection,
    *,
    parsed: dict,
    record_id: str,
    transaction_id: str,
    images: list[dict],
) -> str:
    """Ensure inbound_messages row exists in POSTED state with valid payload_hash; return payload_hash."""
    source_key = parsed["source_key"]
    existing = inbox_conn.execute(
        "SELECT * FROM inbound_messages WHERE source_key = ?", (source_key,)
    ).fetchone()
    ts_now = datetime.now(TZ).strftime("%Y-%m-%d %H:%M:%S")

    if existing is not None:
        # Preserve stored event_time/attachments_json if compatible so existing hash stays valid
        stored_att = json.loads(existing["attachments_json"] or "[]")
        ev_time = existing["event_time"] or parsed["event_time"]
        mtype = existing["message_type"] or parsed["message_type"]
        txt = existing["text"] if existing["text"] else parsed["text"]
        p_hash = bi._payload_hash({
            "platform": parsed["platform"],
            "chat_id": parsed["chat_id"],
            "message_id": parsed["message_id"],
            "sender_id": parsed["sender_id"],
            "event_time": ev_time,
            "message_type": mtype,
            "text": txt,
            "reply_to_id": parsed["reply_to_id"],
            "attachments": stored_att,
        })
        inbox_conn.execute(
            """UPDATE inbound_messages
               SET sender_id=?, event_time=?, message_type=?, text=?, reply_to_id=?,
                   payload_hash=?, state='POSTED', record_id=?, transaction_id=?,
                   lease_until='', lease_token='', last_error='', updated_at=?
               WHERE source_key=?""",
            (
                parsed["sender_id"], ev_time, mtype, txt, parsed["reply_to_id"],
                p_hash, record_id, transaction_id, ts_now, source_key,
            ),
        )
    else:
        p_hash = bi._payload_hash({
            "platform": parsed["platform"],
            "chat_id": parsed["chat_id"],
            "message_id": parsed["message_id"],
            "sender_id": parsed["sender_id"],
            "event_time": parsed["event_time"],
            "message_type": parsed["message_type"],
            "text": parsed["text"],
            "reply_to_id": parsed["reply_to_id"],
            "attachments": [],
        })
        inbox_conn.execute(
            """INSERT INTO inbound_messages (
                 source_key, platform, chat_id, message_id, sender_id,
                 event_time, received_at, message_type, text, reply_to_id,
                 batch_id, attachments_json, payload_hash, state, attempt_count,
                 lease_until, lease_token, record_id, transaction_id, last_error,
                 updated_at, media_count, log_source
               ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,'POSTED',1,'','',?,?, '', ?, ?, 'book_intake')""",
            (
                source_key, parsed["platform"], parsed["chat_id"], parsed["message_id"],
                parsed["sender_id"], parsed["event_time"], ts_now, parsed["message_type"],
                parsed["text"], parsed["reply_to_id"], "", "[]", p_hash,
                record_id, transaction_id, ts_now, len(images),
            ),
        )

    for ordinal, im in enumerate(images, start=1):
        inbox_conn.execute(
            """INSERT OR REPLACE INTO inbound_attachments
               (source_key, ordinal, attachment_id, file_key, sha256, local_path)
               VALUES (?,?,?,?,?,?)""",
            (source_key, ordinal, "", im.get("image_key", ""), im.get("sha256", ""), ledger_env.canonical_ledger_path(im.get("original_path", ""))),
        )
    return p_hash


# ---------------------------------------------------------------------------
# Core business processors (used by both single CLI and batch mode!)
# ---------------------------------------------------------------------------
def parse_declared_model_and_type(text: str) -> tuple[str | None, int | None, str]:
    """Extract explicitly declared model, face value, and instrument_type from text."""
    is_voucher = "券" in text or "礼券" in text
    m = re.search(r"(\d{3,4})型", text)
    if m:
        face = int(m.group(1))
        if is_voucher:
            return f"礼券{face}型", face, "纸质礼券"
        return f"蟹卡{face}型", face, "蟹卡"
    return (None, None, "纸质礼券" if is_voucher else "蟹卡")


def detect_topup(text: str, explicit_amount: float | None = None, explicit_payment: str = "") -> tuple[float | None, str]:
    if explicit_amount is not None:
        return explicit_amount, explicit_payment or "微扫"
    m = TOPUP_RE.search(text)
    if m:
        pay = (m.group(1) or "微扫").strip()
        amt = float(m.group(2))
        return amt, pay
    return None, ""


def _parse_qty_token(tok: str | None) -> int:
    if not tok:
        return 1
    return int(tok) if tok.isdigit() else CN_QTY_MAP.get(tok, 1)


def estimate_exchange_target_value(text: str) -> float | None:
    """Estimate target non-card product value when exchanging a card for higher-priced goods without stated receipt."""
    s = str(text or "")
    # Ignore mixed partial crab swaps like "500型即食海参2袋 至尊蟹4只" (not a pure higher-value upgrade)
    if re.search(r"(?:至尊|极品|精品|上品)?蟹\s*\d+\s*只", s):
        return None
    # Strip any paid top-up clause first so receipt digits aren't misread as target value
    cleaned = TOPUP_RE.sub("", s)
    # 1. Explicit price on exchanged target: e.g. "换1138元海参" / "换价值1138元的海参"
    m_exp = re.search(
        r"(?:换|兑)[^，。；\n]{0,16}?(?:价值)?\s*(?<!实收)(?<!收款)(?<!微扫)(?<!微信)(?<!支付宝)(?<!现金)(\d+(?:\.\d+)?)\s*元",
        cleaned,
    )
    if m_exp:
        return float(m_exp.group(1))
    # 2. Priced non-card SKU(s) with <N>型 after 换/兑: e.g. "换2980型干海参1盒" or "换598型即食海参2袋"
    if "换" in cleaned or "兑" in cleaned:
        after_swap = re.split(r"[换兑]", cleaned, maxsplit=1)[1]
        priced_hits = re.findall(
            r"(\d{3,4})型\s*(?:即食海参|干海参|海参|燕窝粥|礼盒)\s*(?:[×xX*]?\s*(\d+|[一二两三四五六七八九十]))?\s*(?:袋|盒|箱|份)?",
            after_swap,
        )
        if priced_hits:
            return float(sum(float(price) * _parse_qty_token(qty) for price, qty in priced_hits))
        # 3. Standard non-card SKUs without explicit <N>型
        total = 0.0
        for sku, unit_price in STD_NONCARD_UNIT_PRICE.items():
            for qty_tok in re.findall(rf"{sku}\s*(?:[×xX*]?\s*(\d+|[一二两三四五六七八九十]))\s*(?:袋|盒|箱|份)", after_swap):
                total += unit_price * _parse_qty_token(qty_tok)
        if total > 0:
            return total
    return None


class StoreSession:
    """Holds one store's staged workbooks + SQLite Inbox + shared manifest in memory for atomic commit."""

    def __init__(self, store: str, manifest_data: list[dict], completed_ids: set[str]):
        self.store = store
        self.store_dir = ledger_env.store_dir(store)
        self.priv_path = ledger_env.private_workbook(store)
        self.pk_path = ledger_env.pickup_workbook() if store == "中环店" else None
        self.inbox_path = self.store_dir / "bookkeeping_inbox.sqlite3"
        self.member_names = load_member_names(store)
        self.manifest_data = manifest_data
        self.completed_ids = completed_ids
        self.wb = None
        self.pk_wb = None
        self.inbox_tmp: Path | None = None
        self.inbox_conn: sqlite3.Connection | None = None
        self.dirty_wb = False
        self.dirty_pk = False
        self.dirty_manifest = False

    def __enter__(self) -> "StoreSession":
        self.wb = load_workbook(self.priv_path)
        if self.pk_path is not None:
            self.pk_wb = load_workbook(self.pk_path)
        stage_dir = ledger_env.PRIVATE_DATA_DIR / "tmp"
        stage_dir.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(prefix=".intake_inbox_", suffix=".sqlite3", dir=stage_dir)
        os.close(fd)
        self.inbox_tmp = Path(tmp_name)
        shutil.copyfile(self.inbox_path, self.inbox_tmp)
        self.inbox_conn = sqlite3.connect(str(self.inbox_tmp), timeout=30)
        self.inbox_conn.row_factory = sqlite3.Row
        self.inbox_conn.execute("PRAGMA journal_mode = DELETE")
        self.inbox_conn.execute("PRAGMA foreign_keys = ON")
        return self

    def commit(self) -> None:
        if self.dirty_wb:
            save_workbook_atomic(self.wb, self.priv_path)
        if self.dirty_pk and self.pk_wb is not None and self.pk_path is not None:
            save_workbook_atomic(self.pk_wb, self.pk_path)
        if self.inbox_conn is not None and self.inbox_tmp is not None:
            self.inbox_conn.commit()
            self.inbox_conn.close()
            self.inbox_conn = None
            tmp_smb = self.inbox_path.with_name(f".{self.inbox_path.name}.{uuid.uuid4().hex}.tmp")
            try:
                shutil.copyfile(self.inbox_tmp, tmp_smb)
                os.replace(tmp_smb, self.inbox_path)
            finally:
                if tmp_smb.exists():
                    tmp_smb.unlink(missing_ok=True)

    def __exit__(self, exc_type, exc, tb) -> None:
        if self.wb is not None:
            self.wb.close()
        if self.pk_wb is not None:
            self.pk_wb.close()
        if self.inbox_conn is not None:
            self.inbox_conn.close()
        if self.inbox_tmp is not None:
            self.inbox_tmp.unlink(missing_ok=True)

    def sender_name(self, sender_id: str) -> str:
        return self.member_names.get(sender_id, "")

    def assert_store_isolation(
        self,
        parsed: dict,
        images: list[dict],
        linked_image_msgs: list[tuple[dict, list[dict]]] | None = None,
    ) -> None:
        expected_chat = ledger_env.CHAT_IDS[self.store]
        if parsed.get("chat_id") != expected_chat:
            raise ValueError(
                f"门店隔离拦截：{self.store} 仅允许写入群 {expected_chat}，收到 {parsed.get('chat_id')}"
            )
        img_root = (self.store_dir / "图片凭证").resolve()
        for im in images:
            p = Path(im["original_path"]).resolve()
            if not p.is_relative_to(img_root):
                raise ValueError(f"门店隔离拦截：图片路径不在 {self.store} 图片凭证目录内: {p.name}")
        for img_parsed, img_files in linked_image_msgs or []:
            if img_parsed.get("chat_id") != expected_chat:
                raise ValueError(
                    f"门店隔离拦截：禁止跨群配对图片（目标群 {expected_chat}，图片群 {img_parsed.get('chat_id')}）"
                )
            for im in img_files:
                p = Path(im["original_path"]).resolve()
                if not p.is_relative_to(img_root):
                    raise ValueError(f"门店隔离拦截：配对图片不在 {self.store} 图片凭证目录内: {p.name}")

    def process_evidence(self, parsed: dict, images: list[dict], *, extra_note: str = "", ocr_cache: dict | None = None) -> dict:
        self.assert_store_isolation(parsed, images)
        ws_idx = self.wb["消息索引"]
        ws_chat = self.wb["群聊记录"]
        ws_aud = self.wb["修改日志"]

        _, existing = find_index_row_by_source_key(ws_idx, parsed["source_key"])
        if existing is not None:
            upsert_inbox_posted(
                self.inbox_conn,
                parsed=parsed,
                record_id=str(existing.get("记录号") or ""),
                transaction_id=str(existing.get("流水号") or ""),
                images=images,
            )
            return {
                "ok": True,
                "duplicate": True,
                "op": "evidence",
                "store": self.store,
                "message_id": parsed["message_id"],
                "record_id": str(existing.get("记录号") or ""),
            }

        ocr_notes = []
        detected_ids = []
        for im in images:
            res = (ocr_cache or {}).get(im["sha256"]) or ocr_image_safe(Path(im["original_path"]), im["sha256"])
            if ocr_cache is not None:
                ocr_cache[im["sha256"]] = res
            ids_str = "、".join(x["value"] for x in res["identifiers"])
            detected_ids.extend(x["value"] for x in res["identifiers"])
            already = [x for x in detected_ids if x in self.completed_ids]
            part = f"安全OCR卡号：{ids_str or '未检出'}"
            if res.get("spec_model"):
                part += f"（卡面规格推断：{res['spec_model']}）"
            if already:
                part += f"；跨店已核销历史命中：{'、'.join(dict.fromkeys(already))}"
            ocr_notes.append(part)

        att_str = "；".join(ledger_env.canonical_ledger_path(im["original_path"]) for im in images)
        locator = att_str if att_str else "无（本条未关联原始图片）"
        raw_content = f"{parsed['text']}\n原始图片：{locator}" if parsed["text"] else f"原始图片：{locator}"
        note_parts = [p for p in [extra_note, "；".join(ocr_notes), "纯证据存证（不新增流水、流转或库存变动）"] if p]
        note = "；".join(note_parts)

        record_id = next_prefixed_id(ws_chat, "MSG-")
        p_hash = upsert_inbox_posted(
            self.inbox_conn, parsed=parsed, record_id=record_id, transaction_id="", images=images
        )
        append_mapped_row(ws_chat, {
            "记录号": record_id,
            "北京时间": parsed["minute"],
            "发言人": self.sender_name(parsed["sender_id"]),
            "飞书用户ID": parsed["sender_id"],
            "消息类型": parsed["message_type"] or ("image" if images else "text"),
            "原始内容": raw_content,
            "图片/附件": att_str,
            "处理结果": "已存证（证据，不新增交易）",
            "关联流水号": "",
            "备注": note,
        })
        append_mapped_row(ws_idx, {
            "来源键": parsed["source_key"],
            "平台": parsed["platform"],
            "群ID": parsed["chat_id"],
            "消息ID": parsed["message_id"],
            "回复消息ID": parsed["reply_to_id"],
            "附件元数据": "[]",
            "记录号": record_id,
            "流水号": "",
            "批次号": "",
            "状态": "POSTED",
            "内容哈希": p_hash,
            "创建时间": parsed["minute"],
            "备注": note[:200],
        })
        aud_id = next_prefixed_id(ws_aud, "AUD-")
        append_mapped_row(ws_aud, {
            "操作号": aud_id,
            "北京时间": now_minute(),
            "操作人ID": parsed["sender_id"],
            "操作": "存证追加",
            "工作表": "群聊记录/消息索引",
            "目标记录": record_id,
            "字段": "",
            "原值": "",
            "新值": "已存证",
            "备注": note[:180],
        })
        self.dirty_wb = True
        return {
            "ok": True,
            "duplicate": False,
            "op": "evidence",
            "store": self.store,
            "message_id": parsed["message_id"],
            "record_id": record_id,
            "detected_ids": list(dict.fromkeys(detected_ids)),
        }

    def process_pickup(
        self,
        parsed: dict,
        own_images: list[dict],
        *,
        linked_image_msgs: list[tuple[dict, list[dict]]] | None = None,
        force_partial: bool = False,
        explicit_topup_amount: float | None = None,
        explicit_topup_payment: str = "",
        explicit_pending_topup: float | None = None,
        ocr_cache: dict | None = None,
    ) -> dict:
        self.assert_store_isolation(parsed, own_images, linked_image_msgs)
        ws_idx = self.wb["消息索引"]
        ws_chat = self.wb["群聊记录"]
        ws_led = self.wb["账目明细"]
        ws_flow = self.wb["卡片流转"]
        ws_aud = self.wb["修改日志"]

        _, existing = find_index_row_by_source_key(ws_idx, parsed["source_key"])
        if existing is not None:
            upsert_inbox_posted(
                self.inbox_conn,
                parsed=parsed,
                record_id=str(existing.get("记录号") or ""),
                transaction_id=str(existing.get("流水号") or ""),
                images=own_images,
            )
            return {
                "ok": True,
                "duplicate": True,
                "op": "pickup",
                "store": self.store,
                "message_id": parsed["message_id"],
                "record_id": str(existing.get("记录号") or ""),
                "transaction_id": str(existing.get("流水号") or ""),
            }

        linked_image_msgs = linked_image_msgs or []
        all_images: list[dict] = list(own_images)
        for _, imgs in linked_image_msgs:
            all_images.extend(imgs)

        text = parsed["text"]
        is_partial = force_partial or bool(PARTIAL_RE.search(text))
        topup_amt, topup_pay = detect_topup(text, explicit_topup_amount, explicit_topup_payment)
        decl_model, decl_face, decl_kind = parse_declared_model_and_type(text)
        is_cross_brand = "澄莲" in text or "非蟹庄园" in text

        # Run secret-free OCR across all bound images to enumerate physical card slots
        slots: list[dict] = []
        ocr_summary_parts: list[str] = []
        for im in all_images:
            res = (ocr_cache or {}).get(im["sha256"]) or ocr_image_safe(Path(im["original_path"]), im["sha256"])
            if ocr_cache is not None:
                ocr_cache[im["sha256"]] = res
            ids = res["identifiers"]
            spec_model = res["spec_model"]
            spec_face = res["spec_face"]
            ocr_summary_parts.append(
                f"{Path(im['original_path']).name}:ids={[x['value'] for x in ids]},spec={spec_model or '未定'}"
            )
            if ids:
                for id_item in ids:
                    val = id_item["value"]
                    lbl = id_item["label"]
                    if decl_kind == "纸质礼券":
                        model = decl_model or "礼券"
                        face = decl_face or spec_face
                        kind = "纸质礼券"
                    else:
                        model = decl_model or spec_model or "待核"
                        face = decl_face or spec_face
                        kind = "蟹卡"
                    spec_conflict = bool(decl_face and spec_face and decl_face != spec_face)
                    slots.append({
                        "identifier_label": lbl,
                        "identifier_value": val,
                        "model": model,
                        "face": face,
                        "instrument_type": kind,
                        "quantity": 1,
                        "original_path": ledger_env.canonical_ledger_path(im["original_path"]),
                        "sha256": im["sha256"],
                        "evidence_message_id": im["message_id"],
                        "image_key": im.get("image_key", ""),
                        "spec_conflict": spec_conflict,
                    })
            else:
                model = decl_model or spec_model or "待核"
                face = decl_face or spec_face
                slots.append({
                    "identifier_label": "",
                    "identifier_value": "",
                    "model": model,
                    "face": face,
                    "instrument_type": decl_kind if decl_model else "待核",
                    "quantity": 1,
                    "original_path": ledger_env.canonical_ledger_path(im["original_path"]),
                    "sha256": im["sha256"],
                    "evidence_message_id": im["message_id"],
                    "image_key": im.get("image_key", ""),
                    "spec_conflict": False,
                })

        if not slots:
            slots.append({
                "identifier_label": "",
                "identifier_value": "",
                "model": decl_model or "待核",
                "face": decl_face,
                "instrument_type": decl_kind if decl_model else "待核",
                "quantity": None,
                "original_path": "",
                "sha256": "",
                "evidence_message_id": "",
                "image_key": "",
                "spec_conflict": False,
            })

        # Deduplicate exact same card ID across multiple images of same message
        dedup_slots: list[dict] = []
        seen_slot_ids: set[str] = set()
        for sl in slots:
            cid = sl["identifier_value"]
            if cid and cid in seen_slot_ids:
                continue
            if cid:
                seen_slot_ids.add(cid)
            dedup_slots.append(sl)
        slots = dedup_slots

        # Evaluate lifecycle state per slot
        for idx, sl in enumerate(slots, start=1):
            sl["slot"] = idx
            cid = sl["identifier_value"]
            reasons: list[str] = []
            if not sl["original_path"]:
                reasons.append("missing_image")
            if not cid:
                reasons.append("identifier_unverified")
            if sl["quantity"] is None:
                reasons.append("quantity_unverified")
            if not sl["face"] or sl["model"] == "待核" or sl["spec_conflict"] or is_cross_brand:
                reasons.append("model_unverified")

            if cid and cid in self.completed_ids:
                sl["state"] = "conflict"
                reasons.append("history_conflict")
            elif is_partial:
                sl["state"] = "partial"
            elif reasons:
                sl["state"] = "pending"
            else:
                sl["state"] = "complete"
                self.completed_ids.add(cid)
            sl["pending_reasons"] = sorted(set(reasons))
            sl["evidence_state"] = "verified" if (cid and sl["original_path"] and not (set(reasons) - {"history_conflict"})) else "pending"

        # Allocate primary IDs with strict store prefix assertion
        tx_prefix = "BJ-TXN-" if self.store == "北京路店" else "ZH-TXN-"
        txn_id = next_prefixed_id(ws_led, tx_prefix)
        assert txn_id.startswith(tx_prefix), (self.store, txn_id)
        sender_name = self.sender_name(parsed["sender_id"])

        # Handle linked adjacent image messages (either newly append or link existing unlinked MSG-*)
        linked_img_record_ids: list[str] = []
        for img_parsed, img_files in linked_image_msgs:
            idx_row_num, existing_img = find_index_row_by_source_key(ws_idx, img_parsed["source_key"])
            if existing_img is not None:
                img_rec_id = str(existing_img.get("记录号") or "")
                linked_img_record_ids.append(img_rec_id)
                chat_row_num, chat_row = find_chat_row_by_record_id(ws_chat, img_rec_id)
                chat_headers = sheet_headers(ws_chat)
                idx_headers = sheet_headers(ws_idx)
                if chat_row_num and not str(chat_row.get("关联流水号") or "").strip():
                    col_link = chat_headers.index("关联流水号") + 1
                    ws_chat.cell(chat_row_num, col_link, txn_id)
                    if idx_row_num and "流水号" in idx_headers:
                        ws_idx.cell(idx_row_num, idx_headers.index("流水号") + 1, txn_id)
                    upsert_inbox_posted(
                        self.inbox_conn,
                        parsed=img_parsed,
                        record_id=img_rec_id,
                        transaction_id=txn_id,
                        images=img_files,
                    )
                    aud_id = next_prefixed_id(ws_aud, "AUD-")
                    append_mapped_row(ws_aud, {
                        "操作号": aud_id,
                        "北京时间": now_minute(),
                        "操作人ID": parsed["sender_id"],
                        "操作": "补关联",
                        "工作表": "群聊记录/消息索引",
                        "目标记录": img_rec_id,
                        "字段": "关联流水号",
                        "原值": "",
                        "新值": txn_id,
                        "备注": "同发言人2分钟内相邻图文自动配对关联",
                    })
            else:
                img_rec_id = next_prefixed_id(ws_chat, "MSG-")
                linked_img_record_ids.append(img_rec_id)
                att_str = "；".join(ledger_env.canonical_ledger_path(im["original_path"]) for im in img_files)
                p_hash_img = upsert_inbox_posted(
                    self.inbox_conn,
                    parsed=img_parsed,
                    record_id=img_rec_id,
                    transaction_id=txn_id,
                    images=img_files,
                )
                append_mapped_row(ws_chat, {
                    "记录号": img_rec_id,
                    "北京时间": img_parsed["minute"],
                    "发言人": self.sender_name(img_parsed["sender_id"]),
                    "飞书用户ID": img_parsed["sender_id"],
                    "消息类型": img_parsed["message_type"] or "image",
                    "原始内容": f"原始图片：{att_str}" if att_str else "原始图片：无（本条未关联原始图片）",
                    "图片/附件": att_str,
                    "处理结果": "已记录（已关联同批提货）",
                    "关联流水号": txn_id,
                    "备注": f"同发言人相邻图文自动配对，关联流水：{txn_id}",
                })
                append_mapped_row(ws_idx, {
                    "来源键": img_parsed["source_key"],
                    "平台": img_parsed["platform"],
                    "群ID": img_parsed["chat_id"],
                    "消息ID": img_parsed["message_id"],
                    "回复消息ID": img_parsed["reply_to_id"],
                    "附件元数据": "[]",
                    "记录号": img_rec_id,
                    "流水号": txn_id,
                    "批次号": "",
                    "状态": "POSTED",
                    "内容哈希": p_hash_img,
                    "创建时间": img_parsed["minute"],
                    "备注": f"相邻图文配对至{txn_id}",
                })

        # Append primary business text / post message
        record_id = next_prefixed_id(ws_chat, "MSG-")
        all_att_str = "；".join(dict.fromkeys(ledger_env.canonical_ledger_path(im["original_path"]) for im in all_images if im.get("original_path")))
        own_att_str = "；".join(dict.fromkeys(ledger_env.canonical_ledger_path(im["original_path"]) for im in own_images if im.get("original_path")))
        chat_locator = own_att_str if own_att_str else (f"{all_att_str}（关联相邻图片{'/'.join(linked_img_record_ids)}）" if all_att_str else "无（本条未关联原始图片）")
        raw_chat_content = f"{text}\n原始图片：{chat_locator}"

        card_ids_joined = "、".join(sl["identifier_value"] for sl in slots if sl["identifier_value"]) or "卡片ID待补"
        card_total_face = sum(float(sl["face"]) for sl in slots if isinstance(sl.get("face"), (int, float)))
        target_val = estimate_exchange_target_value(text) if topup_amt is None else None
        pending_diff: float | None = None
        if topup_amt is None:
            if explicit_pending_topup is not None:
                pending_diff = float(explicit_pending_topup)
            elif target_val is not None and card_total_face > 0 and target_val > card_total_face:
                pending_diff = round(target_val - card_total_face, 2)

        img_link_note = f"关联原图消息：{'、'.join(linked_img_record_ids)}；" if linked_img_record_ids else ""
        if topup_amt is not None:
            direction = "收入"
            item_title = f"客户提货补差价：{text.replace(chr(10), ' ')}"
            amount_val = float(topup_amt)
            payment_val = topup_pay
            led_status = "已确认"
            led_note = f"{img_link_note}提货换购补差已实收，原卡核销（不计可售库存出库）"
        elif pending_diff is not None:
            direction = "收入"
            item_title = f"客户提货换购补差（待确认）：{text.replace(chr(10), ' ')}"
            amount_val = None
            payment_val = ""
            led_status = "待确认"
            total_target = round(card_total_face + pending_diff, 2)
            led_note = (
                f"{img_link_note}卡面值合计{card_total_face:g}元换购价值{total_target:g}元产品，"
                f"应补差价{pending_diff:g}元待确认是否实收；原卡已核销（不计可售库存出库）"
            )
        else:
            direction = "待确认"
            prefix_label = "客户部分提货/兑换：" if is_partial else "客户提货/兑换："
            item_title = prefix_label + text.replace("\n", " ")
            amount_val = 0
            payment_val = "无现金流（提货/兑换）"
            led_status = "已确认"
            led_note = f"{img_link_note}提货业务自动核验入账（不计可售库存出库）"
        if is_cross_brand:
            led_note += "；跨品牌/门店适用性待核"

        led_row_idx = append_mapped_row(ws_led, {
            "流水号": txn_id,
            "北京时间": parsed["minute"],
            "收支类型": direction,
            "项目": item_title,
            "客户": "",
            "金额": amount_val,
            "支付方式": payment_val,
            "经手人": sender_name,
            "飞书用户ID": parsed["sender_id"],
            "来源记录号": record_id,
            "状态": led_status,
            "备注": led_note,
            "卡片ID": card_ids_joined,
        })
        ws_led.cell(led_row_idx, 6).number_format = "¥#,##0.00"

        p_hash = upsert_inbox_posted(
            self.inbox_conn, parsed=parsed, record_id=record_id, transaction_id=txn_id, images=own_images
        )
        append_mapped_row(ws_chat, {
            "记录号": record_id,
            "北京时间": parsed["minute"],
            "发言人": sender_name,
            "飞书用户ID": parsed["sender_id"],
            "消息类型": parsed["message_type"] or "text",
            "原始内容": raw_chat_content,
            "图片/附件": all_att_str,
            "处理结果": "已记录",
            "关联流水号": txn_id,
            "备注": led_note,
        })
        append_mapped_row(ws_idx, {
            "来源键": parsed["source_key"],
            "平台": parsed["platform"],
            "群ID": parsed["chat_id"],
            "消息ID": parsed["message_id"],
            "回复消息ID": parsed["reply_to_id"],
            "附件元数据": "[]",
            "记录号": record_id,
            "流水号": txn_id,
            "批次号": "",
            "状态": "POSTED",
            "内容哈希": p_hash,
            "创建时间": parsed["minute"],
            "备注": led_note[:200],
        })

        pickup_ids: list[str] = []
        flow_ids: list[str] = []

        if self.store == "北京路店":
            ws_red = self.wb["客户兑换货"]
            for sl in slots:
                pid = next_prefixed_id(ws_red, "REDEEM-")
                pickup_ids.append(pid)
                disp_id = sl["identifier_value"] or ("卡片ID待关联（1张）" if sl["quantity"] == 1 else "卡片ID待关联（数量待核）")
                status_text = STATUS_MAP[sl["state"]]
                if is_cross_brand:
                    status_text += "（跨品牌/门店适用性待核）"
                slot_note_text = (
                    f"来源：{record_id}；流水：{txn_id}"
                    + (f"；关联图记录：{'、'.join(linked_img_record_ids)}" if linked_img_record_ids else "")
                    + f"；凭证类型：{sl['instrument_type']}；编号标签：{sl['identifier_label'] or '无'}"
                    + f"；卡片ID：{disp_id}；{status_text}；不新增销售、不新增出卡、不重复扣库存"
                )
                append_mapped_row(ws_red, {
                    "兑换记录号": pid,
                    "北京时间": parsed["minute"],
                    "来源记录号": record_id,
                    "客户/兑换人": "",
                    "卡片型号": sl["model"],
                    "卡片ID": disp_id,
                    "提货编码": "[REDACTED]",
                    "兑换内容": text.replace("\n", " "),
                    "数量": sl["quantity"] if sl["quantity"] is not None else "",
                    "卡片价值": sl["face"] if sl["face"] is not None else "",
                    "收入金额": float(topup_amt) if (topup_amt is not None and sl["slot"] == 1) else 0,
                    "状态": status_text,
                    "经手人": sender_name,
                    "备注": slot_note_text,
                })
                fid = next_prefixed_id(ws_flow, "FLOW-")
                flow_ids.append(fid)
                append_mapped_row(ws_flow, {
                    "关系编号": fid,
                    "母记录号": record_id,
                    "子记录号": pid,
                    "来源图片": sl["original_path"],
                    "流转方向": "客户提货/兑换（非卡片流转，不计库存）",
                    "门店": self.store,
                    "卡片数量": sl["quantity"] if sl["quantity"] is not None else "",
                    "关系状态": status_text,
                    "说明": slot_note_text + f"；取货记录：{pid}",
                })
        else:
            # 中环店: write 取货账本.xlsx (取货记录 / 取货明细 / 取货凭证) + main 卡片流转 (子记录号 = ZH-TXN-*)
            ws_rec = self.pk_wb["取货记录"]
            ws_det = self.pk_wb["取货明细"]
            ws_cert = self.pk_wb["取货凭证"]
            ws_pk_aud = self.pk_wb["修改日志"]
            pk_rid = next_prefixed_id(ws_rec, "MSG-")
            for sl in slots:
                pid = next_prefixed_id(ws_det, "PK-")
                pickup_ids.append(pid)
                cid = next_prefixed_id(ws_cert, "PKC-")
                disp_id = sl["identifier_value"] or ("卡片ID待关联（1张）" if sl["quantity"] == 1 else "卡片ID待关联（数量待核）")
                status_text = STATUS_MAP[sl["state"]]
                if is_cross_brand:
                    status_text += "（跨品牌/门店适用性待核）"
                slot_note_text = (
                    f"来源：{record_id}；流水：{txn_id}；凭证类型：{sl['instrument_type']}"
                    + f"；编号标签：{sl['identifier_label'] or '无'}；卡片ID：{disp_id}；{status_text}"
                    + "；不新增销售、不新增出卡、不重复扣库存"
                )
                append_mapped_row(ws_det, {
                    "取货号": pid,
                    "北京时间": parsed["minute"],
                    "卡型号": sl["model"],
                    "卡片价值": sl["face"] if sl["face"] is not None else "",
                    "卡片ID": disp_id,
                    "提货编码": "[REDACTED]",
                    "提货密码": "[REDACTED]",
                    "经手人": sender_name,
                    "飞书用户ID": parsed["sender_id"],
                    "来源记录号": pk_rid,
                    "状态": status_text,
                    "备注": slot_note_text,
                })
                append_mapped_row(ws_cert, {
                    "凭证号": cid,
                    "关联取货号": pid,
                    "卡片ID": disp_id,
                    "提货编码": "[REDACTED]",
                    "提货密码": "[REDACTED]",
                    "卡型号": sl["model"],
                    "卡片价值": sl["face"] if sl["face"] is not None else "",
                    "飞书消息ID": parsed["message_id"],
                    "图片file_key": sl.get("image_key", ""),
                    "本地图片路径": sl["original_path"],
                    "飞书下载URL": "",
                    "备注": slot_note_text,
                })
                fid = next_prefixed_id(ws_flow, "FLOW-")
                flow_ids.append(fid)
                append_mapped_row(ws_flow, {
                    "关系编号": fid,
                    "母记录号": record_id,
                    "子记录号": txn_id,
                    "来源图片": sl["original_path"],
                    "流转方向": "客户提货/兑换（非卡片流转，不计库存）",
                    "门店": self.store,
                    "卡片数量": sl["quantity"] if sl["quantity"] is not None else "",
                    "关系状态": status_text,
                    "说明": slot_note_text + f"；取货记录：{pid}",
                })
            append_mapped_row(ws_rec, {
                "记录号": pk_rid,
                "北京时间": parsed["minute"],
                "发言人": sender_name,
                "飞书用户ID": parsed["sender_id"],
                "消息类型": parsed["message_type"] or "post",
                "原始内容": text,
                "图片/附件": all_att_str,
                "处理结果": "已登记；逐卡状态见明细",
                "关联取货号": "、".join(pickup_ids),
                "备注": f"主账来源：{record_id}；流水：{txn_id}",
            })
            pk_aud_id = next_prefixed_id(ws_pk_aud, "AUD-")
            append_mapped_row(ws_pk_aud, {
                "操作号": pk_aud_id,
                "北京时间": now_minute(),
                "操作人ID": parsed["sender_id"],
                "操作": "追加",
                "工作表": "取货记录/取货明细/取货凭证",
                "目标记录": "、".join([pk_rid, *pickup_ids]),
                "字段": "",
                "原值": "",
                "新值": "已追加",
                "备注": f"book_intake 补录/入账，主账：{record_id}/{txn_id}",
            })
            self.dirty_pk = True

        # Append manifest rows
        for sl, pid in zip(slots, pickup_ids):
            pending_flag = sl["state"] != "complete"
            entry = {
                "store": self.store,
                "record": pid,
                "slot": sl["slot"],
                "time": parsed["minute"],
                "face": sl["face"],
                "card_id": sl["identifier_value"],
                "instrument_type": sl["instrument_type"],
                "identifier_label": sl["identifier_label"],
                "identifier_value": sl["identifier_value"],
                "original_path": sl["original_path"],
                "original_file": Path(sl["original_path"]).name if sl["original_path"] else "",
                "card_image_path": "",
                "card_image_file": "",
                "original": sl["original_path"],
                "sha256": sl["sha256"],
                "crop_sha256": "",
                "pending_event": pending_flag,
                "status": STATUS_MAP[sl["state"]],
                "redemption_state": sl["state"],
                "evidence_state": sl["evidence_state"],
                "quantity": sl["quantity"],
                "source_record": record_id,
                "transaction_id": txn_id,
                "split": "已核验" if sl["evidence_state"] == "verified" else "待核",
            }
            if sl["pending_reasons"]:
                entry["pending_reasons"] = sl["pending_reasons"]
            self.manifest_data.append(entry)
            self.dirty_manifest = True

        # Main workbook audit row
        aud_id = next_prefixed_id(ws_aud, "AUD-")
        append_mapped_row(ws_aud, {
            "操作号": aud_id,
            "北京时间": now_minute(),
            "操作人ID": parsed["sender_id"],
            "操作": "提货入账",
            "工作表": "群聊记录/消息索引/账目明细/卡片流转" + ("/客户兑换货" if self.store == "北京路店" else ""),
            "目标记录": "、".join([record_id, txn_id, *pickup_ids, *flow_ids]),
            "字段": "",
            "原值": "",
            "新值": "已入账",
            "备注": f"book_intake 自动核验入账（状态={[sl['state'] for sl in slots]}）",
        })
        self.dirty_wb = True
        return {
            "ok": True,
            "duplicate": False,
            "op": "pickup",
            "store": self.store,
            "message_id": parsed["message_id"],
            "record_id": record_id,
            "transaction_id": txn_id,
            "pickup_ids": pickup_ids,
            "flow_ids": flow_ids,
            "linked_image_records": linked_img_record_ids,
            "states": [sl["state"] for sl in slots],
            "card_ids": [sl["identifier_value"] or "待核" for sl in slots],
            "topup_amount": topup_amt,
            "pending_topup": pending_diff,
        }


# ---------------------------------------------------------------------------
# Derived pipeline finalization
# ---------------------------------------------------------------------------
def run_finalize(store_scope: str = "all", snapshot_tag: str = "") -> dict:
    stores = ["北京路店", "中环店"] if store_scope == "all" else [store_scope]
    report: dict = {"ok": False, "stores": stores, "steps": {}}

    # 1. Refresh pending_view + ledger_views for affected stores
    import pending_view
    import ledger_views
    import total_ledger
    import reconcile_bookkeeping

    report["steps"]["views"] = {}
    for st in stores:
        p = str(ledger_env.private_workbook(st))
        p_res = pending_view.refresh(p)
        sheets, _ = ledger_views.build(p)
        ledger_views.view_write(p, sheets)
        report["steps"]["views"][st] = p_res

    # 2. Sync total ledger (updates 北京路提货记录, 中环提货记录, 未结账单, 待确认队列)
    hub_res = total_ledger.sync(quiet=True)
    report["steps"]["hub_sync"] = hub_res

    # 3. Regenerate public ledgers + freeze immutable snapshots + run privacy scan
    report["steps"]["public"] = {}
    for st in stores:
        gen_script = ledger_env.store_dir(st) / "scripts/generate_public_ledger.py"
        proc = subprocess.run([sys.executable, str(gen_script)], capture_output=True, text=True, timeout=180)
        if proc.returncode != 0:
            raise RuntimeError(f"生成公开账失败 ({st}): {(proc.stderr or proc.stdout)[:400]}")
        pub = ledger_env.public_workbook(st)
        pub_sha = sha256_file(pub)

        snap_dir = pub.parent / "公开账快照"
        snap_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now(TZ).strftime("%Y%m%d_%H%M")
        tag = re.sub(r"[^A-Za-z0-9_-]", "", snapshot_tag) or pub_sha[:8]
        snap = snap_dir / f"{stamp}_{tag}_{pub.name}"
        if snap.exists() and sha256_file(snap) != pub_sha:
            snap = snap_dir / f"{stamp}_{tag}_{pub_sha[:8]}_{pub.name}"
        if not snap.exists():
            tmp = snap_dir / f".tmp_{uuid.uuid4().hex}.xlsx"
            shutil.copyfile(pub, tmp)
            os.replace(tmp, snap)
        assert sha256_file(snap) == pub_sha, "公开账快照哈希不一致"

        scan = subprocess.run(
            [sys.executable, str(SCRIPT_DIR / "scan_public_privacy.py"), str(pub), str(snap)],
            capture_output=True,
            text=True,
            timeout=120,
        )
        if scan.returncode != 0:
            raise RuntimeError(f"公开账隐私扫描未通过 ({st}): {(scan.stderr or scan.stdout)[:400]}")
        scan_json = json.loads(scan.stdout)
        report["steps"]["public"][st] = {
            "public_path": str(pub),
            "snapshot_path": str(snap),
            "sha256": pub_sha,
            "privacy_scan": scan_json,
        }

    # 4. Run reconciliation summary
    rec = reconcile_bookkeeping.reconcile()
    report["steps"]["reconcile_summary"] = reconcile_bookkeeping.summarize(rec)
    report["ok"] = True
    return report


# ---------------------------------------------------------------------------
# Live omission audit & auto-plan builder
# ---------------------------------------------------------------------------
def build_omission_audit(store_scope: str = "all", since_date: str = "2026-09-24") -> dict:
    stores = ["北京路店", "中环店"] if store_scope == "all" else [store_scope]
    since_dt = datetime.strptime(since_date, "%Y-%m-%d").replace(tzinfo=TZ)
    since_ms = int(since_dt.timestamp() * 1000)
    client = FeishuClient()

    summary: dict = {"since": since_date, "stores": {}, "plan_items": []}
    for st in stores:
        chat_id = ledger_env.CHAT_IDS[st]
        wb = load_workbook(ledger_env.private_workbook(st), read_only=True, data_only=True)
        try:
            idx_ws = wb["消息索引"]
            idx_it = idx_ws.iter_rows(values_only=True)
            idx_h = [str(c or "").strip() for c in next(idx_it, [])]
            indexed_mids: set[str] = set()
            rec_by_mid: dict[str, dict] = {}
            for r in idx_it:
                d = dict(zip(idx_h, r))
                mid = str(d.get("消息ID") or "").strip()
                if mid:
                    indexed_mids.add(mid)
                    rec_by_mid[mid] = {
                        "record_id": str(d.get("记录号") or ""),
                        "tx_id": str(d.get("流水号") or ""),
                    }

            chat_ws = wb["群聊记录"]
            chat_it = chat_ws.iter_rows(values_only=True)
            chat_h = [str(c or "").strip() for c in next(chat_it, [])]
            unlinked_posted_imgs: list[dict] = []
            for r in chat_it:
                d = dict(zip(chat_h, r))
                t = str(d.get("北京时间") or "")
                if t >= since_date and not str(d.get("关联流水号") or "").strip():
                    mtype = str(d.get("消息类型") or "")
                    if mtype in ("image", "图片"):
                        blob = str(d.get("原始内容") or "") + " " + str(d.get("图片/附件") or "")
                        oms = re.findall(r"om_[A-Za-z0-9]{16,}", blob)
                        unlinked_posted_imgs.append({
                            "record_id": str(d.get("记录号") or ""),
                            "minute": t[:16],
                            "sender_id": str(d.get("飞书用户ID") or ""),
                            "message_id": oms[0] if oms else "",
                        })
        finally:
            wb.close()

        raw_msgs = client.list_messages(chat_id, since_ms=since_ms)
        # Filter user non-deleted non-system messages not in 消息索引
        missing_biz: list[dict] = []
        missing_non_biz: list[dict] = []
        for raw in raw_msgs:
            parsed = extract_native_fields(raw)
            if parsed["deleted"] or parsed["sender_type"] == "app" or parsed["message_type"] == "system":
                continue
            if parsed["create_time_ms"] < since_ms:
                continue
            if parsed["message_id"] in indexed_mids:
                continue
            txt = parsed["text"]
            has_img = bool(parsed["image_keys"]) or parsed["message_type"] in ("image", "file", "media")
            is_biz = has_img or bool(BUSINESS_KW.search(txt))
            if not has_img and QUERY_KW.search(txt) and not re.search(r"实收|卖|提货\d|入库|退卡", txt):
                is_biz = False
            if is_biz:
                missing_biz.append(parsed)
            else:
                missing_non_biz.append(parsed)

        # Build executable plan items using same-sender 2-minute bidirectional pairing
        # Map unlinked posted images by (sender_id, minute) for BJ in-place linking
        posted_img_by_mid = {x["message_id"]: x for x in unlinked_posted_imgs if x["message_id"]}
        all_user_by_mid = {
            m.get("message_id"): extract_native_fields(m)
            for m in raw_msgs
            if not m.get("deleted") and m.get("sender", {}).get("sender_type") != "app"
        }
        # Index unlinked posted images with exact create_time_ms when present in raw_msgs
        posted_unlinked_events: list[dict] = []
        for x in unlinked_posted_imgs:
            if x["message_id"] and x["message_id"] in all_user_by_mid:
                ev = all_user_by_mid[x["message_id"]]
                posted_unlinked_events.append({**ev, "existing_record_id": x["record_id"]})

        store_plan: list[dict] = []
        i = 0
        while i < len(missing_biz):
            cur = missing_biz[i]
            # Same-message post with image + text -> direct pickup or historical summary evidence
            if cur["image_keys"] and cur["text"]:
                if HISTORICAL_SUMMARY_RE.search(cur["text"]):
                    store_plan.append({"op": "evidence", "store": st, "message_id": cur["message_id"], "note": "跨期历史提货卡汇总补拍存证"})
                elif re.search(r"提货|取货|兑换|核销", cur["text"]):
                    store_plan.append({"op": "pickup", "store": st, "message_id": cur["message_id"], "image_message_ids": []})
                else:
                    store_plan.append({"op": "evidence", "store": st, "message_id": cur["message_id"], "note": "图文证据存证"})
                i += 1
                continue

            # Pure image message: check consecutive same-sender images within 90s + following text within 120s
            if cur["image_keys"] and not cur["text"]:
                img_group = [cur]
                j = i + 1
                while (
                    j < len(missing_biz)
                    and missing_biz[j]["image_keys"]
                    and not missing_biz[j]["text"]
                    and missing_biz[j]["sender_id"] == cur["sender_id"]
                    and (missing_biz[j]["create_time_ms"] - img_group[-1]["create_time_ms"]) <= 90_000
                ):
                    img_group.append(missing_biz[j])
                    j += 1

                if (
                    j < len(missing_biz)
                    and not missing_biz[j]["image_keys"]
                    and missing_biz[j]["text"]
                    and missing_biz[j]["sender_id"] == cur["sender_id"]
                    and 0 <= (missing_biz[j]["create_time_ms"] - img_group[-1]["create_time_ms"]) <= 120_000
                ):
                    txt_msg = missing_biz[j]
                    if HISTORICAL_SUMMARY_RE.search(txt_msg["text"]):
                        for im_m in img_group:
                            store_plan.append({"op": "evidence", "store": st, "message_id": im_m["message_id"], "note": f"跨期历史汇总照片（对应说明：{txt_msg['text'].replace(chr(10), ' ')}）"})
                        store_plan.append({"op": "evidence", "store": st, "message_id": txt_msg["message_id"], "note": "跨期历史提货卡汇总说明存证（避免与历史日期重复核销）"})
                    elif re.search(r"提货|取货|兑换|核销", txt_msg["text"]):
                        store_plan.append({
                            "op": "pickup",
                            "store": st,
                            "message_id": txt_msg["message_id"],
                            "image_message_ids": [im_m["message_id"] for im_m in img_group],
                        })
                    else:
                        for im_m in img_group:
                            store_plan.append({"op": "evidence", "store": st, "message_id": im_m["message_id"]})
                        store_plan.append({"op": "evidence", "store": st, "message_id": txt_msg["message_id"]})
                    i = j + 1
                    continue

                # Standalone unposted image(s)
                for im_m in img_group:
                    store_plan.append({"op": "evidence", "store": st, "message_id": im_m["message_id"], "note": "独立纯图片证据存证"})
                i = j
                continue

            # Unposted text-only message: check if preceded within 120s by an already-posted unlinked image from same sender!
            matched_posted_imgs = [
                ev["message_id"]
                for ev in posted_unlinked_events
                if ev["sender_id"] == cur["sender_id"]
                and 0 <= (cur["create_time_ms"] - ev["create_time_ms"]) <= 120_000
            ]
            if HISTORICAL_SUMMARY_RE.search(cur["text"]):
                store_plan.append({"op": "evidence", "store": st, "message_id": cur["message_id"], "note": "跨期历史汇总说明存证"})
            elif re.search(r"提货|取货|兑换|核销", cur["text"]):
                store_plan.append({
                    "op": "pickup",
                    "store": st,
                    "message_id": cur["message_id"],
                    "image_message_ids": matched_posted_imgs[-1:] if matched_posted_imgs else [],
                })
            else:
                store_plan.append({"op": "evidence", "store": st, "message_id": cur["message_id"], "note": "非提货文本存证"})
            i += 1

        summary["stores"][st] = {
            "missing_business_messages": len(missing_biz),
            "missing_non_business_messages": len(missing_non_biz),
            "planned_operations": len(store_plan),
            "op_breakdown": dict(Counter(item["op"] for item in store_plan)),
        }
        summary["plan_items"].extend(store_plan)
    return summary


# ---------------------------------------------------------------------------
# CLI commands
# ---------------------------------------------------------------------------
def cmd_ocr(args: argparse.Namespace) -> int:
    img_path = Path(args.image)
    if not img_path.is_file():
        print(json.dumps({"ok": False, "error": f"图片不存在: {img_path}"}, ensure_ascii=False))
        return 2
    res = ocr_image_safe(img_path)
    completed = load_completed_redemption_ids()
    res["prior_completed_hits"] = [x["value"] for x in res["identifiers"] if x["value"] in completed]
    print(json.dumps({"ok": True, **res}, ensure_ascii=False, indent=2))
    return 0


def _execute_items(items: list[dict], *, do_finalize: bool, snapshot_tag: str = "") -> dict:
    client = FeishuClient()
    by_store: dict[str, list[dict]] = defaultdict(list)
    for item in items:
        by_store[item["store"]].append(item)

    mf_path = ledger_env.manifest_path()
    locks = [mf_path.parent / ".manifest.lock"]
    for st in by_store:
        locks.extend(workbook_lock_paths(ledger_env.private_workbook(st), kind="store"))
        if st == "中环店":
            locks.extend(workbook_lock_paths(ledger_env.pickup_workbook(), kind="pickup"))

    # Pre-fetch native messages & ensure images exist BEFORE holding workbook locks
    native_cache: dict[str, tuple[dict, list[dict]]] = {}
    for st, store_items in by_store.items():
        all_mids = []
        for it in store_items:
            all_mids.append(it["message_id"])
            all_mids.extend(it.get("image_message_ids") or [])
        all_mids = list(dict.fromkeys(all_mids))
        # Use paginated chat fetch when many items to minimize API round-trips
        if len(all_mids) > 5:
            chat_id = ledger_env.CHAT_IDS[st]
            all_raw = {
                m.get("message_id"): m
                for m in client.list_messages(chat_id, max_pages=160, stop_when_found=set(all_mids))
            }
            for mid in all_mids:
                raw = all_raw.get(mid) or client.get_message(mid)
                parsed = extract_native_fields(raw)
                imgs = find_or_archive_images(st, parsed, client=client)
                native_cache[mid] = (parsed, imgs)
        else:
            for mid in all_mids:
                raw = client.get_message(mid)
                parsed = extract_native_fields(raw)
                imgs = find_or_archive_images(st, parsed, client=client)
                native_cache[mid] = (parsed, imgs)

    # Pre-run secret-free OCR across all unique images before taking workbook locks
    ocr_cache: dict[str, dict] = {}
    for _, imgs in native_cache.values():
        for im in imgs:
            if im["sha256"] not in ocr_cache:
                ocr_cache[im["sha256"]] = ocr_image_safe(Path(im["original_path"]), im["sha256"])

    results: list[dict] = []
    manifest_changed = False
    completed_ids = load_completed_redemption_ids()

    with file_locks(locks, timeout=120):
        manifest_data = json.loads(mf_path.read_text(encoding="utf-8")) if mf_path.is_file() else []
        for st, store_items in by_store.items():
            with StoreSession(st, manifest_data, completed_ids) as sess:
                for it in store_items:
                    parsed, own_imgs = native_cache[it["message_id"]]
                    if it["op"] == "evidence":
                        res = sess.process_evidence(
                            parsed, own_imgs, extra_note=it.get("note", ""), ocr_cache=ocr_cache
                        )
                    else:
                        linked = [native_cache[m] for m in (it.get("image_message_ids") or [])]
                        res = sess.process_pickup(
                            parsed,
                            own_imgs,
                            linked_image_msgs=linked,
                            force_partial=bool(it.get("partial")),
                            explicit_topup_amount=it.get("topup_amount"),
                            explicit_topup_payment=it.get("topup_payment", ""),
                            explicit_pending_topup=it.get("pending_topup"),
                            ocr_cache=ocr_cache,
                        )
                    results.append(res)
                sess.commit()
                if sess.dirty_manifest:
                    manifest_changed = True
        if manifest_changed:
            write_manifest_atomic(mf_path, manifest_data)

    out: dict = {
        "ok": True,
        "processed": len(results),
        "new_written": sum(1 for r in results if not r.get("duplicate")),
        "duplicates": sum(1 for r in results if r.get("duplicate")),
        "results": results,
    }
    if do_finalize:
        scope = "all" if len(by_store) > 1 else next(iter(by_store))
        last_rec = next((r.get("record_id") for r in reversed(results) if r.get("record_id")), "")
        out["finalization"] = run_finalize(scope, snapshot_tag=snapshot_tag or last_rec)
    return out


def cmd_pickup(args: argparse.Namespace) -> int:
    item = {
        "op": "pickup",
        "store": args.store,
        "message_id": args.message_id,
        "image_message_ids": args.image_message_id or [],
        "partial": args.partial,
        "topup_amount": float(args.topup_amount) if args.topup_amount else None,
        "topup_payment": args.topup_payment or "",
        "pending_topup": float(args.pending_topup) if args.pending_topup else None,
    }
    out = _execute_items([item], do_finalize=not args.no_finalize)
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def cmd_evidence(args: argparse.Namespace) -> int:
    item = {
        "op": "evidence",
        "store": args.store,
        "message_id": args.message_id,
        "note": args.note or "",
    }
    out = _execute_items([item], do_finalize=not args.no_finalize)
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def cmd_batch(args: argparse.Namespace) -> int:
    plan_obj = json.loads(Path(args.plan).read_text(encoding="utf-8"))
    items = plan_obj.get("plan_items") if isinstance(plan_obj, dict) else plan_obj
    if items is None and isinstance(plan_obj, dict):
        items = plan_obj.get("items", [])
    out = _execute_items(items, do_finalize=args.finalize, snapshot_tag=args.snapshot_tag or "batch")
    # Print compact summary (no raw credentials)
    compact = {
        "ok": out["ok"],
        "processed": out["processed"],
        "new_written": out["new_written"],
        "duplicates": out["duplicates"],
        "by_store_op": dict(
            Counter(f"{r['store']}|{r['op']}|dup={r.get('duplicate', False)}" for r in out["results"])
        ),
        "state_counts": dict(Counter(s for r in out["results"] for s in r.get("states", []))),
        "topup_items": [r for r in out["results"] if r.get("topup_amount")],
        "conflict_or_pending_pickups": [
            {k: r[k] for k in ("store", "record_id", "transaction_id", "pickup_ids", "states", "card_ids") if k in r}
            for r in out["results"]
            if r.get("op") == "pickup" and any(s != "complete" for s in r.get("states", []))
        ],
        "finalization": out.get("finalization"),
    }
    print(json.dumps(compact, ensure_ascii=False, indent=2))
    return 0


def cmd_finalize(args: argparse.Namespace) -> int:
    res = run_finalize(args.store, snapshot_tag=args.snapshot_tag)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def cmd_audit(args: argparse.Namespace) -> int:
    res = build_omission_audit(args.store, args.since)
    if args.out:
        out_p = Path(args.out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
        try:
            out_p.chmod(0o600)
        except OSError:
            pass
    print(json.dumps({
        "ok": True,
        "since": res["since"],
        "stores": res["stores"],
        "total_planned_operations": len(res["plan_items"]),
        "plan_saved_to": args.out or "",
    }, ensure_ascii=False, indent=2))
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="蟹庄园跨平台统一提货/存证/收尾/漏单巡检 CLI")
    sub = p.add_subparsers(dest="cmd", required=True)

    p_ocr = sub.add_parser("ocr", help="安全多方向 OCR 与跨店历史核查")
    p_ocr.add_argument("image")
    p_ocr.add_argument("--store", choices=["北京路店", "中环店"], default="北京路店")

    p_pk = sub.add_parser("pickup", help="单笔提货/部分提货/补差提货入账")
    p_pk.add_argument("--store", choices=["北京路店", "中环店"], required=True)
    p_pk.add_argument("--message-id", required=True)
    p_pk.add_argument("--image-message-id", action="append", default=[])
    p_pk.add_argument("--partial", action="store_true")
    p_pk.add_argument("--topup-amount", default="")
    p_pk.add_argument("--topup-payment", default="")
    p_pk.add_argument("--pending-topup", default="")
    p_pk.add_argument("--no-finalize", action="store_true")

    p_ev = sub.add_parser("evidence", help="纯图片或跨期汇总存证（0交易）")
    p_ev.add_argument("--store", choices=["北京路店", "中环店"], required=True)
    p_ev.add_argument("--message-id", required=True)
    p_ev.add_argument("--note", default="")
    p_ev.add_argument("--no-finalize", action="store_true")

    p_bt = sub.add_parser("batch", help="批量执行提货/存证计划并按门店原子提交")
    p_bt.add_argument("--plan", required=True)
    p_bt.add_argument("--finalize", action="store_true")
    p_bt.add_argument("--snapshot-tag", default="backfill")

    p_fin = sub.add_parser("finalize", help="刷新派生视图、同步总账、生成公开账快照与隐私扫描")
    p_fin.add_argument("--store", choices=["北京路店", "中环店", "all"], default="all")
    p_fin.add_argument("--snapshot-tag", default="")

    p_aud = sub.add_parser("audit-omissions", help="比对飞书群实时消息与消息索引并生成补录计划")
    p_aud.add_argument("--store", choices=["北京路店", "中环店", "all"], default="all")
    p_aud.add_argument("--since", default="2026-09-24")
    p_aud.add_argument("--out", default="")
    return p


def main() -> int:
    args = build_parser().parse_args()
    if args.cmd == "ocr":
        return cmd_ocr(args)
    if args.cmd == "pickup":
        return cmd_pickup(args)
    if args.cmd == "evidence":
        return cmd_evidence(args)
    if args.cmd == "batch":
        return cmd_batch(args)
    if args.cmd == "finalize":
        return cmd_finalize(args)
    if args.cmd == "audit-omissions":
        return cmd_audit(args)
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
