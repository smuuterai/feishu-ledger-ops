#!/usr/bin/env python3
"""Resolve one cached image to its exact Feishu message by SHA-256.

Use only when the adapter supplied the original cached image but omitted the
native message id. The scan is bounded by chat, optional sender, page count,
and optional Beijing-time lower bound. It never reads or prints message text.
A unique hash owner establishes source identity only; it does not associate a
neighbouring business message and does not replace the adapter event's
attachment array.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

sys.path.insert(0, str(Path(__file__).resolve().parent))
import ledger_env

TZ = ZoneInfo("Asia/Shanghai")


def load_credentials(extra_files: list[str]) -> dict[str, str]:
    return ledger_env.load_feishu_env(extra_files)


def collect_image_keys(node) -> list[str]:
    found: list[str] = []
    if isinstance(node, dict):
        for key, value in node.items():
            if key in ("image_key", "imageKey") and isinstance(value, str) and value:
                found.append(value)
            else:
                found.extend(collect_image_keys(value))
    elif isinstance(node, list):
        for value in node:
            found.extend(collect_image_keys(value))
    return list(dict.fromkeys(found))


def has_image_signature(raw: bytes) -> bool:
    return (
        raw[:2] == b"\xff\xd8"
        or raw[:8] == b"\x89PNG\r\n\x1a\n"
        or (raw[:4] == b"RIFF" and raw[8:12] == b"WEBP")
    )


def parse_after(value: str) -> datetime | None:
    if not value:
        return None
    parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=TZ)
    return parsed.astimezone(TZ)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Find the unique Feishu message that owns a cached original image"
    )
    parser.add_argument("cache_image")
    parser.add_argument("--chat-id", required=True)
    parser.add_argument("--sender-id", default="")
    parser.add_argument("--after", default="", help="ISO time; naive values are Asia/Shanghai")
    parser.add_argument("--max-pages", type=int, default=8)
    parser.add_argument("--out", default=str(ledger_env.PRIVATE_DATA_DIR / "tmp/native_image_hash_owner.json"))
    parser.add_argument("--env-file", action="append", default=[])
    args = parser.parse_args()

    cache = Path(args.cache_image)
    raw_cache = cache.read_bytes()
    if not has_image_signature(raw_cache):
        raise RuntimeError("cache file is not a recognized JPEG/PNG/WebP image")
    target_sha = hashlib.sha256(raw_cache).hexdigest()
    after = parse_after(args.after)

    creds = load_credentials(args.env_file)
    root = (
        "https://open.larksuite.com/open-apis"
        if creds.get("FEISHU_DOMAIN") == "lark"
        else "https://open.feishu.cn/open-apis"
    )

    def call(path: str, payload=None, token: str = ""):
        headers = {"Content-Type": "application/json"}
        if token:
            headers["Authorization"] = "Bearer " + token
        request = urllib.request.Request(
            root + path,
            data=json.dumps(payload).encode() if payload is not None else None,
            headers=headers,
        )
        with urllib.request.urlopen(request, timeout=90) as response:
            return json.load(response)

    token = call(
        "/auth/v3/tenant_access_token/internal",
        {"app_id": creds["FEISHU_APP_ID"], "app_secret": creds["FEISHU_APP_SECRET"]},
    )["tenant_access_token"]

    def download(message_id: str, image_key: str, attempts: int = 4) -> bytes:
        resource = (
            f"/im/v1/messages/{message_id}/resources/"
            f"{urllib.parse.quote(image_key, safe='')}?type=image"
        )
        last_error = ""
        for attempt in range(attempts):
            try:
                request = urllib.request.Request(
                    root + resource,
                    headers={"Authorization": "Bearer " + token},
                )
                with urllib.request.urlopen(request, timeout=120) as response:
                    raw = response.read()
                    content_type = (response.headers.get("Content-Type") or "").lower()
                if has_image_signature(raw) and (
                    not content_type or content_type.startswith("image/")
                ):
                    return raw
                last_error = f"non-image response ({content_type or 'unknown'}, {len(raw)} bytes)"
            except Exception as exc:  # retain only in private result
                last_error = repr(exc)
            time.sleep(1 + attempt)
        raise RuntimeError(last_error or "resource fetch failed")

    matches = []
    errors = []
    checked_messages = 0
    checked_images = 0
    page_token = ""
    stop_for_after = False
    for _ in range(args.max_pages):
        query = (
            f"/im/v1/messages?container_id_type=chat&container_id={args.chat_id}"
            "&sort_type=ByCreateTimeDesc&page_size=50"
        )
        if page_token:
            query += "&page_token=" + urllib.parse.quote(page_token)
        data = call(query, token=token).get("data", {})
        for message in data.get("items", []):
            created = datetime.fromtimestamp(int(message.get("create_time") or 0) / 1000, TZ)
            if after and created < after:
                stop_for_after = True
                continue
            if args.sender_id and message.get("sender", {}).get("id") != args.sender_id:
                continue
            checked_messages += 1
            body_raw = message.get("body", {}).get("content", "") or "{}"
            try:
                body = json.loads(body_raw)
            except Exception:
                body = {}
            for image_key in collect_image_keys(body):
                checked_images += 1
                message_id = str(message.get("message_id") or "")
                try:
                    native = download(message_id, image_key)
                except Exception as exc:
                    errors.append({"message_id": message_id, "error": repr(exc)})
                    continue
                native_sha = hashlib.sha256(native).hexdigest()
                if native_sha == target_sha:
                    matches.append(
                        {
                            "platform": "feishu",
                            "chat_id": message.get("chat_id", ""),
                            "message_id": message_id,
                            "sender_id": message.get("sender", {}).get("id", ""),
                            "event_time": created.isoformat(),
                            "reply_to_id": message.get("parent_id") or "",
                            "root_id": message.get("root_id") or "",
                            "message_type": message.get("msg_type", ""),
                            "file_key": image_key,
                            "sha256": native_sha,
                        }
                    )
        page_token = data.get("page_token", "")
        if stop_for_after or not data.get("has_more") or not page_token:
            break

    unique_by_owner = {
        (row["message_id"], row["file_key"]): row for row in matches
    }
    matches = list(unique_by_owner.values())
    if errors:
        status = "incomplete_scan"
        ok = False
    elif len(matches) == 1:
        status = "unique"
        ok = True
    elif not matches:
        status = "not_found"
        ok = False
    else:
        status = "ambiguous"
        ok = False

    private_result = {
        "ok": ok,
        "status": status,
        "cache_path": str(cache),
        "cache_sha256": target_sha,
        "chat_id": args.chat_id,
        "sender_filter": args.sender_id,
        "after": after.isoformat() if after else "",
        "checked_messages": checked_messages,
        "checked_images": checked_images,
        "matches": matches,
        "resource_errors": errors,
    }
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(private_result, ensure_ascii=False, indent=2), encoding="utf-8")
    try:
        out.chmod(0o600)
    except OSError:
        pass

    match = matches[0] if ok else {}
    print(
        json.dumps(
            {
                "ok": ok,
                "status": status,
                "match_count": len(matches),
                "message_id": match.get("message_id"),
                "sender_id": match.get("sender_id"),
                "event_time": match.get("event_time"),
                "reply_to_id": match.get("reply_to_id"),
                "checked_messages": checked_messages,
                "checked_images": checked_images,
                "resource_error_count": len(errors),
                "cache_sha256_16": target_sha[:16],
                "private_result": str(out),
            },
            ensure_ascii=False,
        )
    )
    return 0 if ok else 3


if __name__ == "__main__":
    raise SystemExit(main())
