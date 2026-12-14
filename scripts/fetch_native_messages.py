#!/usr/bin/env python3
"""Fetch a batch of Feishu messages by native message id.

Usage:
    /opt/data/.venvs/xlsx/bin/python fetch_native_messages.py \
        om_xxx om_yyy ... \
        [--chat-id oc_...] [--out /opt/data/tmp/native_fetch.json] \
        [--archive-dir "/opt/data/我的文档/记账/蟹庄园北京路店/图片凭证"] \
        [--cache /opt/data/cache/images/a.jpg ...]

For each supplied id, before any ledger write it:
  - finds the message in the chat (newest-first pagination),
  - asserts chat ownership and records sender, Beijing event time, reply_to_id, type,
  - recursively extracts native text and image_key values (a `post` may hide
    image keys inside rich-text blocks while reporting attachments=[]),
  - downloads every image through the message-scoped resource endpoint and
    archives the ORIGINAL bytes with a Beijing-time timestamped name plus sha256,
  - optionally matches each archive against supplied cache files by hash.

Writes a private JSON ({messages: [...], cache_hashes: {...}}) and prints one
redacted summary line per message (7+ digit runs masked unless ID-prefixed).
Never prints pickup codes, passwords, QR payloads, or phone numbers; keep the
output JSON in the private workspace.
"""
import argparse, hashlib, json, os, re, sys, time, urllib.parse, urllib.request
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

sys.path.insert(0, str(Path(__file__).resolve().parent))
import ledger_env

CHAT_DEFAULT = ledger_env.CHAT_IDS["北京路店"]
ARCHIVE_DEFAULT = str(ledger_env.store_dir("北京路店") / "图片凭证")
OUT_DEFAULT = str(ledger_env.PRIVATE_DATA_DIR / "fetches/native_fetch.json")


def load_env(extra_files=None):
    return ledger_env.load_feishu_env(extra_files)


def main():
    parser = argparse.ArgumentParser(description="Fetch Feishu messages by native id")
    parser.add_argument("message_ids", nargs="+")
    parser.add_argument("--chat-id", default=CHAT_DEFAULT)
    parser.add_argument("--out", default=OUT_DEFAULT)
    parser.add_argument("--archive-dir", default=ARCHIVE_DEFAULT)
    parser.add_argument("--cache", action="append", default=[])
    parser.add_argument("--env-file", action="append", default=[])
    args = parser.parse_args()

    env = load_env(args.env_file)
    root = ("https://open.larksuite.com/open-apis"
            if env.get("FEISHU_DOMAIN") == "lark"
            else "https://open.feishu.cn/open-apis")

    def call(path, body=None, token=None, raw=False, timeout=90):
        headers = {"Content-Type": "application/json"}
        if token:
            headers["Authorization"] = "Bearer " + token
        request = urllib.request.Request(
            root + path,
            data=json.dumps(body).encode() if body is not None else None,
            headers=headers,
        )
        with urllib.request.urlopen(request, timeout=timeout) as response:
            data = response.read()
        return data if raw else json.loads(data)

    def redact(text):
        return re.sub(r"(?<!ID)\d{7,}(?!\d)", "[REDACTED]", str(text or ""))[:500]

    def collect_text(node):
        out = []
        if isinstance(node, dict):
            if isinstance(node.get("text"), str):
                out.append(node["text"])
            for value in node.values():
                out.extend(collect_text(value))
        elif isinstance(node, list):
            for value in node:
                out.extend(collect_text(value))
        return out

    def dedupe_adjacent(values):
        """Remove only exact adjacent duplicates; retain raw fragments separately."""
        out = []
        for value in values:
            text = str(value or "").strip()
            if text and (not out or text != out[-1]):
                out.append(text)
        return out

    def collect_image_keys(node):
        out = []
        if isinstance(node, dict):
            for key, value in node.items():
                if key in ("image_key", "imageKey") and isinstance(value, str) and value:
                    out.append(value)
                else:
                    out.extend(collect_image_keys(value))
        elif isinstance(node, list):
            for value in node:
                out.extend(collect_image_keys(value))
        return list(dict.fromkeys(out))

    def download_image(message_id, image_key, token, attempts=6):
        """Reject HTML/error shells; archive only bytes with an image signature."""
        last_error = ""
        resource = (f"/im/v1/messages/{message_id}/resources/"
                    f"{urllib.parse.quote(image_key, safe='')}?type=image")
        for attempt in range(attempts):
            try:
                request = urllib.request.Request(
                    root + resource,
                    headers={"Authorization": "Bearer " + token},
                )
                with urllib.request.urlopen(request, timeout=120) as response:
                    raw = response.read()
                    content_type = (response.headers.get("Content-Type") or "").lower()
                signature_ok = (
                    raw[:2] == b"\xff\xd8"
                    or raw[:8] == b"\x89PNG\r\n\x1a\n"
                    or (raw[:4] == b"RIFF" and raw[8:12] == b"WEBP")
                )
                if signature_ok and (content_type.startswith("image/") or not content_type):
                    return raw, content_type
                last_error = f"non-image response: {content_type or 'unknown'} ({len(raw)} bytes)"
            except Exception as exc:
                last_error = repr(exc)
            time.sleep(1 + attempt)
        raise RuntimeError(f"image resource fetch failed for {message_id}: {last_error}")

    token = call("/auth/v3/tenant_access_token/internal", {
        "app_id": env["FEISHU_APP_ID"],
        "app_secret": env["FEISHU_APP_SECRET"],
    })["tenant_access_token"]

    items, page = [], ""
    for _ in range(200):
        query = (f"/im/v1/messages?container_id_type=chat&container_id={args.chat_id}"
                 "&sort_type=ByCreateTimeDesc&page_size=50")
        if page:
            query += "&page_token=" + urllib.parse.quote(page)
        data = call(query, token=token).get("data", {})
        items.extend(data.get("items", []))
        page = data.get("page_token", "")
        if all(any(x.get("message_id") == mid for x in items) for mid in args.message_ids) \
                or not data.get("has_more"):
            break
    missing = [mid for mid in args.message_ids
               if not any(x.get("message_id") == mid for x in items)]
    if missing:
        for mid in list(missing):
            try:
                single = call(f"/im/v1/messages/{urllib.parse.quote(mid, safe='')}", token=token)
                for item in single.get("data", {}).get("items", []):
                    if item.get("message_id") == mid and not any(x.get("message_id") == mid for x in items):
                        items.append(item)
            except Exception:
                pass
        missing = [mid for mid in args.message_ids
                   if not any(x.get("message_id") == mid for x in items)]
    assert not missing, f"message ids not found in chat: {missing}"

    archive_dir = Path(args.archive_dir)
    archive_dir.mkdir(parents=True, exist_ok=True)
    cache_hashes = {str(p): hashlib.sha256(Path(p).read_bytes()).hexdigest()
                    for p in args.cache}

    rows = []
    for mid in args.message_ids:
        matches = [x for x in items if x.get("message_id") == mid]
        assert len(matches) == 1, (mid, len(matches))
        message = matches[0]
        assert message.get("chat_id") == args.chat_id, (mid, message.get("chat_id"))
        body_raw = message.get("body", {}).get("content", "") or "{}"
        try:
            body = json.loads(body_raw)
        except Exception:
            body = {"text": body_raw}
        msg_type = message.get("msg_type", "")
        event_time = datetime.fromtimestamp(int(message["create_time"]) / 1000,
                                            ZoneInfo("Asia/Shanghai"))
        text_fragments = [x for x in collect_text(body) if x]
        text_raw = " ".join(text_fragments).strip()
        text = " ".join(dedupe_adjacent(text_fragments)).strip()
        image_keys = collect_image_keys(body)
        if msg_type == "image" and not image_keys and isinstance(body, dict) and body.get("image_key"):
            image_keys = [body["image_key"]]
        row = {
            "message_id": mid,
            "sender_id": message.get("sender", {}).get("id", ""),
            "chat_id": message.get("chat_id", ""),
            "event_time": event_time.isoformat(),
            "reply_to_id": message.get("parent_id") or "",
            "message_type": msg_type,
            "text": text,
            "text_raw": text_raw,
            "text_redacted": redact(text),
            "image_keys": image_keys,
        }
        if image_keys:
            images = []
            for key in image_keys:
                raw, content_type = download_image(mid, key, token)
                sha = hashlib.sha256(raw).hexdigest()
                day_dir = archive_dir / event_time.strftime("%Y/%m/%d")
                day_dir.mkdir(parents=True, exist_ok=True)
                dst = day_dir / (event_time.strftime("%Y%m%d_%H%M%S")
                                 + f"_图片证据_{mid}_{sha[:12]}.jpg")
                if dst.exists():
                    existing_sha = hashlib.sha256(dst.read_bytes()).hexdigest()
                    assert existing_sha == sha, (dst, existing_sha, sha)
                else:
                    dst.write_bytes(raw)
                images.append({
                    "attachment_id": "",
                    "file_key": key,
                    "archive": str(dst),
                    "sha256": sha,
                    "bytes": len(raw),
                    "content_type": content_type,
                    "cache_matches": [p for p, h in cache_hashes.items() if h == sha],
                })
            row["images"] = images
        rows.append(row)

    ordered = sorted(items, key=lambda x: int(x.get("create_time") or 0))
    position = {x.get("message_id"): i for i, x in enumerate(ordered)}
    for row in rows:
        index = position[row["message_id"]]
        neighbors = []
        for neighbor in ordered[max(0, index - 2):min(len(ordered), index + 3)]:
            raw_body = neighbor.get("body", {}).get("content", "") or "{}"
            try:
                parsed = json.loads(raw_body)
            except Exception:
                parsed = {"text": raw_body}
            neighbor_fragments = [x for x in collect_text(parsed) if x]
            neighbor_text_raw = " ".join(neighbor_fragments).strip()
            neighbor_text = " ".join(dedupe_adjacent(neighbor_fragments)).strip()
            neighbors.append({
                "message_id": neighbor.get("message_id"),
                "time": datetime.fromtimestamp(int(neighbor["create_time"]) / 1000,
                                               ZoneInfo("Asia/Shanghai")).isoformat(),
                "type": neighbor.get("msg_type", ""),
                "reply_to_id": neighbor.get("parent_id") or "",
                "text": redact(neighbor_text) if neighbor_text else "[media]",
                "text_raw": redact(neighbor_text_raw) if neighbor_text_raw else "[media]",
                "image_keys": collect_image_keys(parsed),
            })
        row["neighbors"] = neighbors

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(
        {"messages": rows, "cache_hashes": cache_hashes},
        ensure_ascii=False, indent=2), encoding="utf-8")
    try:
        out_path.chmod(0o600)
    except OSError:
        pass

    for row in rows:
        print(json.dumps({
            "message_id": row["message_id"],
            "event_time": row["event_time"],
            "reply_to_id": row["reply_to_id"],
            "message_type": row["message_type"],
            "text": row["text_redacted"],
            "image_count": len(row.get("images", [])),
            "cache_matches": [m for im in row.get("images", []) for m in im["cache_matches"]],
        }, ensure_ascii=False))


if __name__ == "__main__":
    main()
