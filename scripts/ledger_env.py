#!/usr/bin/env python3
"""Cross-platform path and credential discovery for feishu-ledger-ops.

Works unmodified on both:
  - Antigravity macOS workspace (<workspace>/记账)
  - Hermes Linux server (/opt/data/我的文档/记账)

Overrides via environment variables:
  XZY_LEDGER_ROOT   Root directory containing 蟹庄园北京路店/, 蟹庄园中环店/, 总账/, 提货卡逐卡图片/
  XZY_SCRIPTS_DIR   Shared scripts directory containing ledger_lock.py, total_ledger.py, etc.
  XZY_OCR_PYTHON    Python interpreter with rapidocr_onnxruntime + Pillow
  XZY_DATA_DIR      Private local temp/fetch directory (mode 0700)
  XZY_BJ_CHAT_ID    Optional override for Beijing Road store Feishu chat_id
  XZY_ZH_CHAT_ID    Optional override for Zhonghuan store Feishu chat_id
  XZY_CREATOR_ID    Optional override for owner Feishu open_id
"""
from __future__ import annotations

import json
import os
import re
import sys
from pathlib import Path
from zoneinfo import ZoneInfo

TZ = ZoneInfo("Asia/Shanghai")
SKILL_SCRIPTS_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SKILL_SCRIPTS_DIR.parent
WORKSPACE_CANDIDATE = SKILL_ROOT.parent

STORE_DIRS = {
    "北京路店": "蟹庄园北京路店",
    "中环店": "蟹庄园中环店",
}


def _load_bridge_chats_config() -> dict:
    candidates: list[Path] = [WORKSPACE_CANDIDATE / "feishu-bridge/chats.json"]
    env_root = os.environ.get("XZY_LEDGER_ROOT", "").strip()
    if env_root:
        candidates.insert(0, Path(env_root).parent / "feishu-bridge/chats.json")
    for path in candidates:
        if path.is_file():
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    return data
            except (OSError, ValueError):
                continue
    return {}


_BRIDGE_CONFIG = _load_bridge_chats_config()


def detect_ledger_root() -> Path:
    env_root = os.environ.get("XZY_LEDGER_ROOT", "").strip()
    if env_root:
        return Path(env_root)
    cfg_root = str(_BRIDGE_CONFIG.get("ledger_root") or "").strip()
    if cfg_root and Path(cfg_root).is_dir():
        return Path(cfg_root)
    for candidate in (
        WORKSPACE_CANDIDATE / "记账",
        Path("/opt/data/我的文档/记账"),
    ):
        if candidate.is_dir():
            return candidate
    return WORKSPACE_CANDIDATE / "记账"


LEDGER_ROOT = detect_ledger_root()


def detect_shared_scripts_dir() -> Path:
    env_dir = os.environ.get("XZY_SCRIPTS_DIR", "").strip()
    if env_dir:
        return Path(env_dir)
    for candidate in (
        WORKSPACE_CANDIDATE / "scripts",
        LEDGER_ROOT.parent / "scripts",
        Path("/opt/data/scripts"),
    ):
        if candidate.is_dir():
            return candidate
    return WORKSPACE_CANDIDATE / "scripts"


def detect_ocr_python() -> str:
    env_py = os.environ.get("XZY_OCR_PYTHON", "").strip()
    if env_py:
        return env_py
    cfg_py = str(_BRIDGE_CONFIG.get("python_bin") or "").strip()
    if cfg_py and Path(cfg_py).is_file():
        return cfg_py
    for candidate in (
        Path("/opt/data/.venvs/ocr/bin/python"),
        Path.home() / ".gemini/config/sidecars/xiezhuangyuan-feishu/.venv/bin/python",
    ):
        if candidate.is_file():
            return str(candidate)
    return sys.executable


def detect_private_data_dir() -> Path:
    env_dir = os.environ.get("XZY_DATA_DIR", "").strip()
    if env_dir:
        return Path(env_dir)
    mac_dir = Path.home() / ".gemini/antigravity/sidecar_data/xiezhuangyuan-feishu/data"
    if mac_dir.parent.exists():
        return mac_dir
    opt_tmp = Path("/opt/data/tmp")
    if opt_tmp.parent.exists():
        return opt_tmp
    return Path.home() / ".feishu-ledger-ops-tmp"


def _discover_store_identities(ledger_root: Path) -> tuple[dict[str, str], str, set[str]]:
    chat_ids: dict[str, str] = {}
    bj_env = os.environ.get("XZY_BJ_CHAT_ID", "").strip()
    zh_env = os.environ.get("XZY_ZH_CHAT_ID", "").strip()
    if bj_env:
        chat_ids["北京路店"] = bj_env
    if zh_env:
        chat_ids["中环店"] = zh_env
    creator_ids: set[str] = set()
    primary_creator = ""
    for tok in re.split(r"[\s,;，；]+", os.environ.get("XZY_CREATOR_ID", "").strip()):
        if tok:
            if not primary_creator:
                primary_creator = tok
            creator_ids.add(tok)

    chats_map = _BRIDGE_CONFIG.get("chats")
    if isinstance(chats_map, dict):
        for cid, meta in chats_map.items():
            if not isinstance(meta, dict):
                continue
            code = str(meta.get("store_code") or "").strip().upper()
            name = str(meta.get("name") or "")
            if code == "BJ" or "北京路" in name:
                chat_ids.setdefault("北京路店", str(cid).strip())
            elif code == "ZH" or "中环" in name:
                chat_ids.setdefault("中环店", str(cid).strip())

    for store, dirname in STORE_DIRS.items():
        script_path = ledger_root / dirname / "scripts/ledger.py"
        if not script_path.is_file():
            continue
        try:
            content = script_path.read_text(encoding="utf-8", errors="ignore")
        except OSError:
            continue
        if store not in chat_ids:
            m_chat = re.search(r'STORE_CHAT_ID\s*=\s*["\'](oc_[^"\']+)["\']', content)
            if m_chat:
                chat_ids[store] = m_chat.group(1)
        for m_c in re.finditer(r'CREATOR_ID\s*=\s*["\'](ou_[^"\']+)["\']', content):
            if not primary_creator:
                primary_creator = m_c.group(1)
            creator_ids.add(m_c.group(1))
        for m_set in re.finditer(r'CREATOR_IDS\s*=\s*\{([^}]*)\}', content):
            for oid in re.findall(r'["\'](ou_[^"\']+)["\']', m_set.group(1)):
                if not primary_creator:
                    primary_creator = oid
                creator_ids.add(oid)

    return chat_ids, primary_creator, creator_ids


SHARED_SCRIPTS_DIR = detect_shared_scripts_dir()
OCR_PYTHON = detect_ocr_python()
PRIVATE_DATA_DIR = detect_private_data_dir()
CHAT_IDS, CREATOR_ID, CREATOR_IDS = _discover_store_identities(LEDGER_ROOT)
CHAT_TO_STORE = {v: k for k, v in CHAT_IDS.items()}
CANONICAL_LEDGER_PREFIX = "/opt/data/我的文档/记账"


def store_dir(store: str) -> Path:
    if store not in STORE_DIRS:
        raise ValueError(f"不支持的门店: {store}")
    return LEDGER_ROOT / STORE_DIRS[store]


def private_workbook(store: str) -> Path:
    return store_dir(store) / f"{STORE_DIRS[store]}.xlsx"


def public_workbook(store: str) -> Path:
    return store_dir(store) / f"{STORE_DIRS[store]}_群公开记录.xlsx"


def pickup_workbook() -> Path:
    return store_dir("中环店") / "取货账本.xlsx"


def hub_workbook() -> Path:
    return LEDGER_ROOT / "总账/蟹庄园总账.xlsx"


def manifest_path() -> Path:
    env_val = os.environ.get("PUBLIC_PICKUP_MANIFEST", "").strip()
    if env_val:
        return Path(env_val)
    return LEDGER_ROOT / "提货卡逐卡图片/提货卡逐卡清单.json"


def canonical_ledger_path(raw: str | Path | None) -> str:
    """Convert any local ledger path to canonical /opt/data/我的文档/记账/<rel> for cross-platform storage."""
    text = str(raw or "").strip()
    if not text or text.startswith("待"):
        return text
    try:
        p = Path(text).resolve()
        root = LEDGER_ROOT.resolve()
        if p.is_relative_to(root):
            return f"{CANONICAL_LEDGER_PREFIX}/{p.relative_to(root).as_posix()}"
    except OSError:
        pass
    norm = text.replace("\\", "/")
    if norm.startswith(f"{CANONICAL_LEDGER_PREFIX}/"):
        return norm
    if norm.startswith("我的文档/记账/"):
        return f"{CANONICAL_LEDGER_PREFIX}/{norm[len('我的文档/记账/'):]}"
    if "/记账/" in norm:
        suffix = norm.split("/记账/", 1)[1].lstrip("/")
        if suffix:
            return f"{CANONICAL_LEDGER_PREFIX}/{suffix}"
    return text


def resolve_media_path(raw: str | Path | None) -> Path | None:
    text = str(raw or "").strip()
    if not text or text.startswith("待"):
        return None
    normalized = text.replace("\\", "/")
    candidates: list[Path] = []
    if normalized.startswith("/opt/data/我的文档/记账/"):
        candidates.append(LEDGER_ROOT / normalized[len("/opt/data/我的文档/记账/"):])
    elif normalized.startswith("我的文档/记账/"):
        candidates.append(LEDGER_ROOT / normalized[len("我的文档/记账/"):])
    if "/记账/" in normalized:
        parts = normalized.split("/记账/")
        for idx in range(1, len(parts)):
            suffix = "/记账/".join(parts[idx:]).lstrip("/")
            if suffix:
                candidates.append(LEDGER_ROOT / suffix)
    candidates.append(Path(text))
    if not Path(text).is_absolute():
        candidates.append(LEDGER_ROOT / text)
    seen: set[str] = set()
    for candidate in candidates:
        key = str(candidate)
        if key in seen:
            continue
        seen.add(key)
        if candidate.exists():
            return candidate
    return None


def load_feishu_env(extra_files: list[str] | None = None) -> dict[str, str]:
    env = {
        k: os.environ[k].strip()
        for k in ("FEISHU_APP_ID", "FEISHU_APP_SECRET", "FEISHU_DOMAIN")
        if os.environ.get(k)
    }
    candidates = [
        *(Path(p) for p in (extra_files or [])),
        WORKSPACE_CANDIDATE / ".env",
        LEDGER_ROOT.parent / ".env",
        Path.home() / ".gemini/config/sidecars/xiezhuangyuan-feishu/.env",
        Path("/opt/data/.env"),
        Path("/opt/data/config/.env"),
    ]
    for path in candidates:
        if not path.is_file():
            continue
        for line in path.read_text(encoding="utf-8").splitlines():
            s = line.strip()
            if not s or s.startswith("#") or "=" not in s:
                continue
            k, v = s.split("=", 1)
            k = k.strip()
            if k in ("FEISHU_APP_ID", "FEISHU_APP_SECRET", "FEISHU_DOMAIN") and not env.get(k):
                env[k] = v.strip().strip('"').strip("'")
    missing = [k for k in ("FEISHU_APP_ID", "FEISHU_APP_SECRET") if not env.get(k)]
    if missing:
        raise RuntimeError("missing Feishu credentials: " + ", ".join(missing))
    return env


def ensure_shared_scripts_on_path() -> None:
    s = str(SHARED_SCRIPTS_DIR)
    if s not in sys.path:
        sys.path.insert(0, s)
