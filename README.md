# feishu-ledger-ops (v2.0)

跨平台飞书门店记账技能包，同时兼容 **Antigravity (macOS)** 与 **Hermes Agent (Linux `/opt/data`)**。

## 目录结构

- `SKILL.md`：核心操作规范（输出门禁、优先入账、两店物理隔离、相邻图文自动配对、提货换购补差价处理、收尾与隐私门禁）
- `scripts/ledger_env.py`：跨平台自动路径与环境探测
- `scripts/book_intake.py`：统一提货/存证/批次/收尾/漏单巡检 CLI（`ocr` / `pickup` / `evidence` / `batch` / `finalize` / `audit-omissions`）
- `scripts/ocr_card_ids_filtered.py` & `ocr_band_dump.py`：无敏感信息过滤 OCR 工具
- `scripts/scan_public_privacy.py`：公开账零命中隐私释放门禁
- `scripts/fetch_native_messages.py` & `find_native_image_by_hash.py`：飞书原生消息拉取与哈希找回
- `references/`：门店通用规则、安全识图指南、备份策略
- `hermes_shared/`：适配后的 `public_pickup_sheet.py` 与 `ledger_views.py`
- `install_hermes.sh`：Hermes 服务器一键安装脚本

## Hermes 服务器安装方式

```bash
git clone <你的仓库地址> /tmp/feishu-ledger-ops
bash /tmp/feishu-ledger-ops/install_hermes.sh
```
