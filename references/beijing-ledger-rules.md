# Store Ledger Rules (北京路店 / 中环店通用要点)

- All source images must be downloaded and archived locally under `<store>/图片凭证/YYYY/MM/DD/` before or together with ledger entry creation.
- Every related chat record must include an explicit `原始图片：<path>` locator suffix (or `原始图片：无（本条未关联原始图片）`).
- Customer attribution is explicit, not inferred: never borrow a customer name from a neighboring transaction merely because model, quantity, date, or amount looks similar.
- When reporting one customer's unpaid balance, enumerate every sale, card model, original quantity, returned quantity, net quantity, and model-level receivable.
- Customer pricing rules: read configured store-specific customer discount multipliers solely from the local private `scripts/customer_rules.json` (never hardcode confidential discount rates in public docs or group replies). Apply customer card rates only to explicit crab-card sales for that exact customer; a calculated rule price confirms receivable amount, not cash collection (keep `未结款` red styling if unpaid).
- Use private workbook + redacted public workbook split for business groups; never send private workbooks or expose confidential discount rates, amounts, pickup codes, or passwords in public groups.
- Incremental sync to the total ledger must key on `来源门店 + 来源流水号` and never overwrite confirmed rows.
- Strict store isolation: Beijing Road (`BJ-TXN-*` / `REDEEM-*`) and Zhonghuan (`ZH-TXN-*` / `取货账本.xlsx` `PK-*`) remain strictly isolated across workbooks, Inboxes, and image directories.
