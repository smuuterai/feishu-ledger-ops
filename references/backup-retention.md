# Backup retention

## Policy

- Run the ledger backup daily at 02:00 `Asia/Shanghai`.
- Prioritize active ledger workbooks; include supporting state only when the configured job explicitly requires it.
- Retain exactly one **successfully verified** current backup set.

## Operational health check

A job being enabled or showing a future `next_run_at` proves only that it is scheduled. Verify all of these before saying the daily backup is normal:

1. Read the scheduler's latest run time, status, and error—not only the enabled flag.
2. Compare the canonical artifact's modification time with the latest expected 02:00 run. If the artifact predates failed runs, state the exact last usable backup time and the length of the protection gap.
3. Test the artifact with its native integrity command and, for workbook sets, open every workbook read-only. A file that exists but fails validation is not a backup.
4. Check the target filesystem's free bytes and inodes. A tiny backup directory can still fail when the underlying volume is full; directory size is not free-space evidence.
5. Check for temporary staging archives left by an interrupted run, but do not delete them or the last good artifact during a read-only health check.

Distinguish the surfaces in the report: **scheduler active**, **latest run succeeded/failed**, **latest usable artifact**, and **next scheduled run**. Never summarize these four facts as one generic “正常/异常” without the decisive dates and failure reason.

## Safe replacement procedure

1. Discover the active workbook set at run time; do not trust a stale file list.
2. Preflight target capacity before staging. Estimate the replacement size with headroom; if capacity or inodes are insufficient, fail before creating a partial archive and preserve the current artifact.
3. Copy into a staging directory and write a manifest containing source path, byte size, and full SHA-256.
4. Re-hash every staged file and open each workbook read-only to prove the backup is usable.
5. Promote the verified staging set to the canonical backup location atomically where possible.
6. Only after promotion succeeds, remove every older backup set so exactly one verified set remains.
7. On any copy, compression, hash, capacity, or openability failure, remove only the failed temporary artifact, preserve the previous good backup, and report the failed replacement; retention never justifies deleting the last usable copy.
