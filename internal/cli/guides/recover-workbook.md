# Find backups and recover a workbook

Start with `xlflow status --json` and read any recovery and session warnings.
Identify the workbook and decide which saved or live state must be preserved.

- Run `xlflow backup list --json` to inspect managed snapshots, and
  `xlflow backup prune --keep-last 10 --dry-run --json` to preview deletions.
  Prune without dry-run and `backup delete` remove backups. Check paths and
  retention before changing anything. These are file operations.
- Use `xlflow rollback --backup <id> --json` with a confirmed backup when the
  configured saved workbook needs to be restored. Close the workbook first.
  Rollback creates a safety backup, replaces the saved workbook, and leaves
  exported source separate. Verify the restored workbook with saved-file
  inspection or a snapshot diff, then reassess source authority before any
  push or pull.
- When workbook state is uncertain after an Excel failure, follow the returned
  recovery actions. Resolve the affected Excel process or session first.
  Use `xlflow recovery clear --json` after verifying the process has stopped.
  Clearing removes the recovery marker and does not repair, save, or restore
  the workbook. Avoid `--force` unless the process state has been independently
  verified and the risk explicitly accepted.

Check `status` again before resuming work. If a restore is needed, keep the
backup until the required workbook contents and behavior have been verified.

For syntax, run `xlflow backup --help`, `xlflow rollback --help`, or
`xlflow recovery --help`. For execution metadata, run
`xlflow capabilities --json`.
