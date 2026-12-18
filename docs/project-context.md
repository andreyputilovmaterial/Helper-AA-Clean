# Project Context — Helper-AA-Clean

> Last updated: 2026-12-18
> (2026-12-18) Added `.clinerules/24-git-tag-messages.md` — a style guide for the
> annotated-tag message: a short user-facing first line, `Added`/`Changed`/
> `Fixed`/`Removed` bullet groups, and the previous-*version* comparison baseline
> (e.g. `v1.002.000` summarizes against the last `v1.001.*` tag, not the previous
> revision).
> (2026-12-18) `run_aa_workbook.py` can now emit the map/working-copy filename.
> `--program print_working_copy` (a pseudo-program kept out of `ACTIONS` so it
> never reaches `plan_steps`) prints the working-copy path
> (`<name>-working-automated-YYYY-MM-DD.xlsm`) and exits without running, so a
> batch script can capture the name in a variable, run the real program, then
> copy the file by that name.  `--date YYYY-MM-DD` overrides the date in the
> filename so the same value can be passed to both invocations, keeping the name
> stable across a midnight-crossing run.  `--program` stays required; `main()`
> threads `args.date` into `make_working_copy()`.
> (2026-12-18) `run_aa_workbook.py` now resolves both logged paths to their
> absolute form **at read time**, not at logging time.  The AA/map file path
> from the CLI (`Path(args.path)` in `main()`) and the data-file path read
> from `Main`!C13 (`read_data_file_path`) are each passed through `.resolve()`
> as soon as they are read, so the rest of the run (working copy, log
> location, CSV rows) always works with the real absolute path.  This fixes
> `aa_run_log.csv` previously logging the AA file as a relative
> `../../map.xlsm` while the data file was logged absolute.
> (2026-11-11) Restructured and expanded `README.md`: a top-level "two
> programs" table, one section per program with purpose + expected output,
> the `--program` keys for `run_aa_workbook` (`commit_save`, `reload`,
> `validate`, `auto_apply_aa`, `auto_reload_aa`), the two log files
> (`aa_run_log.csv` / `aa_event_log.csv`), and per-program setup steps
> (venv + `requirements-clean-aa.txt` / `requirements-run-aa.txt` + run).
> (2026-11-11) Reordered the README sections so "Automate running" is section
> 1 and "Purge / clean backups" is section 2 (intro table and Setup order
> swapped to match).
> (2026-11-11) Split the single `auto` program into `auto_apply_aa` and
> `auto_reload_aa`.  Both run the same commit/save -> reload -> commit/save
> cycle.  `auto_reload_aa` keeps the old behaviour (the second commit/save's
> validation failure is the success signal); `auto_apply_aa` leaves the second
> commit/save unmarked, so it uses the normal commit/save rules and a
> validation failure raises `ValidationError` and exits non-zero.  `AUTO` is
> gone; `AUTO_EXPANSION` became `AUTO_EXPANSIONS` (a dict keyed by the two
> auto action names).
> (2026-11-11) `wait_for_excel_idle` no longer raises on timeout.
> `Application.Run` is synchronous, so when the idle poll runs the macro has
> already returned; after a modal `MsgBox` is dismissed from the watcher thread
> Excel can keep reporting `Busy`/`Ready` stale, which used to fail an
> otherwise-successful run with "timed out after 300s waiting for Excel to go
> idle".  A timeout now logs a warning (with the last `Busy`/`Ready` state) and
> continues, and the default `--idle-timeout` is 10s (was 300s).
> (2026-11-11) Added a second, more detailed event log for
> `run_aa_workbook.py`: `aa_event_log.csv` next to the AA file, three columns
> (`datetime`, `event`, `phase`), created on first use then appended.  Logs the
> program start/finish, each macro's start/finish, a failed-validation signal,
> exceptions, explicit saves, and captured dialog boxes.  Writes go through the
> module global `EVENT_LOG_PATH` plus `log_event()` and are serialised by
> `_EVENT_LOG_LOCK` (the dialog watcher also logs from its own thread).
> (2026-11-11) Captured the AA workbook's real VBA source (`ListAll`,
> `SaveAll`, `Button1_Click`) from the original implementation request into a
> new stable reference `docs/aa-vba-macros.md`, linked it from
> `docs/architecture.md`, and deleted `initial-implement-message.txt`.
> (2026-11-11) Fixed the dialog click again: `DialogWatcher` now clicks the
> actual OK/Cancel button. Standard `#32770` message boxes are clicked via
> `BM_CLICK`/`WM_COMMAND`; non-standard dialogs (VBA UserForms, whose buttons
> do not carry `IDOK`/`IDCANCEL` and ignore `BM_CLICK`) are handled by locating
> the button child window and sending it a real mouse click. The watcher also
> prints the window class and child windows when it first matches a dialog,
> for diagnosis.
> (2026-11-11) Earlier attempt: click message boxes with `PostMessage`
> (`WM_COMMAND` IDOK/IDCANCEL) plus a `BM_CLICK` on the button, retrying every
> poll while the dialog is still open (the old `SendMessage` + single-shot
> approach could leave the "Save Successful" box unclicked).
> (2026-11-11) Reorganized `src/` into one package directory per tool:
> `src/clean_aa_backups/` (openpyxl) and `src/run_aa_workbook/` (pywin32), each
> with its own module and `__init__.py`. Tests now import via
> `from clean_aa_backups import clean_aa_backups` /
> `from run_aa_workbook import run_aa_workbook`.
> (2026-11-11) Split `requirements.txt` into `requirements-clean-aa.txt`
> (openpyxl) and `requirements-run-aa.txt` (pywin32) so each tool's dependency
> can be installed independently.
> (2026-11-11) Slimmed `run_aa_workbook.py`'s CLI: removed `--read-only`,
> `--no-save`, `--dry-run`, and the `--macro-<step>` overrides. Macro names are
> hardcoded in `STEPS`. The workbook is now saved explicitly after every
> successful step (commit/save, reload, validate, and each step inside `auto`)
> instead of a single end-of-run save, so the working copy is always left in a
> clean, closable state.
> (2026-11-11) `run_aa_workbook.py` now runs exactly one program per
> invocation: a required `--program {reload,commit_save,validate,auto}` option
> replaced the old run-all-by-default + `--skip` model. `plan_actions()` was
> removed and `plan_steps(actions, macro_overrides=None)` no longer takes a
> `skip` argument or a default-all actions value.
> (2026-11-06) Initial version. Created `src/clean_aa_backups.py` and its pytest
> suite. Retention: keep everything from the last 6 months, then the single most
> recent backup per sheet name per calendar quarter. Grouping is per sheet name
> (not per exact timestamp) because the three sheets of one backup are stamped a
> few seconds apart. Uses openpyxl (no live Excel automation), `keep_vba=True`
> for `.xlsm`.
> (2026-11-11) Added `src/run_aa_workbook.py` (Windows-only, pywin32/COM) to
> automate the AA workbook's VBA buttons (apply definitions, load definitions,
> run validation) instead of clicking and waiting. Macro names are placeholders
> until the real VBA procedure names are known.
> (2026-11-11) Documentation split: README is now entry-level only; full
> technical docs moved to `docs/architecture.md` (stable). Replaced the
> `08-commit-messages` clinerule with `20-git-commit-messages-wording.md`,
> `22-when-making-commits.md` and `29-github-issues.md` (skipped
> `21-git-submodules-commits-order.md` — no submodules here).
> (2026-11-11) `run_aa_workbook.py` now makes a working copy of the input
> (`<name>-working-automated-YYYY-MM-DD.xlsm`, same dir, overwritten daily)
> before running and operates only on that copy, so the VBA macros' repeated
> saves never touch the original. `--dry-run` does not create the copy.
> (2026-11-11) `run_aa_workbook.py` reworked to the real three actions —
> reload (`ListAll`), commit/save (`SaveAll`), validate (`Button1_Click`) —
> with a `DialogWatcher` thread that clicks the message boxes, and a pre-step
> that reads the data-file path from `Main`!C13 into `DATA_FILE_PATH`.
> Success is confirmed by the dialog seen (plus an mtime check on the data
> file for commit/save); validation failures capture the dialog text and the
> `AnalysisValidation` sheet.
> (2026-11-11) Added a synthetic `auto` action (commit/save -> reload ->
> commit/save) and renamed the data-file path symbols to clear, non-cryptic
> naming.
> (2026-11-11) Clarified the `auto` pass/fail rules: the second commit/save's
> expected validation failure is the success signal; all other errors fail.
> (2026-11-11) Added CSV logging: each action appends a row to
> `aa_run_log.csv` next to the AA file (datetime, program, aa_file, data_file,
> result, validation_details). `auto` logs one row with the first validation
> failure of its cycle.

## 1. Purpose

Clean old backup sheets out of AA (Excel) workbooks. Backup sheets are named
`<Name>_MMDDYY_HHMMSS`; live "main" sheets have no suffix and are never touched.

## 2. Layout

- `README.md` — entry-level overview only (links to `docs/architecture.md`).
- `docs/architecture.md` — stable technical documentation (full docs).
- `docs/project-context.md` — living working memory (this file; not stable).
- `src/clean_aa_backups/` — the clean_aa_backups tool (openpyxl, no build step).
- `src/run_aa_workbook/` — Windows-only COM automation of the AA actions
  (reload / commit-save / validate / auto_apply_aa / auto_reload_aa) with
  programmatic message-box handling.
- `tests/test_clean_aa_backups.py` — pytest suite.
- `tests/test_run_aa_workbook.py` — pytest suite for step planning, dialog
  matching, data-file-path reading, and pass/fail outcome logic (no COM
  needed, so it runs on any OS).
- `.clinerules/` — repo rules for non-interactive commands, project context,
  code style/errors, commit-message wording/process, GitHub issue references,
  and tag-message style.

## 3. Key decisions & reasoning

- **openpyxl, not a live Excel instance.** Re-saving via Excel COM is
  interface-blocking and depends on Excel not hanging; openpyxl reads/writes the
  file directly.
- **Retention applied per sheet name, not per exact timestamp.** Each backup is
  a set of sheets (`AnalysisLabels`, `ShortNames`, `AnalysisValues`) whose
  timestamps differ by seconds (e.g. `..._101031`, `..._101048`, `..._101058`).
  Grouping by the exact suffix would split a set apart, so the most recent sheet
  per name per quarter is what gets kept.
- **6-month window uses real calendar months.** `subtract_months` clamps the day
  to the target month's length (Mar 31 − 6 months = Sep 30) instead of
  approximating with `timedelta(days=...)`.
- **No build/dist step.** The scripts run straight from `src/`; there are no
  `.bat`/`.sh` wrappers.
- **Run steps go through the workbook's own VBA.** `run_aa_workbook.py` opens the
  file with `Excel.Application` (`win32com.client.DispatchEx`) and calls
  `Application.Run("'file.xlsm'!Macro")`, so it exercises exactly what the
  buttons do rather than reimplementing the logic.
- **`win32com` import is lazy.** It is imported inside a function, so `--help`
  and the pytest suite run on non-Windows machines without pywin32.
- **The three actions map to the real VBA procedures.** `reload` → `ListAll`
  (Simplified), `commit_save` → `SaveAll` (Simplified), `validate` →
  `Button1_Click` (Addon), fixed in one `STEPS` table (no CLI override).
- **`auto_apply_aa` / `auto_reload_aa` are synthetic actions.** Each expands
  to commit/save -> reload -> commit/save (a full cycle of 2x commit/save with
  a reload in between) in `plan_steps()`, so the existing per-step
  dialog/outcome handling applies.  `auto_reload_aa` tags its second
  commit/save with `AUTO_COMMIT_SECOND` so its expected `Validation Error` is
  the success signal (any other error fails); `auto_apply_aa` leaves it
  untagged, so the normal commit/save rules apply and a validation failure is
  a real failure (non-zero exit).
- **Explicit save after each successful step.** After a step's macro returns
  and its outcome is evaluated as passing, the workbook is saved
  (`workbook.Save()`) so its on-disk state is clean and it can be closed
  without Excel prompting. There is no `--read-only`, `--no-save`, or
  `--dry-run` mode: the macros save internally anyway, and dry-running is not
  meaningful for COM/VBA side effects.
- **One program per run.** The CLI requires `--program
  {reload,commit_save,validate,auto_apply_aa,auto_reload_aa}`; there is no
  default "run everything" mode and no `--skip` flag. `main()` passes
  `[args.program]` straight into `plan_steps()`.
- **Message boxes are dismissed from a background thread.** `Application.Run`
  blocks on modal `MsgBox`s, so a `DialogWatcher` thread matches them by
  title/text and clicks the actual OK/Cancel button, retrying while the dialog
  stays open. Standard `#32770` message boxes are clicked via `BM_CLICK` /
  `WM_COMMAND`; non-standard dialogs (VBA UserForms, whose buttons lack
  `IDOK`/`IDCANCEL` and ignore `BM_CLICK`) are clicked by locating the button
  child window and sending it a mouse click. Validation-error text and the
  `AnalysisValidation` sheet are captured for the failure report.
- **Pre-step #0 reads the data file path.** Cell `C13` on `Main` is read
  into the module global `DATA_FILE_PATH` (a `Path`, resolved to its absolute
  form at read time), its existence is verified, and after commit/save the
  file's mtime must advance (the "recently edited" check).
- **CSV log next to the AA file.** Each action appends one row to
  `aa_run_log.csv` (created on first use) with datetime, program, aa_file,
  data_file, result, and validation_details. `aa_file` and `data_file` are
  logged as resolved absolute paths (both are resolved at read time, so the
  same value is used throughout and written to the log). Each auto program is
  logged as one row with the first validation failure of its cycle.

## 4. Findings / gotchas

- The three sheets of one snapshot are written a few seconds apart, so the exact
  `HHMMSS` suffix is unique per sheet, not per snapshot.
- openpyxl re-saves the whole workbook; unusual elements (some charts/images/form
  controls) may not round-trip. `--dry-run` / `--backup` are the safety net.
- `Application.Run` is synchronous, but the script still polls `Application.Ready`
  / `Application.Busy` as a safety net for macros that hand work off
  asynchronously.
- The run macros must be `Public`.  They do show modal `MsgBox` prompts; the
  known ones are dismissed by the watcher, but any other modal UI (`InputBox`,
  user forms, unknown `MsgBox`) still hangs the script.

## 5. Roadmap / follow-ups

- `clean_aa_backups.py`: a `--now` override for reproducible CLI testing;
  directory recursion is already available via `-r`.
- `run_aa_workbook.py`: consider `--update-links` if the workbook prompts about
  external links; consider a watchdog timeout for unexpected modal dialogs.

## 6. Open questions

- Whether the quarter rule should also count snapshots inside the 6-month window
  (currently it does not: the 6-month keep is applied first, so a quarter can end
  up with more than one kept set if several saves fall in the recent window).
- (resolved) The VBA procedure names: `ListAll`, `SaveAll`, `Button1_Click`.
