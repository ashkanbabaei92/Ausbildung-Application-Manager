# Ausbildung-Application-Manager
Excel VBA Bewerbungsmanagementsystem für Ausbildungsplätze in Deutschland

## Repository layout

| Path | Content |
|------|---------|
| `SRC/*.bas` | VBA modules, UTF-8 source (edit these) |
| `VBA/*.bas` | Generated, ASCII-only, CRLF modules for import into Excel (do not edit; `TOOLS/build_vba.py`) |
| `TOOLS/` | `build_vba.py` (SRC -> VBA), `lint_vba.py` |
| `TESTS/` | Python reference, pytest tests, LibreOffice runner, VBA test modules (`TESTS/vba/`) |

Modules: `modCalendar` (Jalali/Gregorian library), `modCalendarSheet` (worksheet
function `JalaliText`), `modUtilities`, `modStatus` (application statuses),
`modValidation`, `modApplications`, `modStatusMigration` (read-only dry run of the status
migration, phase 4). Import all seven `VBA/*.bas` files.

## Application statuses: `modStatus`

`modStatus` is the single source of truth for the status names. No other module may
write a status as a string literal (checked by `TESTS/test_status.py`).

| Official status (display order) | Kind | Constant / function |
|---|---|---|
| `Entwurf` | open | `STATUS_DRAFT` |
| `Beworben` | open | `STATUS_APPLIED` |
| `Eingangsbestätigung` | open | `StatusConfirmation()` |
| `Rückfrage` | open | `StatusInquiry()` |
| `Vorstellungsgespräch` | open | `StatusInterview()` |
| `Probearbeit` | open | `STATUS_TRIAL_WORK` |
| `Zusage` | closed | `STATUS_OFFER` |
| `Absage` | closed | `STATUS_REJECTED` |
| `Zurückgezogen` | closed | `StatusWithdrawn()` |
| `Keine Antwort` | closed | `STATUS_NO_RESPONSE` |

Names with umlauts are functions because the generated ASCII modules cannot contain
them in a `Const`.

Public interface (all pure, no worksheet access, never raise):

| Function | Meaning |
|---|---|
| `OfficialStatuses()` | all 10 statuses in display order (0-based array, fresh copy per call) |
| `OfficialClosedStatuses()` / `OfficialOpenStatuses()` | the 4 closed / the 6 open statuses |
| `IsOfficialStatus(v)` | `v` is an official status |
| `IsOfficialClosedStatus(v)` / `IsOfficialOpenStatus(v)` | closed / open (open = official and not closed) |
| `IsDraftStatus(v)` | `v` is `Entwurf` (only status allowed without application date) |
| `IsDecisionStatus(v)` | `Zusage` or `Absage` (response date is filled automatically) |
| `CanonicalStatus(v)` | official spelling (`"absage"` -> `"Absage"`), `""` if unknown |
| `InitialStatusFor(hasDate)` | `Beworben` with application date, else `Entwurf` |

Rules: comparison is case-insensitive and ignores leading/trailing blanks (not tabs);
an unknown value, `Empty`, `Null`, a number, an array or an error value is never an
error - `Is*` return `False`, `CanonicalStatus` returns `""`. An unknown status is
neither open nor closed.

Dependencies: `modStatus` -> `modUtilities` only. `modApplications` (default lists,
initial status, draft/decision handling) and `modValidation` (draft rule) depend on
`modStatus`. `modUtilities`, `modCalendar`, `modCalendarSheet` do not (no cycle).

Design decisions and limits:

1. The sheet `Listen` may still replace the status lists at run time
   (`modApplications.GetStatuses` / `GetClosedStatuses`, unchanged). `modStatus` answers
   only for the **built-in** statuses. Behaviour that is tied to a name
   (`Entwurf` without date, `Zusage`/`Absage` fill the response date) therefore keeps
   working with these names even if the sheet list is edited; a custom status from the
   sheet is valid for validation but is unknown to `modStatus`.
2. `modApplications.DefaultStatuses` / `DefaultClosedStatuses` keep their names and now
   return the `modStatus` lists. `IsClosedStatus` / `IsClosedStatusIn` still use the
   (possibly customised) sheet list, not `modStatus`.
3. `modApplications.APP_DEFAULT_STATUS` was a `Const` and is now a parameterless
   `Function` with the same value (`Beworben`). Calling code `x = APP_DEFAULT_STATUS`
   is unchanged. **Audit result (phase 3b):** the only reference in the repository is the
   definition itself and one test check; nothing uses it in a `Const` expression, as an
   `Optional` default value or in a `Select Case` label, so nothing breaks today.
   Keeping it a `Const` was tried in LibreOffice Basic (VBA mode) and does **not**
   work: `Public Const X As String = modStatus.STATUS_APPLIED` (qualified or not) makes
   the whole module uncompilable - even a function that never reads `X` returns nothing.
   A literal `Const X = "Beworben"` compiles, but would put a second copy of the status
   name outside `modStatus` and defeat its purpose (single source of truth). This is
   pinned by `test_cross_module_const_is_not_possible_in_libreoffice_basic`. Whether
   **Microsoft Excel** accepts the cross-module `Const` was not tested (no Excel
   available); it is likely, but not assumed. Decision: keep the `Function`. Limit: it
   cannot be used where VBA needs a compile-time constant (a `Const` declaration or an
   `Optional ... =` default value). `Case` labels may be function calls, so they are fine.
   Name and value were not changed.
4. Not part of this step: migration of old status values in existing Excel data,
   changes to sheets or CRUD, transactional rollback.

## Custom statuses and the sheet "Listen" (audit result, phase 3b)

Measured behaviour, pinned by `modTestStatus.TestCustomStatusSheetReport` (45 checks,
LibreOffice) - nothing was changed in the program for this audit:

| Question | Behaviour |
|---|---|
| Is a custom status accepted? | Yes, if it is in column A of `Listen` (case-insensitive); it is stored in the spelling of the sheet. It needs an application date (only `Entwurf` is exempt). |
| `GetStatuses` / `GetClosedStatuses` | Unchanged: the sheet columns A / B (read up to the first blank cell, max. 50 entries); official lists only if the column is empty. |
| `IsClosedStatus` / `IsClosedStatusIn` | Follow the **sheet** closed list. A custom status is open unless it is in column B. |
| What does `modStatus` say about a custom status? | Unknown: not official, not open, not closed, `CanonicalStatus` = `""`. It is never treated as official. |
| Name-tied behaviour (`Entwurf` without date, `Zusage`/`Absage` fill the response date) | Works with the official names even if the sheet list is customised. |

Inconsistencies found (documented, **not** fixed because a fix would change behaviour):

1. **Two definitions of "closed".** If an official closed status (e.g. `Zurückgezogen`)
   is missing from column B, `modApplications.IsClosedStatus` says *open* while
   `modStatus.IsOfficialClosedStatus` says *closed*. New code must decide which one it
   needs; for per-user lists use `IsClosedStatus`, for the built-in meaning use `modStatus`.
2. **Official status missing from column A is rejected** by `AddApplication` /
   `SetApplicationStatus` ("Status ist nicht in der Liste"), although it is official.
   If `Entwurf` is removed, a new application without status and date cannot be saved,
   but `PrepareNewApplicationRow` still writes `Entwurf` into the row.
3. **A row with an unknown legacy status cannot be edited.** `UpdateApplication`
   validates the merged record, so even a change of the notes is rejected with
   "Status ist nicht in der Liste: ..." until the status is set to a listed value with
   `SetApplicationStatus`. The stored value is never overwritten silently (verified).
4. A blank cell inside column A/B ends the list; entries below the gap are ignored.

## Status migration dry run: `modStatusMigration` (phase 4, READ-ONLY)

**The real migration is NOT implemented.** `modStatusMigration` only *looks* at the status
column of `Bewerbungen`, classifies every value and returns a report as a `String`. It writes
no cell, formula, format or stamp (also not "Geändert am"), adds/removes/renames no row or
sheet, creates no backup, file or report sheet and does not touch application settings
(`BeginFastMode` is not used). `TESTS/test_status_migration.py` enforces this: a static scan
of the source for write statements, and a before/after comparison of **every cell (value and
formula) of every sheet**, the sheet names and the sheet count around the real dry run.

Run it (Immediate window, or from a wrapper):

```vba
?modStatusMigration.StatusMigrationDryRunReport()
```

Layout facts taken from the code (not only from the plan): sheet `Bewerbungen` (`SH_APPLICATIONS`),
header row 4, data from row 5 (`DATA_FIRST_ROW`), ID = column 1 (`A`), status = column 10 (`J`,
`APP_COL_STATUS`); allowed statuses = sheet `Listen`, column A, from row 5, max. 50, first blank
cell ends the list (`modUtilities.GetListValues`). A row is examined if it has an ID, a formula in
the status cell or a non-blank status; completely blank rows are skipped.

Classes (each examined row gets exactly one; the counts add up to `Total`):

| Class | Rule | Proposal |
|---|---|---|
| Unchanged | exact (binary) official spelling | none |
| Normalizable | the *normalised key* equals the key of **exactly one** official status and that status is in `Listen` column A | the official spelling |
| Explicit Mapping | listed in a confirmed mapping table (`ApprovedStatusMap`, **empty** today; a table can be passed to `StatusMigrationDryRunReport` / `StatusMigrationScan`) and the target is in `Listen` column A | the mapped target |
| Custom | entry of `Listen` column A that is not official (also when it equals the text only after normalisation) | none, kept |
| Unknown | matches nothing; also every number, date, Boolean, error value, array and **formula** | none, kept, manual review |
| Empty | no value, `""` or whitespace only; no default status is assigned | none, kept |
| Ambiguous | more than one possible target (two official statuses with one key, an official **and** a custom status, two different custom statuses, a mapping table with two targets) | none, manual review |
| Target Not In List | the unique target is not in `Listen` column A | none |

Normalised key = whitespace collapsed (blank, tab, CR/LF, non-breaking blank and other Unicode blanks
trimmed and merged into one blank) + umlauts folded (`ä ö ü ß` and the decomposed forms to `ae oe ue ss`) +
lower case. **No similarity or prefix matching**: `Zusicherung`, `Ruckfrage`, `Absagen`, `KeineAntwort`,
`Eingeladen` are Unknown. A custom list entry such as `ABSAGE` (same key as `Absage`, other spelling) makes
`absage` Ambiguous, not convertible. Only the exact official spelling counts as "official" for the custom
test, so such a colliding entry is a custom entry, not an invisible duplicate.

Report: summary (`Total`, `Unchanged`, `Normalizable`, `Explicit Mapping`, `Custom`, `Unknown`, `Empty`,
`Ambiguous`, `Target Not In List`, `Proposed Changes`, a consistency line, unknown values by kind) and one
detail line per row `row | ID | "current" -> "proposed" | class | kind | reason` for all proposed changes,
ambiguous, target-missing, unknown and empty rows, plus the distinct custom values with their frequency.
Tabs and non-breaking blanks are shown as `[TAB]` / `[NBSP]`; the current value of a formula cell is the
formula text. Missing sheet `Bewerbungen`/`Listen`, missing ID or status header, an empty status list or an
invalid mapping table return a text beginning with `DRY RUN ABORTED:` and the reason (nothing is created).

Design: pure classifier `ClassifyStatus` (+ `ClassifyStatusWith`, where the list of official spellings is a
parameter so that the "two official statuses, one key" rule can be tested), worksheet reader
`StatusMigrationScan`, report builder, entry point. It depends on `modStatus`, `modUtilities`,
`modApplications` (column numbers, headers); nothing depends on it. The four inconsistencies documented in
phase 3b are **not** changed.

## Plan: migration of old status values (NOT implemented)

Status: **design; only step 3 (the read-only dry run, see above) exists.** No cell is changed by any
code. This section is the agreed starting point for the next phase.

### Facts and what is missing

* Status is stored in sheet `Bewerbungen`, column 10 (`J`, `APP_COL_STATUS`), data from
  row 5 (header row 4), plain text, one value per application row.
* Allowed values: sheet `Listen`, column A (all statuses) and B (closed statuses), values
  from row 5, at most 50, first blank ends the list. Fallback: the official lists.
* Writes go through `UpdateApplication` / `SetApplicationStatus` (validated, sets
  "Geändert am", fills the response date for `Zusage`/`Absage`) or `PrepareNewApplicationRow`.
  A migration must **not** use them (side effects, rejection of unknown legacy values).
* **No Excel workbook is part of the repository** (`*.xlsm`/`*.xlsx` are git-ignored) and the
  modules that create the sheets (setup/main) are not in the repository either. The layout
  above is derived from the constants in `modUtilities` / `modApplications` and was only
  tested in synthetic LibreOffice workbooks. **Which old spellings really exist in the
  users' files is unknown - no old value was assumed.** The mapping table below is a
  proposal, to be confirmed against a real file before anything is written.

### Classification (applied to every non-empty status cell)

| Class | Rule | Action |
|---|---|---|
| A. unchanged | exact (case-sensitive) official spelling | nothing |
| B. normalisable | differs from an official status only by case, leading/trailing blanks, non-breaking/tab/double blanks, or ASCII umlaut transliteration (`ae/oe/ue` for `ä/ö/ü`, e.g. `Rueckfrage`, `Zurueckgezogen`) - deterministic, no guessing | convert to the official spelling |
| C. explicit mapping | listed in a user-confirmed mapping table (`alt` -> `neu`), never a built-in guess | convert |
| D. custom | equals an entry of column A of `Listen` that is not official | keep (counted, reported) |
| E. unknown | none of the above (also formulas, errors, numbers) | keep, list with row and ID |
| F. empty | no status | keep, list (may be filled by a later, explicit decision) |

A converted value must also be in column A of `Listen`; otherwise the row is reported as
"target not in list" and **not** converted (it would fail validation afterwards).
Custom statuses and unknown values are never deleted, renamed or overwritten.

### Steps

1. **Pre-checks (abort on failure):** sheets and headers match `AppHeaders`; sheet not
   protected; no active filter hiding rows is *assumed* - all rows are read; `Listen`
   lists readable.
2. **Backup first:** `ThisWorkbook.SaveCopyAs` to `<name>_backup_YYYY-MM-DD_HHMMSS.xlsm`
   next to the file. If the copy cannot be created or is empty, **stop** - nothing is changed.
3. **Dry run (default, read-only):** classify all rows and show/write a report:
   counts per class (A unchanged / B+C convertible / D custom / E unknown / F empty /
   target-not-in-list), plus a list `ID | row | old value | new value` and the list of
   unknown values with their frequency. Running it twice gives the same report.
4. **Confirmation:** the real run needs an explicit "Yes" after the dry-run report; the
   report shows how many cells will change.
5. **Apply:** keep an in-memory copy of the old values of column J; change only the cells
   of classes B/C, only column J, as plain text, without touching other columns (the
   "Geändert am" stamp is **not** updated unless the owner decides otherwise - open
   decision). Write cell by cell with an error handler.
6. **Cancel / error:** on any error the old values from the in-memory copy are written
   back and the backup file is reported. This is a best-effort undo for the one column,
   **not** the general rollback system (out of scope); the backup is the real safety net.
7. **Verification:** re-run the classification: convertible count must be 0 (idempotent),
   unchanged + custom + unknown + empty must equal the number of rows, and the total row
   count must be identical.

### Limits and prerequisites

* A real user workbook is required to confirm the legacy spellings; without it only the
  deterministic class B can be defended.
* Semantic renames (e.g. "Eingeladen" -> `Vorstellungsgespräch`) are decisions of the
  owner and only happen through the explicit mapping table (class C).
* Class B/C conversion assumes the target status exists in `Listen`; the migration does
  not edit `Listen`.
* Excel itself was not available: the plan, the classification and its tests must be
  re-run in Microsoft Excel before use on real data.

## Commands

```bash
python3 TOOLS/build_vba.py          # SRC -> VBA (must be committed together)
python3 TOOLS/lint_vba.py           # lint SRC and VBA
python3 -m pytest -q TESTS          # all tests (~70 s, starts LibreOffice)
python3 TESTS/lo_vba_runner.py      # VBA self tests in LibreOffice (~50 s)
```

Requirements for the LibreOffice tests: `soffice` and the system `python3-uno`.
Without them the LibreOffice-based pytest file is skipped (not failed).

## Persian date column: `JalaliText`

The column "Bewerbungsdatum (persisch)" of sheet "Bewerbungen" contains the formula

```
=IF(M5="","",JalaliText(M5))
```

`JalaliText` is a VBA user-defined function in `modCalendarSheet`. **It exists only
while that module is part of the workbook** - import all six `VBA/*.bas` modules and
save as `.xlsm`. Without the module the cell shows `#NAME?`.

```
JalaliText(dateValue [, format [, persianDigits]])
```

| Input `dateValue` | Result |
|---|---|
| date / serial number (time part ignored) | Jalali text, default `YYYY/MM/DD`, e.g. `1405/09/16` |
| German text `DD.MM.YYYY`, `D.M.YY`, `YYYY-MM-DD` | converted |
| Jalali text `YYYY/MM/DD` (year 1200-1600) | returned in the requested format |
| Persian / Arabic-Indic digits | accepted everywhere |
| empty cell, `""`, blank text | `""` (empty text) |
| invalid text (`31.02.2026`, `1404/12/30`, `abc`), `0`, negative, Boolean, date outside the Jalali table | `#VALUE!` |
| error value (e.g. `#N/A`) | passed through (Excel, see limits) |

`format` uses the letters of `modCalendar` (`YYYY`, `YY`, `MM`, `M`, `MMMM` month name,
`DD`, `D`, `DDDD` weekday name). Use `""` for the default format. `persianDigits`
`TRUE` returns Persian digits (default `FALSE`, so the text sorts and can be parsed back).

Example: `=JalaliText(A1,"D MMMM YYYY")` for 07.12.2026 gives `16 آذر 1405`.

`modApplications.JalaliFormulaR1C1` returns the formula text that is written into
the sheet (`FormulaR1C1` always uses English function names and `,`, independent of the
Excel language).

## Testing limits (LibreOffice vs. real Excel)

**Everything was verified in LibreOffice's Basic interpreter (VBA mode) only; Microsoft
Excel was not available.** LibreOffice proves the logic and the worksheet integration
in an independent engine, but it is not Excel. Known differences, all found while testing:

1. **Error display.** A UDF returning `CVErr(2015)` shows a real `#VALUE!` in Excel; in
   LibreOffice the cell contains the text `Error 2015` (error code 0). The tests accept
   exactly these two representations.
2. **Skipped argument** `=JalaliText(A1,,TRUE)`: LibreOffice passes `0` for the skipped
   slot (result `#VALUE!`); Excel passes *Missing* (default format used). Write
   `=JalaliText(A1,"",TRUE)` to be portable. The Excel path is only tested at VBA level.
3. **Error in the input cell** (`=NA()`): LibreOffice gives the UDF `Range.Value = 0`, so
   the result is `#VALUE!`; Excel gives the UDF the `#N/A` error and `JalaliText` returns it
   unchanged (tested at VBA level only).
4. **Macros as cell functions** are only active in LibreOffice after a document is
   saved and re-loaded; the tests do exactly that.
5. LibreOffice Basic raised error 91 for `v = v(i)` on a Variant array; the module avoids
   that pattern (it copies through a temporary variable). How Excel treats that pattern
   was not checked.
6. The VBA editor of Excel (compile errors, `Option Explicit`, name clashes) was not run.
   Lint and build checks are static approximations only.
7. **Phase 5 preflight (measured, not assumed).** In LibreOffice `Worksheet.FilterMode` and
   `Worksheet.ListObjects` raise run-time error 423; `AutoFilterMode`, `ProtectContents`,
   `Workbook.ProtectStructure`, `Rows(n).Hidden` and `Range.Locked` work. The preflight therefore
   reports *Filter applied (sheet)* and *Filter applied (table)* as **Unknown** in LibreOffice (never
   `No`), and the cause of hidden rows as **Unknown** instead of guessing manual vs. filter. The tests
   accept `Unknown` exactly where the host cannot tell, and expect `Yes`/`No`/`Manual`/`Filter and/or
   manual` where it can. The Excel-only values are tested through the pure seam
   `ApplyFilterStates` / `ApplyProtectionStates` (they receive what Excel would return), **not** through
   a real Excel `FilterMode` / `ListObjects` / table-filter call. Still untested in real Excel: Table
   (ListObject) filters, `FilterMode` with a real filter, and whether Excel returns exactly these
   values for hidden rows set by a filter.

## Manual test in Excel (please run once)

1. New workbook, press Alt+F11, then File > Import File and import all `VBA/*.bas`
   (and optionally `TESTS/vba/*.bas` after `python3 TOOLS/build_vba.py --src TESTS/vba --out /tmp/t`).
2. Debug > Compile VBAProject. **Expected: no error.** If one appears, send the
   message and line.
3. Save as `.xlsm`. In the Immediate window (Ctrl+G) run
   `?modCalendar.CalendarSelfTestReport()` (about a minute) - expected `PASS: 100023 checks`;
   `?modTestCore.TestCoreReport()` - `PASS: 123 checks`;
   `?modTestSheet.TestCalendarSheetReport()` - `PASS: 55 checks`;
   `?modTestStatus.TestStatusReport()` - `PASS: 238 checks`;
   `?modTestStatusMigration.TestStatusMigrationPureReport()` - `PASS: 361 checks`.
   `?modTestStatusMigration.TestStatusMigrationPreflightPureReport()` - `PASS: 84 checks`.
   (`TestStatusMigrationPreflightSheetReport` writes test data into `Bewerbungen`/`Listen`: run it only in a
   scratch workbook; expected `PASS: 212 checks, 17 scenarios`, with `Unknown` replaced by real values where
   Excel can tell.)
4. In an empty sheet type into A1 `07.12.2026` (or a real date) and in B1 `=JalaliText(A1)`.
   Expected `1405/09/16`, no `#NAME?`.
5. Check further: A1 empty -> B1 empty; A1 `31.02.2026` -> `#VALUE!`;
   A1 `1403/12/30` -> `1403/12/30`; A1 `۰۷.۱۲.۲۰۲۶` (Persian digits) -> `1405/09/16`;
   `=JalaliText(A1,"D MMMM YYYY")` -> `16 آذر 1405`;
   `=JalaliText(A1,"",TRUE)` -> Persian digits; `=JalaliText(A1,,TRUE)` -> default format
   with Persian digits (the Excel-only path); A1 `=NA()` -> `#N/A`.
6. Change the date in A1 - B1 must recalculate. Set a German-language Excel / Windows
   region: results must be identical (the function is locale independent).
7. Add an application with `modApplications.AddApplication` (needs sheets `Bewerbungen`,
   `Listen`) and check the Persian date column.


### Phase 5 preflight: manual Excel checklist (scratch workbook only, never your real file)

Status: **NOT yet verified in real Microsoft Excel.** LibreOffice cannot answer `FilterMode` / `ListObjects`
(error 423 -> `Unknown`); Excel can. Work on a copy, e.g. `Preflight_Test.xlsm`. Every expected value below is
derived from the code and from LibreOffice measurements; none of it has been observed in Excel yet.

A. Compile
1. New workbook, Alt+F11, File > Import File: the 7 files `VBA/*.bas` (never `SRC/*.bas`: those are UTF-8 sources
   and are not importable). Then build the 4 test modules into any folder you like
   (`python3 TOOLS/build_vba.py --src TESTS/vba --out <folder>`; on Windows `python TOOLS\build_vba.py ...`) and
   import `<folder>/*.bas`. `VBA/*.bas` is generated from `SRC/*.bas`; `python3 TOOLS/build_vba.py --check`
   must say `BUILD OK: 7 module(s)`.
2. Debug > Compile VBAProject. Expected: no message. (Earlier a module-level `Private m_Scen` after the first
   procedure would have failed here with "Only comments may appear after End Sub..."; `lint_vba.py` now reports
   it as E012.) Send me the message + line if anything appears.
3. Immediate window (Ctrl+G): `?modTestStatusMigration.TestStatusMigrationPreflightPureReport()` -> `PASS: 84 checks`.

B. Sheets and test data
4. Create two empty sheets named exactly `Bewerbungen` and `Listen` (the workbook has no setup routine; without
   them the sheet test returns `FAIL: sheets missing`). Then run
   `?modTestStatusMigration.TestStatusMigrationPreflightSheetReport()` once (expected
   `PASS: 212 checks, 17 scenarios`; values that were `Unknown` in LibreOffice may be real in Excel - a FAIL that only
   concerns Unknown vs Yes/No is a test-expectation question, report it, do not edit anything).
   **This test is destructive (measured in LibreOffice).** It writes the headers into row 4 of `Bewerbungen`,
   overwrites `Listen` A5:A54 / B5:B54 (A = the 10 official statuses + the custom status `Wartelist`;
   B = `Zusage`, `Absage`), and at the end CLEARS `Bewerbungen` A5:U3010. It resets the sheet to a NEUTRAL state (no
   AutoFilter, no protection, no hidden row, all status cells locked, workbook structure unprotected) - not to the state
   you had before. It restores no data. Other `Listen` columns and everything below row 3010 are not touched, but
   an ID or status value in column A or J of `Bewerbungen` below row 3010 makes the test FAIL (the dry run correctly
   aborts on it; measured with A3201).
   Consequently: run it only on a disposable workbook, and before the manual states (C). Afterwards `Bewerbungen`
   has headers but no data rows: type the data for C yourself (step 5).

C. Manual states - for each, run the dry run and look at the preflight block of the report
   (Immediate window: `?modStatusMigration.StatusMigrationDryRunReport()`; the report contains the preflight block;
   the Immediate window keeps only the last ~200 lines - with the 8 test rows the report is about 50 lines).
   Save the scratch workbook as `.xlsm` first.
   Before each run, note: sheet count/names, a few cell values/formulas, hidden rows, filter, protection.
5. Baseline. Enter 8 data rows: `A5:A12` = `B-0001`..`B-0008`, `J5:J12` = statuses such as `Beworben`, `beworben`,
   `Absage`, `Absage`, `Entwurf`, `Unbekannt`, `Absage`, `Zusage`. No filter, no protection -> "Filter applied"
   `No`, protection `No`, "Status cells locked" `All Locked` (cells are locked by default).
6. AutoFilter on (select A4, Data > Filter) but nothing filtered -> AutoFilter = Yes, "Filter applied (sheet)" = No,
   "Filter applied" = No.
7. Filter the Status column (for example only `Absage`) so some of rows 5-12 disappear -> "Filter applied (sheet)" =
   Yes, hidden rows counted, **those rows are still read and classified** (Rows read / classified stay 8); the cause
   is reported as `Filter and/or manual`, never guessed as manual.
8. Remove the filter and the AutoFilter (Data > Filter off); hide 2 rows by hand inside the data rows (e.g. rows 6
   and 9: right-click > Hide) -> hidden rows = 2, cause exactly `Manual` (Excel can read the filter state, and there
   is no filter). `Unknown` here would be unexpected: report it. Rows hidden outside the data rows are not counted.
9. ListObject: first switch the sheet AutoFilter off (so that sheet filter and table filter are not mixed). Select A4:U12,
   Insert > Table (header row yes), filter one table column so rows disappear -> "Filter applied (table)" = Yes and
   "Filter applied" = Yes. Clear the table filter -> "Filter applied (table)" = No (not Unknown). Also note and report
   what "Worksheet AutoFilter" and "Filter applied (sheet)" show while a table filter is active (not yet observed).
   Afterwards convert the table back to a range (Table Design > Convert to Range) and unhide all rows.
10. Sheet protection: Review > Protect Sheet (no password) -> worksheet protected = Yes. Unprotect afterwards.
11. Locked state of the Status cells of the data rows read (J5:J12; Format Cells > Protection): all Locked ->
    "All Locked"; unlock all of them -> "All Unlocked"; unlock only some of them -> "Mixed". Cells outside the rows read
    do not count. Re-lock afterwards.
12. Workbook structure: Review > Protect Workbook (Structure) -> structure protected = Yes. Unprotect afterwards.
13. Abort: type any value into column A (ID) or column J (Status) far below the expected range (e.g. `A5000` or
    `J5000`; the expected range is rows 5-3004, row 3004 is still fine, row 3005 aborts) -> the dry run must ABORT
    with `DRY RUN ABORTED: ... outside the expected range`. Values in other columns (e.g. company in B5000, notes,
    the Jalali date column) are NOT checked and do NOT abort (measured: B, N, S, U); a whitespace-only status or a
    formula that returns "" below the range does not abort either. Remove the value afterwards.

D. Before/after comparison (do this for steps 5-12)
14. Before the run: note sheet names/count; `?ThisWorkbook.Worksheets.Count`; hidden-row list; filter on/off;
    protection and Locked state. For the cell content do not use a length checksum such as
    `=SUMPRODUCT(LEN(...))` (it cannot see `beworben` -> `Beworben`, and a helper sheet changes the sheet count);
    print the Status and "Geaendert am" cells instead, before and after, and compare the two printouts:
    `For Each c In ThisWorkbook.Worksheets("Bewerbungen").Range("J5:J60,U5:U60").Cells: If c.Formula <> "" Then Debug.Print c.Address(0, 0), c.Formula: Next c`
    (one line in the Immediate window; not yet run in Excel - if it does not parse, put the loop into a scratch Sub). Changing a filter, hiding a row or protecting makes the workbook "dirty":
    press Ctrl+S after setting up each state and BEFORE the run, then `?ThisWorkbook.Saved` must be `True`.
    Control: ask `?ThisWorkbook.Saved` twice without running anything; if it flips to `False` by itself
    (volatile formulas), the Saved check is meaningless for that workbook.
15. Run the dry run. After it: the same values must be identical, no new sheet, rows still hidden / still
    filtered (the dry run must not clear the filter or unhide rows), protection unchanged, Status cells still
    Locked/Unlocked as before, no value in `Status` or `Geaendert am` changed, and `ThisWorkbook.Saved` still True
    (the dry run must not make the file dirty).
16. Report each step as pass/fail with the text of the preflight block.
