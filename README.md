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
`modValidation`, `modApplications`. Import all six `VBA/*.bas` files.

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
   is unchanged; only use in a `Const` expression would no longer compile. Nothing in
   the repository does that. Reason: a `Const` that points to a constant of another
   module did not compile in LibreOffice Basic.
4. Not part of this step: migration of old status values in existing Excel data,
   changes to sheets or CRUD, transactional rollback.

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

## Manual test in Excel (please run once)

1. New workbook, press Alt+F11, then File > Import File and import all `VBA/*.bas`
   (and optionally `TESTS/vba/*.bas` after `python3 TOOLS/build_vba.py --src TESTS/vba --out /tmp/t`).
2. Debug > Compile VBAProject. **Expected: no error.** If one appears, send the
   message and line.
3. Save as `.xlsm`. In the Immediate window (Ctrl+G) run
   `?modCalendar.CalendarSelfTestReport()` (about a minute) - expected `PASS: 100023 checks`;
   `?modTestCore.TestCoreReport()` - `PASS: 123 checks`;
   `?modTestSheet.TestCalendarSheetReport()` - `PASS: 55 checks`;
   `?modTestStatus.TestStatusReport()` - `PASS: 237 checks`.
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
