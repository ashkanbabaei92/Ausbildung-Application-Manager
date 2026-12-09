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
function `JalaliText`), `modUtilities`, `modValidation`, `modApplications`.

## Commands

```bash
python3 TOOLS/build_vba.py          # SRC -> VBA (must be committed together)
python3 TOOLS/lint_vba.py           # lint SRC and VBA
python3 -m pytest -q TESTS          # all tests (~65 s, starts LibreOffice)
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
while that module is part of the workbook** - import all five `VBA/*.bas` modules and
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
   `?modTestSheet.TestCalendarSheetReport()` - `PASS: 55 checks`.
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
