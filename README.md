# PH Roster Planner

[![CI](https://github.com/chuanseng-ng/roster-planning/actions/workflows/ci.yml/badge.svg)](https://github.com/chuanseng-ng/roster-planning/actions/workflows/ci.yml)
![Platform: Windows desktop Excel](https://img.shields.io/badge/platform-Windows%20desktop%20Excel-217346)
![Excel VBA](https://img.shields.io/badge/macros-Excel%20VBA-185C37)
![Python 3.13](https://img.shields.io/badge/reference%20engine-Python%203.13-3776AB)

An Excel workbook with macros that plans the active and standby staff roster for every Singapore public-holiday date in a year. It never breaks a rule on its own: any slot it cannot fill within the rules is left as a GAP and listed for you to decide.

The roster logic exists twice: in VBA inside the workbook, and in Python as a tested reference. A build script assembles the workbook from the files in this repository and checks the VBA against the Python results.

## Status

- The first Windows build (round 1) completed and the workbook's built-in self-test passed on all 9 scenarios, so the VBA reproduced the Python reference results at that time.
- The second round of requirements is complete: the Title column is gone from Staff; special coag is one active person per date; a yearly cap on active dates (rule 8); per-person night patterns and weekday and holiday opt-outs (rules 7, 9 and 10); and a randomised tie-break between equally fair people. Each change exists in the Python reference, the VBA, both builders, the fixtures and the tests.
- The VBA of PR 2, PR 3 and PR 4 has not run yet: these changes were written without Excel. The next Windows build is its first run, and it should print `PASS: 15 scenarios`. Until then treat the VBA as unconfirmed.
- The Python tests and the VBA source checks run automatically on every push (the CI badge above).
- The buttons (Expand long weekends, Generate roster, Apply approvals, Start new year) have not yet been confirmed in everyday use. The self-test exercises the roster logic in memory, not the reading and writing of your sheets.
- The 2027 holiday dates in the sample data are unverified. Check them against the official MOM list before relying on a roster.

## What it produces

Each holiday date gets 7 people: 5 active (Day 1, Day 2, Evening, Night 1, Night 2) and 2 standby. This is the Roster for the sample year, with fictional staff:

![Sample roster for the sample year](docs/images/roster-sample.png)

When a rule cannot be met, the slot is left as GAP and the Review sheet says why and who could be approved into it:

![A GAP on the Roster and its Review row](docs/images/gap-review-sample.png)

Both pictures are drawn from the expected results in `fixtures/`, not captured from Excel. In the workbook, GAP cells are pink and exceptions you approved are yellow.

## How it works

```mermaid
flowchart LR
    subgraph Inputs
        Staff
        Holidays
        LastYear
        Leave
        Settings
    end
    Holidays -. Expand long weekends .-> Holidays
    Inputs --> Gen([Generate roster])
    Gen --> Roster
    Gen --> Review
    Gen --> Summary
    Review -- you type a name in Approve --> Apply([Apply approvals])
    Apply --> Roster
    Roster -. Start new year .-> LastYear
```

| Sheet | Kind | What it holds |
| --- | --- | --- |
| Staff | Input | 8 columns: Name, Senior (Y/N), Role (comma-separated; `Special Coag` marks special coag staff), Cannot do (Day, Evening, Night), Two nights then two off (Y/N), Night-off-night-off (Y/N), Not on weekdays (for example `Sat, Sun`), Not on holidays (holiday names from the Holidays sheet, comma-separated) |
| Holidays | Input | Holiday name, Date, Added (Y on rows the long-weekend button created) |
| LastYear | Input | Who was rostered on each holiday last year |
| Leave | Input | Staff name, From date, To date, Shift (All, Day, Evening, Night) |
| Settings | Input | Year, number of slots of each kind, a Y/N switch per rule (rules 1, 2, 4 to 10), Max active dates (the yearly cap used by rule 8), and Seed and Seed used (the random tie-break, see below): 18 keys |
| Roster | Output | One row per date with the person in each slot |
| Review | Output | One row per GAP: rule not met, reason, candidates, and an Approve column for you |
| Summary | Output | Per person: active slots, eligible dates, ratio, standby slots; plus the spread |

Hovering over cell A1 on any sheet shows a short note on what that sheet is for.

### Rules

The macro never breaks these. Rules 1, 2, 4, 5, 6, 7, 8, 9 and 10 can each be switched off on the Settings sheet (rule 3 cannot). Switching rule 7 off also ignores the two night options on the Staff sheet; switching rule 9 or 10 off ignores the Not on weekdays or Not on holidays column.

| # | Rule |
| --- | --- |
| 1 | Each group (day + evening; night) has a senior in an active slot. |
| 2 | Each date has exactly one special coag person in an active slot, in either group. A second special coag person may not be active on that date. If none can be active, one holds a standby slot (either one). |
| 3 | A person fills at most one slot per date. |
| 4 | Anyone active on a holiday last year (matched by holiday name) is not active on that holiday this year. They may be standby. |
| 5 | A person on leave is not placed in that shift or its standby. Shift All blocks the whole date. |
| 6 | A person is never placed in a shift listed in their Cannot do column, or its standby. |
| 7 | Rest after night. Within a run of consecutive calendar days, the day after an active night is off (standby is allowed), and a person has only one night in the run. With Two nights then two off = Y, a second night on the next day is allowed, and then the next two days are off; never three nights in a row. With Night-off-night-off = Y, another night is allowed later in the same run once the required rest has been taken. After the rest, day and evening slots are allowed again. Standby slots are never blocked by this rule, and an approved later cell is never pushed into a breach by a night the generator places. |
| 8 | A person holds an active slot on at most Max active dates dates in the year (Settings, default 3). Standby does not count; approved exceptions do. |
| 9 | A person takes no active slot on a weekday listed in their Not on weekdays cell. Standby is allowed. An opted-out date is not an eligible date for fairness. |
| 10 | A person takes no active slot on a date whose holiday name is listed in their Not on holidays cell. Standby is allowed. An opted-out date is not an eligible date for fairness. |

Fairness decides who is tried first: the person with the lowest ratio of active slots so far to eligible dates this year, then the fewest standby slots, then a seeded pseudo-random rank (see "Random tie-break" below), and only then name. In the sample year the spread between the highest and lowest ratio is 0.1750, with 25 seniors among the 30 fictional staff.

When several rosters have the same number of GAPs, the planner prefers the one with fewer GAPs in active slots, and then the one that keeps the senior and special coag rules satisfied (using the standby fallback for special coag where needed).

## Requirements

- Windows with desktop Excel 2016 or later, including Microsoft 365. Excel for the web cannot be used for the build.
- Excel must trust access to the VBA project. In Excel: File > Options > Trust Center > Trust Center Settings > Macro Settings, tick "Trust access to the VBA project object model", click OK, then close Excel.

The finished workbook can be copied to any Windows PC with desktop Excel; only the build needs the trust setting.

## Build

Open PowerShell in the repository folder and run:

```bash
powershell -ExecutionPolicy Bypass -File build\build.ps1
```

Or, from Command Prompt in the repository folder:

```bash
build\build.cmd
```

You can also double-click `build\build.cmd` in File Explorer; the window then stays open until you press a key. `build.cmd` runs the same PowerShell script, so the result is the same, and it prints the exit code on its last line.

**No PowerShell?** Both commands above need it. If PowerShell is blocked on your PC, build from inside Excel instead by following [docs/build-in-excel.md](docs/build-in-excel.md): you import one module into a blank workbook and run it. That route has not yet been tried on a real PC. If you only need to use the planner, skip building and get a copy of the finished `PHRosterPlanner.xlsm` from someone who has built it.

The script opens Excel in the background (the Excel window appears while the self-test runs), builds the workbook, saves it as `dist\PHRosterPlanner.xlsm` and runs the built-in self-test. Loading the hidden Test sheet can take a minute. A successful build ends with:

```
PASS: 15 scenarios
```

| Exit code | Meaning |
| --- | --- |
| 0 | The self-test printed PASS. The workbook is ready to use. |
| 1 | The trust setting above is switched off. |
| 2 | The self-test ran and printed FAIL lines. The workbook is saved, but a rule does not behave as designed. Send the printed lines to the developer. |
| 3 | Excel could not run the self-test, usually because the VBA has a compile error. Open `dist\PHRosterPlanner.xlsm`, press Alt+F11, then choose Debug > Compile VBAProject to find the line. |
| 4 | Something else went wrong while building; the message printed above it says what. |

The printed PASS or FAIL lines are the result to go by. If the script seems stuck, look for an Excel or VBA dialog.

If the build stops with "Class not registered", that PC has no desktop Excel registered for automation; build on a PC that has it.

## First run

1. Open `dist\PHRosterPlanner.xlsm` and click Enable Content (enable macros).
2. The workbook comes with fictional sample data. Replace it with your own on the Staff, Holidays, LastYear and Leave sheets, and check the Settings sheet (year, number of slots, rule switches, and the most active dates a person may have in the year). Keep the header in row 1 of every sheet. A staff member cannot be named GAP.
   The Staff sheet has four optional columns: Two nights then two off and Night-off-night-off (Y, N or blank), Not on weekdays (for example `Sat, Sun`) and Not on holidays (holiday names as on the Holidays sheet; case does not matter). A weekday or holiday that is not recognised is reported as an input problem. Leave them blank for people with no special arrangement.
3. On the Holidays sheet click "Expand long weekends" to add the neighbouring Saturday, Sunday or Monday around holidays that fall on a Friday, Saturday, Sunday or Monday (a Saturday or Sunday holiday adds the following Monday). Added rows carry the same holiday name and can be edited or deleted.
4. On the Settings sheet click "Generate roster". Problems in the input are shown in a message box, or listed on the Review sheet from cell I1 when there are many. Row numbers in these messages count data rows: row 1 is the first row under the header, and blank rows are not counted.
5. Open the Roster sheet. Slots that could not be filled show GAP. Work through the Review sheet: each row says which rule was not met and who could be considered. Type a staff name in the Approve column for each row you want to fill. Any staff name is accepted, not only the listed candidates.
6. On the Review sheet click "Apply approvals". Each approval asks for confirmation and lists the rules it would break. That date's other slots and all earlier dates stay as they are; later dates are regenerated around your choices. When at least one approval is applied, the Approve column is cleared, so entries that were skipped or declined must be typed again.

Clicking "Generate roster" again discards approvals, after asking, and gives a new roster (see "Random tie-break" below). The "Run self-test" button on the Settings sheet repeats the built-in check at any time and does not touch your sheets.

## Random tie-break

When two or more people are equally fair for a slot (same ratio of active slots to eligible dates, same number of standby slots), the macro no longer picks the first name alphabetically. It picks by a pseudo-random rank worked out from a seed number and the date, so each click on "Generate roster" can give a different valid roster. Rules and fairness still come first; the shuffle only separates people who are otherwise tied.

- The workbook comes with Seed blank on the Settings sheet. Leave it blank to get a new shuffle each time you click "Generate roster"; your first roster will therefore differ from the pictures above, which were drawn with a fixed seed.
- If a roster has a GAP, clicking "Generate roster" again may give one without it: a different shuffle can avoid a GAP on dates where staff are tight. The seed that was used is shown in Seed used, and in the message after the roster is generated.
- To get the same roster again, type that number into Seed (a whole number from 1 to 999999999) and click "Generate roster". The same inputs and the same Seed always give the same roster.
- Apply approvals reuses Seed used, so the dates it regenerates follow the same choices as the roster on the sheet. If Seed used is blank or not a valid number, Apply approvals and Start new year ask you to click "Generate roster" again.
- Start new year clears Seed used (the roster it described is gone) and leaves Seed as it is.

## Starting a new year

Save a copy first. Then click "Start new year" on the Settings sheet and confirm. The current roster's active assignments become the LastYear sheet; Holidays, Leave, Roster, Review, Summary and Approvals are cleared; and the year in Settings goes up by one. Enter the new holidays and leave and generate again.

## How it is checked

Nothing but Windows Excel can run VBA, so the roster logic was written and tested in Python first and then ported to VBA procedure by procedure. Shared scenarios tie the two together.

```mermaid
flowchart TD
    Py[Python reference engine<br/>python/roster] --> Tests[pytest suite<br/>386 tests]
    Py --> Gen[gen_fixtures.py]
    Scen[15 scenario inputs<br/>fixtures/] --> Gen
    Gen --> Exp[Expected Roster, Review, Summary<br/>fixtures/*/expected_*.csv]
    Exp --> TestSheet[Hidden Test sheet<br/>loaded by build.ps1]
    VBA[VBA modules<br/>src/vba] --> Build[build.ps1<br/>Windows + Excel]
    TestSheet --> Build
    Build --> Self{VBA self-test:<br/>same results as Python?}
    Self -- yes --> Pass[PASS: 15 scenarios]
    Self -- no --> Fail[FAIL lines per scenario]
    Tests --> CI[CI on every push]
    Check[check_vba.py<br/>static checks on VBA text] --> CI
    Parity[Parity tests<br/>names, constants, messages] --> CI
```

- **Python tests** cover each rule, the search, fairness, review rows, approvals and validation, and compare the search's early stop against the same search without it on random cases.
- **Scenarios** each demonstrate one behaviour, for example an exempt senior leading to a GAP, special coag falling back to standby, a single special coag person per date, the yearly cap, or rest after night across consecutive dates.
- **Parity tests** check that the VBA sources and the build script agree with the Python on constants, user-visible text, validation messages, sheet names and macro names, and that the two build paths (`build.ps1` and `modBuilder.bas`) create the same sheets, headers, buttons and notes.
- **The VBA self-test** runs every scenario inside Excel and compares the result cell by cell with the Python expectation.

### CI

`.github/workflows/ci.yml` runs on every push and pull request, on Linux with Python 3.13:

1. `python -m pytest python/tests -q`
2. `python tools/check_vba.py src/vba`
3. regenerates the fixtures and fails if they differ from the committed files

CI cannot build the workbook or run the VBA self-test, because that needs desktop Excel. After changing anything under `src/vba` or `build/`, run the build on Windows and confirm it still prints PASS.

## Repository layout

| Path | Contents |
| --- | --- |
| `src/vba/` | The eleven VBA modules, as text, imported into the workbook by the build |
| `build/build.ps1` | Builds `dist\PHRosterPlanner.xlsm` on Windows and runs the self-test |
| `build/build.cmd` | Runs `build.ps1` from Command Prompt or by double-click |
| `build/modBuilder.bas` | Builds the same workbook from inside Excel, for PCs without PowerShell |
| `docs/build-in-excel.md` | Step-by-step guide for the in-Excel build |
| `python/roster/` | Python reference engine: model, validation, rules, fairness, search, review, operations, fixture generator |
| `python/tests/` | pytest suite, including the Python/VBA parity tests |
| `fixtures/` | Fifteen scenarios (inputs and expected results) and `testsheet.csv` for the hidden Test sheet; `normal_year` is the sample data shipped in the workbook |
| `tools/check_vba.py` | Static checks on the VBA source text |
| `docs/source-spec.md` | The original specification |
| `docs/superpowers/specs/` | The implementation design, including every decision the original spec left open |
| `docs/superpowers/plans/` | The implementation plan that was followed |

## Developing

Run these from the repository root:

```bash
python -m pytest python/tests -q
```

```bash
python tools/check_vba.py src/vba
```

```bash
python python/roster/gen_fixtures.py
```

The first runs the Python tests, the second checks the VBA source files, and the third regenerates the expected results in `fixtures/` after an intended change to the engine.

When changing roster behaviour, change the Python first with a test, port the same change to the matching VBA procedure, regenerate the fixtures, and rebuild on Windows so the self-test confirms the two still agree.

## Known limits

- The buttons have not yet been confirmed in everyday use on real data; the self-test covers the roster logic, not sheet reading and writing.
- The 2027 sample holiday dates have not been checked against the official list. Verify them (the Holidays sheet says "Sample dates - verify against MOM") before relying on the roster.
- Each date's search stops after 200,000 placements and keeps the best roster found; the Review sheet says when that happened. The sample year and the test scenarios stay far below this.
- An exempt person who is placed on standby for a date cannot also be approved into a GAP on that date, because one person holds one slot per date.
- Fairness covers the current year only.
