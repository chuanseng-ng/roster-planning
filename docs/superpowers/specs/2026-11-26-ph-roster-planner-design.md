# PH Roster Planner — Implementation Design

Date: 2026-11-26. Last updated: 2026-11-29. Source spec: `docs/source-spec.md` (dated 19 Nov
2026). This document adds the decisions the source spec leaves open. Where the two differ, this
document wins.

Status (2026-11-29): implemented as described here. The first Windows build ran to completion and
the VBA self-test passed on all 9 scenarios. Section 13 lists what changed during and after
implementation; section 12 lists what is still unverified.

## 1. Delivery and verification

- The repo holds VBA source as text (`src/vba/*.bas`), a Python twin of the roster engine
  (`python/roster/`), shared scenario fixtures (`fixtures/`), and a Windows build script
  (`build/build.ps1`).
- `build.ps1` is run by the user on Windows. It drives Excel over COM to create the sheets,
  formatting and buttons, import the VBA modules, load sample data and the hidden Test sheet from
  `fixtures/`, and save `dist/PHRosterPlanner.xlsm`. It needs Excel's "Trust access to the VBA
  project object model" setting.
- The development container is Linux with no Excel. Python code and tests run there. VBA and
  `build.ps1` cannot be executed there; they are verified by code review and static checks, then
  by the user running the build and the "Run self-test" macro on Windows.
- A GitHub Actions workflow (`.github/workflows/ci.yml`) runs the Python tests, the VBA static
  checker and a fixture drift check on every push and pull request. It cannot build the workbook
  or run the VBA self-test.
- The Python twin is the executable reference. It generates the expected results stored in
  `fixtures/`. The VBA self-test runs the same scenarios in memory and compares cell by cell.
- Parity rules for both engines: identical step order, identical candidate order, ratios compared
  by integer cross-multiplication (never floating point), names compared as upper-cased text with
  binary comparison, identical search-node counting.

## 2. Sheets

Input: Staff, Holidays, LastYear, Leave, Settings. Output: Roster, Review, Summary.
Hidden: Test (self-test scenarios and expectations), Approvals (applied exceptions).

| Sheet | Columns |
| --- | --- |
| Staff | Name, Senior (Y/N), Role (comma-separated list), Cannot do (comma-separated: Day, Evening, Night) |
| Holidays | Holiday name, Date, Added (Y on rows created by the expand button) |
| LastYear | Holiday name, Date, Staff name, Slot |
| Leave | Staff name, From date, To date, Shift (All / Day / Evening / Night) |
| Settings | Year; counts for Day, Evening, Night, Standby D/E, Standby N; Y/N switch for rules 1, 2, 4, 5, 6, 7 |
| Roster | Holiday, Date, then one column per slot: Day 1..n, Evening 1..n, Night 1..n, Standby D/E 1..n, Standby N 1..n |
| Review | Date, Group, Slot, Rule not met, Reason, Candidates, Approve |
| Summary | Staff name, Active slots, Eligible dates, Ratio, Standby slots; plus one line with the ratio spread |
| Approvals | Date, Slot, Staff name, Rules broken |

- A slot column is numbered only when its count is above 1 (so the default layout is Day 1, Day 2,
  Evening, Night 1, Night 2, Standby D/E, Standby N, as in the source spec).
- Buttons: "Expand long weekends" on Holidays; "Generate roster", "Start new year" and
  "Run self-test" on Settings; "Apply approvals" on Review.
- Shipped input sheets are pre-filled with about 30 fictional staff, a 2027 Singapore holiday
  list labelled "sample — verify against MOM", a fictional LastYear and a few Leave rows.

## 3. Settings

- Year: whole number.
- Slot counts: each a whole number 0 to 9. Defaults 2, 1, 2, 1, 1.
- Rule switches: Y/N for rules 1, 2, 4, 5, 6, 7. Rule 3 is always on.
- A group with zero active slots skips rules 1 and 2.
- A switched-off rule is ignored everywhere, including eligibility counting (rule 4 off: nobody
  is exempt; rule 5 off: leave is ignored).

## 4. Rules, made precise

Groups: DE = Day, Evening and Standby D/E slots. N = Night and Standby N slots. Active slots are
Day, Evening and Night slots.

1. Senior: each group with active slots has at least one Senior = Y person in an active slot.
2. Special coag: a person is special coag when their Role list contains "Special Coag" (case and
   spaces ignored). Each group with active slots has a special coag person in an active slot, or
   failing that, in one of that group's standby slots. One person may satisfy rules 1 and 2.
   The engine prefers an active special coag and uses the standby form only when it must (see 5).
3. A person fills at most one slot per date.
4. Exemption: a person with an active slot in LastYear under a holiday name cannot take an active
   slot on any date with that holiday name this year. Standby is allowed. LastYear rows whose Slot
   starts with "Standby" do not count.
5. Leave: a Leave row covers a date when From ≤ date ≤ To. Shift All blocks every slot. Day blocks
   Day slots and Standby D/E. Evening blocks Evening slots and Standby D/E. Night blocks Night
   slots and Standby N.
6. Cannot do: same blocking pattern as rule 5, taken from the Staff sheet, on every date.
7. Rest after night: a person in an active Night slot on date D may, on D+1 (if D+1 is a roster
   date), only take a Night slot or Standby N. Standby N on D triggers nothing.

Fairness:

- Eligible date for a person: a roster date where the person is not exempt (rule 4) and has no
  Shift All leave covering it (rule 5).
- Ratio = active slots so far this year ÷ eligible dates for the whole year. The denominator is
  fixed before the first date is filled.
- Candidate order for every slot on a date: lowest ratio, then fewest standby slots so far, then
  the seeded rank of that date (section 14.6), then name. People with zero eligible dates sort last. The order is computed once per date, from the
  state before that date.
- An approved exception in an active slot counts as an active slot.

## 5. Engine

Dates are filled in chronological order. Each date is solved by one depth-first search.

Steps for a date, in order:

1. Senior step for DE (if rule 1 is on and DE has active slots).
2. Special coag step for DE (if rule 2 is on and DE has active slots).
3. Senior step for N, then special coag step for N, under the same conditions.
4. One step per still-empty slot, in Roster column order.

Options tried at each step, in order:

- Senior step: skipped if a senior is already in an active slot of the group. Otherwise, for each
  senior in candidate order, for each empty active slot of the group in column order that the
  person is eligible for: place them. Last option, "unmet": the last empty active slot of the
  group becomes a reserved GAP.
- Special coag step: skipped if a special coag person is already in an active slot of the group,
  or an approved special coag person already sits in one of the group's standby slots.
  Otherwise: (a) each special coag person × each empty, unreserved active slot of the group;
  (b) "fallback": each special coag person eligible for the group's first empty standby slot,
  placed there; (c) "unmet": the group's first empty standby slot becomes a reserved GAP, or, if
  the group has no empty standby slot, its last empty active slot.
- Slot step: each eligible person in candidate order; last option: plain GAP.

Eligibility of a person for a slot applies rules 3 to 7, subject to the switches.

Score of an assignment: (GAP count, GAPs in active slots, penalty), compared left to right, lower
is better. The penalty is 2 for every unmet requirement (each time a senior or special coag
"unmet" option is taken, whether or not a slot is reserved) plus 1 for every special coag
fallback placement. The search keeps the first assignment found with the best score. A branch
is cut as soon as its running score is not better than the best so far.

Stop conditions:

- Lower bound: one active GAP (and penalty 2) for each group with no senior individually eligible
  for any of its active slots; for each group with no special coag person individually eligible for
  any of its active slots, penalty 1 if one is eligible for standby (the fallback), otherwise one
  GAP and penalty 2. The search stops
  when the best score equals the lower bound. In a normal year this is the first leaf reached.
- Node cap: 200,000 placements per date. If reached, the best assignment so far is kept and the
  Review sheet says the search was cut short for that date.

After each date, active and standby counts are updated.

## 6. Validation

"Generate roster" stops with one message listing every problem found:

- Staff: blank or duplicate names, names that are not plain ASCII, the name GAP (the Roster uses
  that text for an empty slot), Senior not Y/N, unknown words in Cannot do.
- Holidays: blank names, names that are not plain ASCII, invalid dates, dates outside the
  Settings year, duplicate dates.
- LastYear: unknown staff names, holiday names not present in Holidays, blank Slot.
- Leave: unknown staff names, invalid dates, From after To, unknown Shift.
- Settings: a missing key, Year not a 4-digit whole number from 1900 to 9999, counts outside 0 to
  9, switches not Y/N.

A date must be a real calendar date written `yyyy-mm-dd` with a year of 1900 or later. Row numbers
in messages count data rows: row 1 is the first row under the header, and blank rows are not
counted.

## 7. Review, approvals and re-runs

- One Review row per GAP slot. "Rule not met" is "No senior", "No special coag", or "No eligible
  staff". Reason lists the relevant people and what blocks each (exempt, on leave, cannot do,
  rest after night, already rostered that date).
- Candidates lists people who would fit the slot if exactly one of rules 4 to 7 were relaxed,
  with that rule named. For a reserved senior or special coag GAP, only seniors or special coag
  people are listed.
- "Apply approvals" handles Review rows that have a name in Approve, in date order:
  - The name must be on the Staff sheet and must not already hold a slot on that date (rule 3 is
    never broken). Otherwise the row is skipped and reported.
  - The macro lists the rules the person would break and asks for confirmation.
  - On confirmation the person is placed, the cell is coloured as an approved exception, a cell
    note lists the rules broken, and a row is added to Approvals.
  - That date's other slots and all earlier dates stay as they are. All later dates are
    regenerated. Approvals already recorded on later dates are kept: those people are placed
    first and the rest of the date is generated around them.
  - If a later pending row's slot is no longer a GAP after regeneration, it is skipped and
    reported.
- "Generate roster" when Approvals has rows: warns that approvals will be discarded and asks
  before continuing.
- GAP cells and approved exceptions have distinct fill colours on Roster.

## 8. Other macros

- Expand long weekends: for each Holidays row not marked Added: Friday adds the following Saturday
  and Sunday; Monday adds the preceding Saturday and Sunday; Saturday adds the Sunday and Monday
  after it; Sunday adds the Saturday before and the Monday after. Added rows take the same holiday
  name and Added = Y. A date already on the sheet is not added again. A date outside the Settings
  year is not added and is reported.
- Start new year: after confirmation, replaces LastYear with the Roster's active assignments
  (approved exceptions included; standby and GAPs excluded), clears Holidays, Leave, Roster,
  Review, Summary and Approvals, and adds 1 to Year.
- Rule checker: re-reads Roster and confirms rules 1 to 7 for every filled slot. Approved cells
  are excused only for the rules recorded in Approvals. Runs after every generate and apply; any
  finding is shown to the user.
- Run self-test: for each scenario on the Test sheet, builds the inputs in memory (user sheets are
  not touched), runs the engine, compares Roster and Summary with the stored expectation and the
  Review rows by date, slot and rule, runs the rule checker, and shows pass/fail per scenario.

## 9. Scenarios

Stored under `fixtures/<scenario>/` as CSV, one file per sheet, plus expected Roster, Review and
Summary generated by the Python twin.

- Normal year (the shipped sample data).
- Only senior exempt: expect a reserved GAP and the senior as candidate.
- No special coag available for active: expect special coag in standby.
- Leave and Cannot do blocks.
- Long weekend with 3 dates.
- CNY with 2 dates.
- Rest after night across consecutive dates.
- Changed slot counts and a switched-off rule.
- Approval applied, later dates regenerated.

The fairness spread (highest ratio minus lowest, among people with eligible dates) is reported on
Summary and checked in the normal-year scenario.

## 10. Code layout

| Path | Purpose |
| --- | --- |
| `src/vba/modTypes.bas` | Constants, shared state and small helpers |
| `src/vba/modRules.bas` | Eligibility for rules 3 to 7; fairness order |
| `src/vba/modEngine.bas` | Per-date search, lower bound, year loop |
| `src/vba/modReview.bas` | Review reasons and candidates; writes the Review sheet; rule checker; ratio and spread text |
| `src/vba/modIO.bas` | Read input sheets into arrays; write Roster, Summary and Approvals; reload a saved result from the sheets |
| `src/vba/modValidate.bas` | Input validation |
| `src/vba/modHolidays.bas` | Expand long weekends |
| `src/vba/modApprovals.bas` | Apply approvals and regenerate |
| `src/vba/modNewYear.bas` | Start new year |
| `src/vba/modSelfTest.bas` | Self-test |
| `src/vba/modMain.bas` | Button entry points |
| `python/roster/` | Twin of types, rules, engine, review, validation, holidays, approvals; CSV loader; fixture generator |
| `python/tests/` | pytest suite, including Python/VBA parity tests |
| `.github/workflows/ci.yml` | CI: Python tests, VBA static checks, fixture drift check |
| `docs/images/` | Pictures for the README, drawn from the expected results in `fixtures/` |
| `tools/check_vba.py` | Static checks on VBA sources (ASCII only, CRLF, Option Explicit, balanced blocks) |
| `build/build.ps1` | Builds the workbook on Windows |
| `fixtures/` | Scenario inputs and expectations |

VBA sources are stored with CRLF line endings and ASCII characters only so Excel imports them
unchanged.

## 11. Exact behaviour (added after secondary planning review)

This section pins down details so the Python and VBA engines cannot diverge. It overrides
sections 5 and 7 where they differ.

Text matching

- Staff names, holiday names, role words, Cannot do words, Shift words and the "Standby" prefix
  are compared after trimming spaces and upper-casing. Staff and holiday names must be ASCII;
  validation reports any that are not.

Search

- Options at a step are tried person by person (in candidate order), and for each person slot by
  slot (in column order). This applies to the senior step and to part (a) of the special coag
  step.
- People with zero eligible dates sort last, ordered among themselves by standby count, then the seeded rank, then name.
- A special coag step is also skipped when an approved special coag person already sits in one of
  the group's standby slots. Part (b) uses the group's first empty standby slot. Part (c) reserves
  the first empty standby slot; if there is none, the last empty active slot; if there is none
  either, nothing is reserved and the requirement is recorded as unmet without a slot.
- The senior "unmet" option likewise records an unmet requirement without a slot when the group
  has no empty active slot.
- Score changes: plain GAP in an active slot (1,1,0); in a standby slot (1,0,0); reserved senior
  or special coag GAP in an active slot (1,1,2); in a standby slot (1,0,2); unmet without a slot
  (1,1,2); fallback (0,0,1).
- Before an option is applied, its resulting score is compared with the best so far; if it is not
  strictly better, the option is skipped and not counted. Otherwise the node counter goes up by
  one (every option counts: placement, GAP, reserve, unmet). If the counter then exceeds 200,000
  the search stops and the date is marked cut short.
- Lower bound, replacing the one in section 5. Let "eligible" mean individually eligible under
  rules 4 to 7 and not already placed by an approval.
  - gapsA = empty slots minus the size of a maximum matching of empty slots to eligible people.
  - activeA = the same, counting empty active slots only.
  - For each group with a senior step and no senior eligible for any empty active slot:
    reqGaps + 1, reqActive + 1, penalty + 2.
  - For each group with a special coag step and no special coag person eligible for any empty
    active slot: penalty + 1 if one is eligible for the first empty standby slot; otherwise
    penalty + 2, reqGaps + 1, and reqActive + 1 if the group has no empty standby slot.
  - Bound = (max(gapsA, reqGaps), max(activeA, reqActive), penalty). The search stops when the
    best score equals the bound.
- Rule 7 also looks forward during regeneration: a person already placed by an approval on D+1 in
  a slot other than Night or Standby N is not eligible for an active Night slot on D.

Review

- Group column shows "Day + evening" or "Night".
- An unmet requirement without a slot gets a Review row with an empty Slot; it cannot be
  approved. A cut-short date gets one row with rule "Search cut short" and empty Group and Slot.
- Candidates considers only rules that are switched on and only people not on that date's roster.
  Reason and Candidates list people in Staff sheet order.

Approvals

- Pending rows are applied in date order, then slot column order. Later dates are regenerated
  after each applied row.
- Rules recorded for an approval: every rule from 4 to 7 the person breaks in that slot (rule 7 in
  either direction), plus rule 1 when a non-senior fills a "No senior" GAP and rule 2 when a
  non-special-coag person fills a "No special coag" GAP.
- After regeneration, each recorded approval on a later date is re-examined; any newly broken
  rule is added to its record and reported to the user.
- The rule checker reports rules 3 to 7 per filled cell, and rules 1 and 2 per group only when
  the group has no GAP and no unmet requirement (those are already on Review). A finding is
  excused when an approval in that cell (rules 3 to 7) or in that group on that date (rules 1 and
  2) records the rule.

Other

- Expand long weekends appends the new rows and then sorts the sheet by date.
- Ratio on Summary is shown with 4 decimals, rounded half up using whole-number arithmetic; it is
  blank for people with zero eligible dates. The spread is the difference between the highest and
  lowest displayed ratios.
- Settings is a two-column Key/Value table with keys Year, Count Day, Count Evening, Count Night,
  Count Standby D/E, Count Standby N, Rule 1, Rule 2, Rule 4, Rule 5, Rule 6, Rule 7.
- `build.ps1` ends by running the self-test silently and printing the result, so compile errors
  and mismatches surface during the build.

## 12. Limits

- The button macros (Expand long weekends, Generate roster, Apply approvals, Start new year) have
  not yet been confirmed in everyday use. The self-test covers the roster logic in memory; it
  does not read or write the user's sheets.
- The 2027 sample holiday dates are not checked against the official list.
- CI cannot compile VBA or run the build; a change under `src/vba` or `build/` needs a Windows
  build to confirm the self-test still passes.
- An exempt person placed on standby for a date cannot also be approved into a GAP on that date
  (rule 3).

## 13. Changes during and after implementation

Reviews during implementation

- Score: the third component became a penalty (2 per unmet senior or special coag requirement, 1
  per special coag standby fallback). The original fallback count had no valid lower bound, so the
  early stop could return a non-minimal roster. Sections 5 and 11 describe the corrected form.
- Validation: Year must be 4 digits from 1900 to 9999; dates need a year of 1900 or later; a staff
  member cannot be named GAP (section 6).
- Scenarios: `cny` and `rest_after_night` were reworked so that switching rule 7 off changes the
  roster; the tests assert this.
- Last-row detection in the VBA uses `Range.Find`, so rows hidden by a filter are still read and
  formatted-but-empty rows are not.
- Self-test: a runtime error in one scenario is reported for that scenario and the remaining
  scenarios still run.
- Apply approvals leaves the sheets untouched when no approval was applied, so the user's Approve
  entries are kept.
- VBA kind constants are named `K_DAY`, `K_EVE`, `K_NIGHT`, `K_SBY_DE`, `K_SBY_N`, because `Day`
  is a VBA function name. Other constants keep the Python names.

First Windows build

- A PC without desktop Excel registered for automation fails at start with "Class not
  registered"; the build needs desktop Excel.
- PowerShell's COM binder remembers the type of the first value assigned to a property name and
  rejects other types with a cast error. `build.ps1` therefore writes cell values one cell at a
  time through `InvokeMember` (`Set-ComProp`), and hides sheets the same way.
- The build then completed and the self-test printed `PASS: 9 scenarios`.

Added afterwards

- A note on cell A1 of every sheet says what the sheet is for. The macros clear notes only from
  row 2 down, so these notes stay.
- CI workflow, and README pictures drawn from the fixtures.
- `build/build.cmd` runs `build.ps1` from Command Prompt or by double-click.
- `build/modBuilder.bas` builds the same workbook from inside Excel, for PCs where PowerShell
  cannot be used; `docs/build-in-excel.md` is the guide. It is a build tool only and is not
  imported into the finished workbook. `python/tests/test_builder.py` compares it with
  `build.ps1` so the two build paths stay the same. Not yet run on a real PC.
- The Title column was removed from the Staff sheet in the second round (see section 14.1).
- Round 2, PR 2: rule 2 became per date (exactly one special coag person active per date, a second
  one is blocked, standby fallback, one coag step per date with the unmet requirement recorded
  without a group); the review and checker follow (section 14.2).
- Round 2, PR 2: rule 8 is a yearly cap on active dates per person, set by the Settings keys
  `Rule 8` and `Max active dates` (section 14.3).
- Round 2, PR 2: the sample data has 25 seniors among its 30 staff, and the sample-year spread is
  0.1750. The scenario set grew to 11 (`coag_single`, `yearly_cap`).
- Round 2, PR 3: the Staff sheet has 8 columns (Two nights then two off, Night-off-night-off, Not on
  weekdays, Not on holidays added) and Settings has 16 keys (`Rule 9`, `Rule 10` added at the end);
  Python reference, VBA port, both builders, fixtures, tests and docs follow (sections 14.1, 14.4,
  14.5).
- Round 2, PR 3: rule 7 is rewritten as rest after night, with the two optional night patterns; the
  forward check during regeneration compares each approved later cell before and after the
  hypothetical night, so a later cell that already breaks rule 7 does not refuse a harmless night,
  and approval checks treat later non-approved cells as empty. Rules 9 and 10 are new; rule numbers
  now reach 10, so rule lists are read and written as whole numbers in ascending order.
- Round 2, PR 3: the scenario set grew to 15 (`two_nights`, `alt_nights`, `weekday_optout`,
  `holiday_optout`); `long_weekend` gained one more senior so it has no GAP.
- Round 2, PR 4: the tie-break between equally fair candidates is a seeded pseudo-random rank
  (section 14.6); the candidate order is zero-eligible last, ratio, standby, rank, then name only
  between equal ranks. Settings has 18 keys (`Seed`, `Seed used` added at the end), Python
  reference, VBA port, both builders, fixtures, tests and docs follow.
- Round 2, PR 4: the generator is Park-Miller computed with Schrage's method (`next_rand`); the
  rank of a person on a date comes from `date_ranks(seed, serial, n_staff)`, and seed 0 (Seed
  blank in Python) means no shuffle, so every rank is 0 and name order applies.
- Round 2, PR 4: Generate roster picks a new seed when Seed is blank and writes the seed in use to
  Seed used before solving. The reload path used by Apply approvals and Start new year takes the
  seed from Seed used and asks for Generate roster again when it is blank or invalid. Start new
  year clears Seed used and keeps Seed.
- Round 2, PR 4: each scenario fixture carries its own fixed Seed (1001 to 1015 in folder order,
  with 100 added per retry where a scenario no longer showed its property: `alt_nights` 1101,
  `cny` 1103, `coag_standby` 1305, `holiday_optout` 1207, `two_nights` 1213, `weekday_optout`
  2414); the sample-year spread stayed 0.1750.
- Round 2, PR 4: the Review sheet's approval checks (cell, group and date) read the Approvals rule
  text the same way Apply approvals does, entry by entry as whole numbers.

## 14. Second round of requirements (agreed 2026-12-02)

User feedback after the first working build. Every item below was confirmed with the user. This
section overrides sections 2 to 8 and 11 where they differ. It is delivered as four pull requests;
each sub-section says which. Until a pull request is merged, the workbook behaves as described in
the earlier sections.

Unchanged: rule 1 (senior per group), rule 3 (one slot per person per date), rule 4 (last-year
exemption), rule 5 (leave), rule 6 (Cannot do).

### 14.1 Staff sheet (PR 1 and PR 3)

- PR 1 removes the Title column. Nothing reads it; seniority has its own column.
- PR 3 adds four columns. Final layout: Name, Senior, Role, Cannot do, Two nights then two off
  (Y/N or blank), Night-off-night-off (Y/N or blank), Not on weekdays, Not on holidays.
- Not on weekdays: comma-separated day names (Mon, Tue, Wed, Thu, Fri, Sat, Sun; full names also
  accepted; case and spaces ignored).
- Not on holidays: comma-separated holiday names, each of which must match a name on the Holidays
  sheet (trimmed, case ignored).

### 14.2 Rule 2, special coag (PR 2) — replaces the per-group rule

- On each date exactly one special coag person holds an active slot, in either group. That covers
  the whole date.
- A second special coag person may not hold an active slot on that date. This is a per-person
  blocking rule (reported as rule 2) and applies in every step of the search.
- If no special coag person can be active, one must hold a standby slot (either standby slot).
- If neither is possible the requirement is unmet: the first empty standby slot on the date (in
  column order) becomes a "No special coag" GAP; if there is no empty standby slot, the last empty
  active slot; if there is none, the requirement is recorded as unmet without a slot.
- Search order per date becomes: senior step for day + evening, senior step for night, one special
  coag step for the date, then the remaining slots. The special coag step is skipped when a special
  coag person is already active (for example a senior who is also special coag), or when an
  approved special coag person holds a standby slot.
- Penalty and lower bound keep their meaning: 2 for an unmet requirement, 1 for the standby
  fallback, now counted once per date instead of once per group.
- A date with no active slots at all skips the rule. Rule 2 off switches off both parts.

### 14.3 Rule 8, yearly cap (PR 2) — new

- A person may hold an active slot on at most "Max active dates" roster dates in the year. Standby
  does not count. Approved exceptions count.
- Settings gains the key `Max active dates` (whole number 1 to 99, default 3) and the switch
  `Rule 8`.
- It is a per-person blocking rule for active slots, checked against the person's active count so
  far when a date is solved. The rule checker counts over the whole year in date order and reports
  the fourth and later active dates.
- The sample data keeps 30 fictional staff and is changed to 25 seniors so that the sample year
  fills without GAPs under the cap.

### 14.4 Rule 7, rest after night (PR 3) — replaces "night or Standby N next day"

A run is a maximal sequence of roster dates on consecutive calendar days. "Off" means no active
slot; standby is allowed. Within a run, for a person:

- Default: after an active night, the next day is off. Only one night in the run.
- With "Two nights then two off": a second night on the day right after a night is allowed. After
  two nights in a row the next two days are off. After a single night the next day is off. Never
  three nights in a row.
- With "Night-off-night-off": once the required rest has been taken, another night later in the
  same run is allowed. Without it, a person has at most one night block (one night, or one pair
  with the option above) per run.
- After the required rest, day and evening slots are allowed again.
- During regeneration around approved cells the rule also looks forward, as before: nobody is
  given a night that would make an already-approved later cell break this rule.

### 14.5 Rules 9 and 10, opt-outs (PR 3) — new

- Rule 9: a person takes no active slot on a weekday listed in their Not on weekdays cell.
- Rule 10: a person takes no active slot on any date whose holiday name is listed in their Not on
  holidays cell.
- Standby is allowed in both cases. Settings gains the switches `Rule 9` and `Rule 10`.
- Fairness: an opted-out date is not an eligible date for that person, like an exempt date.

### 14.6 Randomised tie-break (PR 4) — new

- Candidate order becomes: lowest ratio, then fewest standby slots, then a random rank (replacing
  name order). Rules and fairness still come first; the shuffle only separates people who are
  otherwise tied.
- Settings gains `Seed` (blank by default) and `Seed used`. Generate roster uses Seed when it holds
  a whole number, otherwise picks a new seed; either way it writes the seed to Seed used. Apply
  approvals and the rule checker reuse Seed used, so regeneration reproduces the same choices.
- The random rank for a date depends only on the seed and that date's serial, so regenerating from
  any date gives the same order for the later dates. Both engines use the same integer-only
  generator (Park-Miller, computed with Schrage's method so it never exceeds 32-bit range).
- Scenario fixtures carry a fixed Seed, so the self-test stays exact.

### 14.7 Effects to expect

- The cap makes GAPs unavoidable when staff are too few: a year needs about dates x 5 / cap people
  and dates x 2 / cap seniors.
- Existing workbooks must be rebuilt after PR 1 and PR 3, and staff data re-entered in the new
  column layout.
- Review and approvals gain the new rule numbers (2 second special coag, 8, 9, 10) as rules a
  candidate "would break".

## 15. Proposed later phase: normal roster planning (not agreed, not scheduled)

Recorded 2026-12-02 from a question by the user. This is an assessment, not a requirement.
Nothing here is implemented and nothing in sections 1 to 14 depends on it. It needs its own
requirements and design before any work starts, and should follow the second round (section 14).

### 15.1 The idea

Reuse the workbook for ordinary (non-holiday) rostering. Public holidays are planned first, as
today. A second pass then plans the normal dates and takes the public-holiday roster as fixed:
holiday dates are never changed by the normal pass.

### 15.2 Why it is feasible

- The engine takes a list of dates and fills slots on each date under the rules. The Holidays
  sheet is only the source of that list. A normal roster is the same engine run over every date
  in a period.
- Locked cells already exist. Approved exceptions are cells the search fills around without
  changing, and the rest-after-night rule looks forward to them. Holiday dates would be locked
  the same way, loaded from the finished holiday roster.

### 15.3 What would have to change

| Area | Holiday planning | Normal planning needs |
| --- | --- | --- |
| Dates | Entered by hand on Holidays | Every date in a chosen period, with holiday dates locked |
| Holiday-only rules | Rule 4 (last-year exemption), rule 8 (yearly cap) | Switched off for normal dates without unlocking holiday dates |
| Fairness | Active slots / eligible holiday dates | A separate count, so holiday duty neither distorts normal workload nor is ignored by accident |
| Staffing per date | Fixed counts from Settings | Likely different on weekdays and weekends |
| Output | One row per holiday date | Hundreds of dates; probably one sheet per month |

### 15.4 Risks

- Missing rules. Normal rostering usually needs limits the planner does not have: maximum working
  days in a row, days off per week, weekend rotation, minimum rest between shifts, part-time
  hours. Without them the result would satisfy the holiday rules but not be usable as a real
  roster.
- No look-ahead. The search solves one date at a time. That suits holidays, which are mostly
  isolated dates. On consecutive days it can use up people early in a week and leave GAPs later;
  it would need to become week-aware.
- Size. This is a second product on the same engine, not an extension of round 2. The source
  spec put normal rostering out of scope.

### 15.5 What round 2 already contributes

The night patterns (14.4), the weekday and holiday opt-outs (14.5) and the per-person Staff
columns (14.1) are the parts a normal planner would build on.

### 15.6 Suggested first step, if this goes ahead

A small version: one month, the existing rules plus two or three new ones, holiday dates locked.

### 15.7 Questions to answer before designing it

1. Staffing: how many people per shift on an ordinary weekday and on a weekend?
2. Working pattern: how many shifts per person per week or month; are there part-timers?
3. Rules: which limits matter most (days in a row, weekends off, rest between shifts)?
4. Period: planned a month at a time, or the whole year?
5. Holiday duty: should working a public holiday earn a lighter normal load, or be counted
   separately?
