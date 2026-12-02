# Feedback Round 2 Implementation Plan

**Goal:** Apply the second round of user requirements (design section 14) as four pull requests, one per category, in order.

**Specs:** `docs/superpowers/specs/2026-11-26-ph-roster-planner-design.md` section 14 is the requirement. Earlier sections describe the code as it stands before each change.

**Roles:** Sonnet agents implement; an Opus agent reviews each pull request before it is opened for merge; Fable coordinates. An implementer who finds this plan or the design ambiguous stops and asks.

## Constraints for every pull request

- Python first, test-first; then regenerate fixtures with `python python/roster/gen_fixtures.py`; then port the same change to the matching VBA procedures, keeping loop and test order identical to the Python.
- All constraints of the original plan still hold (no floating point in engine code, no dict or set iteration for order, VBA files ASCII with CRLF, `Option Explicit`, `Long` not `Integer`, no reliance on short-circuit `And`/`Or`, no colon-joined statements).
- Both build paths (`build/build.ps1` and `build/modBuilder.bas`) must stay identical in what they build; `python/tests/test_builder.py` enforces the parts it can.
- Verification here: `python -m pytest python/tests -q`, `python tools/check_vba.py src/vba`, `python tools/check_vba.py build`, and CI on the pull request. None of these runs VBA.
- Verification on Windows: after each pull request's branch is pushed, the user rebuilds with `build\build.ps1` and confirms the self-test prints PASS before the pull request is merged.
- One pull request at a time on branch `claude/peaceful-allen-uqht3g`, restarted from `main` after each merge.
- Update `README.md`, `docs/build-in-excel.md` where affected, and add a line to design section 13 for each pull request.

## PR 1: Remove the Title column

Staff sheet becomes Name, Senior, Role, Cannot do.

- [ ] Python: `csvio.py` (header and width 4), `validate.py` and `inputs.py` (column indexes), tests that build staff rows.
- [ ] Fixtures: drop the column from all nine `staff.csv`; regenerate expected files and `testsheet.csv` (rosters must not change; only the staff tables do).
- [ ] VBA: `modIO.bas` (ReadSheetsToRaw width, BuildInputs indexes), `modValidate.bas` (indexes), `modSelfTest.bas` (staff table width), `modTypes.bas` comments.
- [ ] Builders: header list and `Load-Table` / `LoadTable` width for Staff in `build.ps1` and `modBuilder.bas`; Staff A1 note unchanged.
- [ ] Parity and builder tests updated; docs updated (README sheet table, design section 2 note, `docs/build-in-excel.md` if it lists columns).
- Acceptance: every expected roster, review and summary file is byte-identical to before; only staff tables and `testsheet.csv` staff rows change.

## PR 2: Team-wide rules (special coag per date; yearly cap)

- [ ] Model: Settings keys `Max active dates` and `Rule 8`; `SETTINGS_KEYS` grows to 14; validation messages for the new keys; `Settings` gains `max_active`.
- [ ] Rules: `blocking_rules` reports rule 2 for a special coag person offered an active slot when another special coag person is already active on that date, and rule 8 when the person's active count so far has reached the cap. Both need the counts and the date's row; extend the signature in one place and update callers.
- [ ] Engine: replace the two per-group coag steps with one per-date step as design 14.2 describes; eligibility inside the search must re-check the "second special coag" block as placements happen (it depends on the row, unlike the static rules); lower bound and penalty counted per date; keep prune, node count and undo exactly as they are.
- [ ] Review, checker, approvals: new rule texts and candidate labels (`rule 2 second special coag`, `rule 8 yearly cap`); checker verifies one-active-coag and the cap in date order; approvals record the new rules.
- [ ] Tests: unit tests for each new block; the randomized engine-versus-no-early-stop test extended to the new rules; hand-traced expectations for at least: senior who is also special coag satisfies both; no coag can be active so one goes to standby; two coag people where the second is kept out of active slots; cap reached mid-year producing a GAP with the capped person as candidate.
- [ ] Fixtures: `normal_year` staff changed to 25 seniors (30 staff kept) and settings gain the new keys; `coag_standby` reworked for the per-date rule; new scenarios `coag_single` and `yearly_cap`; every scenario's settings gain the two keys; regenerate.
- [ ] VBA: `modTypes` (state for cap, keys), `modValidate`, `modIO` (Settings rows 2 to 15), `modRules`, `modEngine`, `modReview`, `modApprovals`, `modSelfTest` (settings table height), builders (Settings row count check).
- Acceptance: all Python tests pass; `normal_year` has no GAP; each new scenario's test fails if its rule is switched off.

## PR 3: Per-person options (night patterns; weekday and holiday opt-outs)

- [ ] Model and loader: four new Staff columns (design 14.1); `Inputs` gains `two_nights`, `alt_nights`, `no_weekday` (mask per staff, bit 0 = Monday), `no_holiday` (per staff per date boolean, resolved through holiday names); Settings keys `Rule 9`, `Rule 10`.
- [ ] Validation: Y/N or blank for the two night columns; unknown weekday word; holiday name not on the Holidays sheet. Exact message texts are fixed in the task brief and mirrored in VBA.
- [ ] Rules: rewrite rule 7 as design 14.4 (run detection from consecutive serials; look back up to three dates; the forward check against approved cells generalised to the new pattern); add rules 9 and 10 as active-slot blocks; `eligible_dates` excludes opted-out dates.
- [ ] Tests: a table-driven test for rule 7 covering default, each option and both together over runs of 2, 3 and 4 dates; opt-out tests; fairness denominator test.
- [ ] Fixtures: `cny` and `rest_after_night` reworked for the new default; new scenarios `two_nights`, `alt_nights`, `weekday_optout`, `holiday_optout`; every `staff.csv` gains the four columns; regenerate.
- [ ] VBA: `modTypes`, `modIO` (Staff width 8), `modValidate`, `modRules`, `modReview` (reason texts), `modSelfTest`, builders (Staff headers, width, A1 note text for Staff in both builders).
- Acceptance: all Python tests pass; each new scenario's test fails if its option or rule is removed.

## PR 4: Randomised tie-break

- [ ] Python: integer-only generator and per-date rank (`fairness.py`), Settings keys `Seed` and `Seed used`, candidate order uses the rank instead of the name; `Inputs` carries the seed in use.
- [ ] Tests: generator reference values; same seed gives the same roster; different seeds give different rosters on `normal_year`; regenerating from a later date reproduces the same later dates; fairness keys still dominate the rank.
- [ ] Fixtures: every scenario's settings gain a fixed `Seed`; regenerate (rosters change once, because name order is no longer the tie-break).
- [ ] VBA: generator and rank in `modRules`, seed handling in `modMain.GenerateRoster` (pick, write `Seed used`), `modApprovals` and `modIO.LoadResultFromSheets` read `Seed used`; `modSelfTest` uses each scenario's Seed; builders write the two new Settings rows.
- Acceptance: all Python tests pass; the VBA generator's reference values in a parity test match the Python ones.
