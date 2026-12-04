import csv
import os

from roster import gen_fixtures
from roster.model import GAP, GAP_SENIOR, GAP_COAG, EMPTY_CELL, NIGHT, from_serial, to_serial, weekday_of
from roster.engine import new_result, solve_year
from roster.inputs import build_inputs
from roster.review import build_review, check_rules, build_summary
from roster.rules import blocking_rules

FIXTURES = gen_fixtures.FIXTURES
EXPECTED_FILES = ["expected_roster.csv", "expected_review.csv", "expected_summary.csv"]


def solved(name):
    raw, inp, res, approval_rows, approvals = gen_fixtures.solve_scenario(
        os.path.join(FIXTURES, name))
    return inp, res, approvals


def slot_index(inp, name):
    for k in range(len(inp.slots)):
        if inp.slots[k].name == name:
            return k
    raise AssertionError("no slot " + name)


def staff_index(inp, name):
    for s in range(len(inp.staff)):
        if inp.staff[s] == name:
            return s
    raise AssertionError("no staff " + name)


def has_gap(res):
    for row in res.grid:
        for v in row:
            if v in (GAP, GAP_SENIOR, GAP_COAG, EMPTY_CELL):
                return True
    return False


def spread_ten_thousandths(inp, res):
    _, spread = build_summary(inp, res)
    return int(spread.replace(".", ""))


def grid_without_rule7(name):
    """Solve the scenario inputs again with rule 7 switched off in memory; returns the grid."""
    raw = gen_fixtures.read_scenario(os.path.join(FIXTURES, name))
    inp = build_inputs(raw)
    inp.settings.rules[7] = False
    res = new_result(inp)
    solve_year(inp, res, 0)
    return res.grid


def read_csv(path):
    with open(path, newline='', encoding='utf-8') as f:
        return list(csv.reader(f))


def active_dates(inp, res, s):
    n = 0
    for d in range(len(inp.dates)):
        for k in range(len(inp.slots)):
            if inp.slots[k].active and res.grid[d][k] == s:
                n += 1
                break
    return n


def coag_active_count(inp, res, d):
    n = 0
    for k in range(len(inp.slots)):
        v = res.grid[d][k]
        if inp.slots[k].active and v >= 0 and inp.coag[v]:
            n += 1
    return n


def grid_with_rule_off(name, rule):
    """Solve the scenario inputs again with one rule switched off in memory; returns the result."""
    raw = gen_fixtures.read_scenario(os.path.join(FIXTURES, name))
    inp = build_inputs(raw)
    inp.settings.rules[rule] = False
    res = new_result(inp)
    solve_year(inp, res, 0)
    return inp, res


def solve_changed(name, change):
    """Solve the scenario inputs again after change(inp) edited them in memory."""
    raw = gen_fixtures.read_scenario(os.path.join(FIXTURES, name))
    inp = build_inputs(raw)
    change(inp)
    res = new_result(inp)
    solve_year(inp, res, 0)
    return inp, res


def solve_with_setting(name, key, value):
    """Solve the scenario with one Settings value replaced, read through the normal input
    building (so a switched-off rule clears its data exactly as the workbook does)."""
    raw = gen_fixtures.read_scenario(os.path.join(FIXTURES, name))
    for row in raw.settings:
        if row[0] == key:
            row[1] = value
    inp = build_inputs(raw)
    res = new_result(inp)
    solve_year(inp, res, 0)
    return inp, res


def is_active_on(inp, res, s, d):
    for k in range(len(inp.slots)):
        if inp.slots[k].active and res.grid[d][k] == s:
            return True
    return False


def night_dates(inp, res, s):
    out = []
    for d in range(len(inp.dates)):
        for k in range(len(inp.slots)):
            if inp.slots[k].kind == NIGHT and res.grid[d][k] == s:
                out.append(d)
                break
    return out


def consecutive_run(inp):
    for d in range(1, len(inp.dates)):
        assert inp.dates[d] == inp.dates[d - 1] + 1


def test_every_scenario_has_the_cap_settings():
    for name in gen_fixtures.scenario_names():
        inp, res, approvals = solved(name)
        assert inp.settings.rules[8] and inp.settings.max_active == 3, name
        assert 9 in inp.settings.rules and 10 in inp.settings.rules, name


def test_every_scenario_has_the_eight_staff_columns_and_the_seed_keys():
    for name in gen_fixtures.scenario_names():
        raw = gen_fixtures.read_scenario(os.path.join(FIXTURES, name))
        rows = read_csv(os.path.join(FIXTURES, name, "staff.csv"))
        assert rows[0] == ["Name", "Senior", "Role", "Cannot do", "Two nights then two off",
                           "Night-off-night-off", "Not on weekdays", "Not on holidays"], name
        for row in rows[1:]:
            assert len(row) == 8, name
        keys = [r[0] for r in read_csv(os.path.join(FIXTURES, name, "settings.csv"))[1:]]
        assert keys[-4:] == ["Rule 9", "Rule 10", "Seed", "Seed used"], name
        assert len(keys) == 18, name


def test_normal_year():
    inp, res, approvals = solved("normal_year")
    assert len(inp.staff) == 30
    assert sum(1 for s in range(30) if inp.senior[s]) == 25
    assert sum(1 for s in range(30) if inp.coag[s]) == 5
    assert len(inp.dates) == 11
    assert not has_gap(res)
    assert build_review(inp, res) == []
    assert check_rules(inp, res, approvals) == []
    assert spread_ten_thousandths(inp, res) <= 5000
    # the sample shows the new options
    assert sum(1 for s in range(30) if inp.two_nights[s]) == 2
    assert sum(1 for s in range(30) if inp.alt_nights[s]) == 1
    assert sum(1 for s in range(30) if inp.no_weekday[s] != 0) == 2
    assert sum(1 for s in range(30) if any(inp.no_holiday[s])) == 2
    for s in range(30):
        for d in range(len(inp.dates)):
            if (inp.no_weekday[s] >> weekday_of(inp.dates[d])) & 1 or inp.no_holiday[s][d]:
                assert not is_active_on(inp, res, s, d)


def test_senior_exempt():
    inp, res, approvals = solved("senior_exempt")
    rows = build_review(inp, res)
    assert len(rows) == 1
    assert rows[0].rule == "No senior"
    assert "Tan Wei" in rows[0].candidates
    assert inp.senior[staff_index(inp, "Tan Wei")]
    assert inp.exempt[staff_index(inp, "Tan Wei")][0]


def test_coag_standby():
    inp, res, approvals = solved("coag_standby")
    assert not has_gap(res)
    assert len(build_review(inp, res)) == 0
    for s in range(len(inp.staff)):
        if inp.coag[s]:
            assert inp.exempt[s][0]
    # No special coag person can be active; exactly one holds a standby slot (either one).
    assert coag_active_count(inp, res, 0) == 0
    standby_coag = 0
    for name in ("Standby D/E", "Standby N"):
        v = res.grid[0][slot_index(inp, name)]
        if inp.coag[v]:
            standby_coag += 1
    assert standby_coag == 1
    assert res.unmet[0] == []
    # With rule 2 switched off the roster is different.
    inp2, res2 = grid_with_rule_off("coag_standby", 2)
    assert res2.grid != res.grid


def test_coag_single():
    inp, res, approvals = solved("coag_single")
    assert len(inp.dates) == 3
    assert not has_gap(res)
    assert len(build_review(inp, res)) == 0
    assert check_rules(inp, res, approvals) == []
    assert sum(1 for s in range(len(inp.staff)) if inp.coag[s]) >= 2
    for d in range(len(inp.dates)):
        assert coag_active_count(inp, res, d) == 1
    # Without rule 2 the coag people sort first and fill the active slots together.
    inp2, res2 = grid_with_rule_off("coag_single", 2)
    assert res2.grid != res.grid
    assert max(coag_active_count(inp2, res2, d) for d in range(len(inp2.dates))) >= 2


def test_yearly_cap():
    inp, res, approvals = solved("yearly_cap")
    assert len(inp.staff) == 8 and len(inp.dates) == 5
    for s in range(len(inp.staff)):
        assert active_dates(inp, res, s) <= 3
    assert check_rules(inp, res, approvals) == []
    rows = build_review(inp, res)
    assert len(rows) >= 1
    capped = []
    for r in rows:
        for part in r.candidates.split("; "):
            if part.endswith(" (rule 8 yearly cap)"):
                name = part[:len(part) - len(" (rule 8 yearly cap)")]
                assert active_dates(inp, res, staff_index(inp, name)) == 3
                capped.append(name)
    assert len(capped) >= 1
    # With the cap switched off there is no such GAP.
    inp2, res2 = grid_with_rule_off("yearly_cap", 8)
    assert not has_gap(res2)
    for r in build_review(inp2, res2):
        assert "rule 8" not in r.candidates
    assert max(active_dates(inp2, res2, s) for s in range(len(inp2.staff))) > 3


def test_leave_cannot():
    inp, res, approvals = solved("leave_cannot")
    assert check_rules(inp, res, approvals) == []
    raw = gen_fixtures.read_scenario(os.path.join(FIXTURES, "leave_cannot"))
    shifts = sorted(r[3] for r in raw.leave)
    assert shifts == ["All", "Day", "Evening", "Night"]
    flagged = 0
    for s in range(len(inp.staff)):
        if inp.cannot[s] != 0:
            flagged += 1
    assert flagged >= 3
    for d in range(len(inp.dates)):
        for k in range(len(inp.slots)):
            s = res.grid[d][k]
            if s < 0:
                continue
            lv = inp.leave[s][d]
            assert lv & 8 == 0 and lv & inp.slots[k].mask == 0
            assert inp.cannot[s] & inp.slots[k].mask == 0
    # for every leave row, the named person is absent from each cell the row blocks
    # (a check on the result; it does not prove the engine would have placed them there)
    for row in raw.leave:
        s = staff_index(inp, row[0])
        for d in range(len(inp.dates)):
            if to_serial(row[1]) <= inp.dates[d] <= to_serial(row[2]):
                for k in range(len(inp.slots)):
                    blocked = row[3] == "All" or (inp.slots[k].mask & {"Day": 1, "Evening": 2,
                                                                        "Night": 4}.get(row[3], 0)) != 0
                    if blocked:
                        assert res.grid[d][k] != s


def test_long_weekend():
    inp, res, approvals = solved("long_weekend")
    raw = gen_fixtures.read_scenario(os.path.join(FIXTURES, "long_weekend"))
    assert [r[2] for r in raw.holidays] == ["", "Y", "Y"]
    assert len(inp.dates) == 3
    last_active = []
    for row in raw.lastyear:
        if not row[3].startswith("Standby"):
            last_active.append(staff_index(inp, row[2]))
    assert len(last_active) == 5
    for d in range(3):
        for k in range(len(inp.slots)):
            if inp.slots[k].active:
                assert res.grid[d][k] not in last_active
    assert not has_gap(res)
    assert check_rules(inp, res, approvals) == []


def test_cny():
    inp, res, approvals = solved("cny")
    assert not has_gap(res)
    assert len(inp.dates) == 2 and inp.dates[1] == inp.dates[0] + 1
    assert inp.settings.rules[7]
    assert check_rules(inp, res, approvals) == []
    holders = []
    for k in range(len(inp.slots)):
        if inp.slots[k].kind == NIGHT:
            holders.append(res.grid[0][k])
    assert len(holders) == 2
    for s in holders:
        assert not is_active_on(inp, res, s, 1)
    # Lim Hui and Ong Bo can only do nights; with rule 7 off they would work a second night.
    inp2, res2 = grid_with_rule_off("cny", 7)
    assert res2.grid != res.grid
    assert [inp.staff[s] for s in holders] == ["Lim Hui", "Ong Bo"]
    lim = holders[0]
    assert is_active_on(inp2, res2, lim, 1) and not is_active_on(inp, res, lim, 1)
    assert inp.settings.rules[7] and not inp2.settings.rules[7]


def test_rest_after_night():
    inp, res, approvals = solved("rest_after_night")
    assert len(inp.dates) == 3
    assert inp.dates[1] == inp.dates[0] + 1 and inp.dates[2] == inp.dates[1] + 1
    assert not has_gap(res)
    assert check_rules(inp, res, approvals) == []
    for d in range(2):
        for k in range(len(inp.slots)):
            if inp.slots[k].kind == NIGHT:
                assert not is_active_on(inp, res, res.grid[d][k], d + 1)
    for s in range(len(inp.staff)):
        assert len(night_dates(inp, res, s)) <= 1       # one night block per run, no options set
    assert grid_without_rule7("rest_after_night") != res.grid
    # with rule 7 off Lim Hui (night on the first date) takes a second night on the third date:
    # the "one night block per run" part of the rule is what the scenario shows
    inp2, res2 = grid_with_rule_off("rest_after_night", 7)
    lim = staff_index(inp2, "Lim Hui")
    assert night_dates(inp2, res2, lim) == [0, 2]
    assert night_dates(inp, res, lim) == [0]


def test_two_nights():
    inp, res, approvals = solved("two_nights")
    ann = staff_index(inp, "Ann")
    assert len(inp.dates) >= 4
    consecutive_run(inp)
    assert inp.two_nights[ann] and not any(inp.two_nights[s] for s in range(len(inp.staff)) if s != ann)
    assert not has_gap(res)
    assert check_rules(inp, res, approvals) == []
    assert night_dates(inp, res, ann) == [0, 1]
    assert not is_active_on(inp, res, ann, 2) and not is_active_on(inp, res, ann, 3)
    assert not is_active_on(inp, res, ann, 4)
    # Without the option the second night is refused: the roster changes (a GAP appears on day 1,
    # when the others are on night leave).
    def drop(i):
        i.two_nights[ann] = False
    inp2, res2 = solve_changed("two_nights", drop)
    assert res2.grid != res.grid
    assert has_gap(res2)
    inp3, res3 = solve_with_setting("two_nights", "Rule 7", "N")
    assert not any(inp3.two_nights)                             # the option is cleared with rule 7
    assert night_dates(inp3, res3, ann)[:2] == [0, 1]


def test_alt_nights():
    inp, res, approvals = solved("alt_nights")
    ann = staff_index(inp, "Ann")
    assert len(inp.dates) >= 3
    consecutive_run(inp)
    assert inp.alt_nights[ann] and not any(inp.alt_nights[s] for s in range(len(inp.staff)) if s != ann)
    assert not has_gap(res)
    assert check_rules(inp, res, approvals) == []
    assert night_dates(inp, res, ann) == [0, 2]
    assert not is_active_on(inp, res, ann, 1)
    bob = staff_index(inp, "Bob")
    cy = staff_index(inp, "Cy")
    # Without the option a person gets one night in the run: Bob has exactly one, and a second
    # night would be refused by rule 7 for him but not for Ann.
    for s in range(len(inp.staff)):
        if s != ann:
            assert len(night_dates(inp, res, s)) <= 1
    night_k = slot_index(inp, "Night")
    assert blocking_rules(inp, res.grid, bob, 3, night_k) == [7]
    assert blocking_rules(inp, res.grid, cy, 2, night_k) == [5]    # Cy is on night leave that day
    def drop(i):
        i.alt_nights[ann] = False
    inp2, res2 = solve_changed("alt_nights", drop)
    assert res2.grid != res.grid
    assert has_gap(res2)


def test_weekday_optout():
    import datetime
    inp, res, approvals = solved("weekday_optout")
    ann = staff_index(inp, "Ann")
    assert check_rules(inp, res, approvals) == []
    assert not has_gap(res)
    mask = inp.no_weekday[ann]
    assert mask == (1 << 0) | (1 << 4)                      # Monday and Friday
    on_optout_day = 0
    for d in range(len(inp.dates)):
        wd = datetime.date.fromisoformat(from_serial(inp.dates[d])).weekday()
        assert weekday_of(inp.dates[d]) == wd
        if (mask >> wd) & 1:
            on_optout_day += 1
            assert not is_active_on(inp, res, ann, d)
    assert on_optout_day == 2
    assert res.eligible[ann] == 1 and res.eligible[staff_index(inp, "Bob")] == 3
    assert is_active_on(inp, res, ann, 0)                   # Saturday: she is a normal choice
    inp2, res2 = solve_with_setting("weekday_optout", "Rule 9", "N")
    assert res2.grid != res.grid
    assert is_active_on(inp2, res2, ann, 1) or is_active_on(inp2, res2, ann, 2)
    assert res2.eligible[ann] == 3


def test_holiday_optout():
    inp, res, approvals = solved("holiday_optout")
    ann = staff_index(inp, "Ann")
    assert check_rules(inp, res, approvals) == []
    assert not has_gap(res)
    assert inp.holiday[0] == inp.holiday[1] == "Chinese New Year"
    assert inp.no_holiday[ann] == [True, True, False]
    for d in (0, 1):
        assert not is_active_on(inp, res, ann, d)
    standby = 0
    for d in (0, 1):
        for k in range(len(inp.slots)):
            if not inp.slots[k].active and res.grid[d][k] == ann:
                standby += 1
    assert standby == 2                                      # standby is allowed on opted-out dates
    assert res.eligible[ann] == 1 and res.eligible[staff_index(inp, "Bob")] == 3
    inp2, res2 = solve_with_setting("holiday_optout", "Rule 10", "N")
    assert res2.grid != res.grid
    assert is_active_on(inp2, res2, ann, 0)
    assert res2.eligible[ann] == 3


def test_custom_counts():
    path = os.path.join(FIXTURES, "custom_counts", "expected_roster.csv")
    header = read_csv(path)[0]
    assert header[2:] == ["Day 1", "Day 2", "Day 3", "Evening 1", "Evening 2", "Night",
                          "Standby N 1", "Standby N 2"]
    inp, res, approvals = solved("custom_counts")
    assert inp.settings.counts == [3, 2, 1, 0, 2]
    assert not inp.settings.rules[1]


def test_approval():
    inp, res, approvals = solved("approval")
    assert len(inp.dates) == 3
    assert len(approvals) == 1
    a = approvals[0]
    assert res.grid[a.d][a.k] == a.s
    assert inp.staff[a.s] == "Tan Wei"
    assert inp.slots[a.k].name == "Night 2"
    assert res.approved[a.d][a.k]
    assert check_rules(inp, res, approvals) == []
    # without the approval the placement would break a rule
    assert check_rules(inp, res, []) != []


def test_no_scenario_is_cut_short():
    for name in gen_fixtures.scenario_names():
        inp, res, approvals = solved(name)
        assert not any(res.cut_short), name


def test_expected_files_are_current(tmp_path):
    gen_fixtures.generate(str(tmp_path))
    names = gen_fixtures.scenario_names()
    assert len(names) == 15
    for name in names:
        for fn in EXPECTED_FILES:
            with open(os.path.join(FIXTURES, name, fn), "rb") as f:
                committed = f.read()
            with open(os.path.join(str(tmp_path), name, fn), "rb") as f:
                fresh = f.read()
            assert committed == fresh, name + "/" + fn
    with open(os.path.join(FIXTURES, "testsheet.csv"), "rb") as f:
        committed = f.read()
    with open(os.path.join(str(tmp_path), "testsheet.csv"), "rb") as f:
        fresh = f.read()
    assert committed == fresh


def test_testsheet_lists_every_scenario():
    lines = read_csv(os.path.join(FIXTURES, "testsheet.csv"))
    assert len(lines) > 0
    width = len(lines[0])
    for line in lines:
        assert len(line) == width
    base = ["staff", "holidays", "lastyear", "leave", "settings",
            "expected_roster", "expected_review", "expected_summary"]
    for name in gen_fixtures.scenario_names():
        tables = []
        for line in lines:
            if line[0] == name and line[1] not in tables:
                tables.append(line[1])
        expected = list(base)
        if os.path.exists(os.path.join(FIXTURES, name, "approve.csv")):
            expected.insert(5, "approve")
        assert tables == expected, name
        for t in tables:
            assert [l[2] for l in lines if l[0] == name and l[1] == t][0] == "0"


def test_every_scenario_has_its_own_fixed_seed_and_a_blank_seed_used():
    seeds = []
    for name in gen_fixtures.scenario_names():
        rows = read_csv(os.path.join(FIXTURES, name, "settings.csv"))[1:]
        assert rows[-1] == ["Seed used", ""], name
        assert rows[-2][0] == "Seed", name
        assert 1 <= int(rows[-2][1]) <= 999999999, name
        seeds.append(rows[-2][1])
    assert len(set(seeds)) == len(seeds)


# --- seeded tie-break on the whole year ----------------------------------------------

def solve_normal_year_with_seed(seed):
    raw = gen_fixtures.read_scenario(os.path.join(FIXTURES, "normal_year"))
    for row in raw.settings:
        if row[0] == "Seed":
            row[1] = str(seed)
    inp = build_inputs(raw)
    res = new_result(inp)
    solve_year(inp, res, 0)
    return inp, res


def test_same_seed_gives_the_same_year_roster_twice():
    inp1, res1 = solve_normal_year_with_seed(4242)
    inp2, res2 = solve_normal_year_with_seed(4242)
    assert res1.grid == res2.grid and res1.nodes == res2.nodes


def test_different_seeds_give_different_normal_year_rosters():
    _, res1 = solve_normal_year_with_seed(4242)
    _, res2 = solve_normal_year_with_seed(4243)
    assert res1.grid != res2.grid


def test_blank_seed_is_the_name_order_roster():
    inp, res = solve_with_setting("normal_year", "Seed", "")
    assert inp.settings.seed == 0
    assert not has_gap(res)


def test_seeded_normal_year_roster_stays_valid_for_several_seeds():
    for seed in (1, 17, 999999999, 123456789):
        inp, res = solve_normal_year_with_seed(seed)
        assert not has_gap(res), seed
        assert check_rules(inp, res, []) == [], seed
        assert spread_ten_thousandths(inp, res) <= 5000, seed


def test_resolving_from_a_middle_date_leaves_later_dates_unchanged():
    inp, res = solve_normal_year_with_seed(4242)
    before = [list(row) for row in res.grid]
    mid = len(inp.dates) // 2
    assert 0 < mid < len(inp.dates)
    solve_year(inp, res, mid)
    assert res.grid == before
