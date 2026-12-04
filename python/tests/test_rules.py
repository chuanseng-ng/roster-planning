from roster.model import EMPTY_CELL, GAP, M_ALL, M_DAY, M_EVE, M_NIGHT, to_serial, weekday_of
from roster.rules import (blocking_rules, forward_night_block, active_dates_before,
                          forward_cap_block, rest_blocked)
from tests.helpers import make_inputs

DATES = ["2027-02-05", "2027-02-06", "2027-02-07"]
# slot indexes with default counts: 0 Day 1, 1 Day 2, 2 Evening, 3 Night 1, 4 Night 2,
# 5 Standby D/E, 6 Standby N
ALL_SLOTS = [0, 1, 2, 3, 4, 5, 6]


def empty_grid(n):
    return [[EMPTY_CELL] * 7 for _ in range(n)]


def blocked_slots(inp, grid, s, d):
    return [k for k in ALL_SLOTS if blocking_rules(inp, grid, s, d, k)]


def test_rule3_other_cell_blocks_same_cell_does_not():
    inp = make_inputs([("Ann", ""), ("Bob", "")], DATES)
    grid = empty_grid(3)
    grid[1][0] = 0
    assert blocking_rules(inp, grid, 0, 1, 2) == [3]
    assert blocking_rules(inp, grid, 0, 1, 0) == []
    assert blocking_rules(inp, grid, 1, 1, 2) == []


def test_rule3_other_date_does_not_block():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    grid[0][0] = 0
    assert blocking_rules(inp, grid, 0, 1, 2) == []


def test_rule4_exempt_blocks_active_not_standby():
    inp = make_inputs([("Ann", "")], DATES, exempt=[("Ann", 1)])
    grid = empty_grid(3)
    assert blocked_slots(inp, grid, 0, 1) == [0, 1, 2, 3, 4]
    assert blocking_rules(inp, grid, 0, 1, 0) == [4]
    assert blocking_rules(inp, grid, 0, 1, 5) == []
    assert blocking_rules(inp, grid, 0, 1, 6) == []
    assert blocked_slots(inp, grid, 0, 0) == []


def test_rule5_leave_masks():
    grid = empty_grid(3)
    inp = make_inputs([("Ann", "")], DATES, leave=[("Ann", 1, M_DAY)])
    assert blocked_slots(inp, grid, 0, 1) == [0, 1, 5]
    assert blocking_rules(inp, grid, 0, 1, 0) == [5]
    inp = make_inputs([("Ann", "")], DATES, leave=[("Ann", 1, M_EVE)])
    assert blocked_slots(inp, grid, 0, 1) == [2, 5]
    inp = make_inputs([("Ann", "")], DATES, leave=[("Ann", 1, M_NIGHT)])
    assert blocked_slots(inp, grid, 0, 1) == [3, 4, 6]
    inp = make_inputs([("Ann", "")], DATES, leave=[("Ann", 1, M_ALL)])
    assert blocked_slots(inp, grid, 0, 1) == ALL_SLOTS
    assert blocked_slots(inp, grid, 0, 0) == []


def test_rule6_cannot_flags():
    grid = empty_grid(3)
    inp = make_inputs([("Ann", "d")], DATES)
    assert blocked_slots(inp, grid, 0, 1) == [0, 1, 5]
    assert blocking_rules(inp, grid, 0, 1, 0) == [6]
    inp = make_inputs([("Ann", "e")], DATES)
    assert blocked_slots(inp, grid, 0, 1) == [2, 5]
    inp = make_inputs([("Ann", "n")], DATES)
    assert blocked_slots(inp, grid, 0, 1) == [3, 4, 6]
    inp = make_inputs([("Ann", "den")], DATES)
    assert blocked_slots(inp, grid, 0, 1) == ALL_SLOTS


def test_rule7_night_blocks_next_day_active_slots():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    grid[0][3] = 0
    # old: Day, Evening and Standby D/E blocked, Night slots and Standby N allowed;
    # new: every active slot (Night too, without Two nights) is blocked, standby never is.
    for k in (0, 1, 2, 3, 4):
        assert blocking_rules(inp, grid, 0, 1, k) == [7]
    assert blocking_rules(inp, grid, 0, 1, 5) == []
    assert blocking_rules(inp, grid, 0, 1, 6) == []


def test_rule7_second_night_slot_also_counts():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    grid[0][4] = 0
    assert blocking_rules(inp, grid, 0, 1, 0) == [7]


def test_rule7_standby_night_does_not_block():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    grid[0][6] = 0
    assert blocked_slots(inp, grid, 0, 1) == []


def test_rule7_first_date_blocks_nothing():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    assert blocked_slots(inp, grid, 0, 0) == []


def test_rule7_gap_between_dates_blocks_nothing():
    inp = make_inputs([("Ann", "")], ["2027-02-05", "2027-02-07"])
    grid = empty_grid(2)
    grid[0][3] = 0
    assert blocked_slots(inp, grid, 0, 1) == []


def test_rule7_off_blocks_nothing():
    inp = make_inputs([("Ann", "")], DATES, rules_off=(7,))
    grid = empty_grid(3)
    grid[0][3] = 0
    assert blocked_slots(inp, grid, 0, 1) == []


def test_several_rules_ascending():
    inp = make_inputs([("Ann", "d")], DATES, exempt=[("Ann", 1)])
    grid = empty_grid(3)
    assert blocking_rules(inp, grid, 0, 1, 0) == [4, 6]
    grid[1][2] = 0
    grid[0][3] = 0
    assert blocking_rules(inp, grid, 0, 1, 0) == [3, 4, 6, 7]


def test_filled_cell_itself_is_ignored():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    grid[1][0] = 0
    assert blocking_rules(inp, grid, 0, 1, 0) == []


def approved_grid(n):
    return [[False] * 7 for _ in range(n)]


def test_forward_night_block_true_cases():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    for k in (0, 1, 2):
        grid = empty_grid(3)
        ap = approved_grid(3)
        grid[1][k] = 0
        ap[1][k] = True
        assert forward_night_block(inp, grid, ap, 0, 0, 3) is True
        assert forward_night_block(inp, grid, ap, 0, 0, 4) is True
    # old: an approved Standby D/E cell blocked too; new: rule 7 never concerns standby
    grid = empty_grid(3)
    ap = approved_grid(3)
    grid[1][5] = 0
    ap[1][5] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False


def test_forward_night_block_not_approved():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    ap = approved_grid(3)
    grid[1][0] = 0
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False


def test_forward_night_block_next_day_night_slots():
    # old: an approved Night cell the next day never blocked; new: it blocks unless the person
    # has Two nights then two off (a second night in a row). Standby N never blocks.
    for k in (3, 4):
        for flags, expected in (("", True), ("T", False)):
            inp = make_inputs([("Ann", flags)], DATES)
            grid = empty_grid(3)
            ap = approved_grid(3)
            grid[1][k] = 0
            ap[1][k] = True
            assert forward_night_block(inp, grid, ap, 0, 0, 3) is expected
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    ap = approved_grid(3)
    grid[1][6] = 0
    ap[1][6] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False


def test_forward_night_block_dates_not_consecutive():
    inp = make_inputs([("Ann", "")], ["2027-02-05", "2027-02-07"])
    grid = empty_grid(2)
    ap = approved_grid(2)
    grid[1][0] = 0
    ap[1][0] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False


def test_forward_night_block_slot_not_night():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    ap = approved_grid(3)
    grid[1][0] = 0
    ap[1][0] = True
    for k in (0, 1, 2, 5, 6):
        assert forward_night_block(inp, grid, ap, 0, 0, k) is False


def test_forward_night_block_last_date_and_rule_off():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    ap = approved_grid(3)
    assert forward_night_block(inp, grid, ap, 0, 2, 3) is False
    inp = make_inputs([("Ann", "")], DATES, rules_off=(7,))
    grid[1][0] = 0
    ap[1][0] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False


def test_forward_night_block_other_staff_in_next_cell():
    inp = make_inputs([("Ann", ""), ("Bob", "")], DATES)
    grid = empty_grid(3)
    ap = approved_grid(3)
    grid[1][0] = 1
    ap[1][0] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False


# --- rule 2: second special coag -------------------------------------------------

def test_rule2_other_active_coag_blocks_coag_in_active_slot():
    inp = make_inputs([("Ann", "C"), ("Bob", "C"), ("Cy", "")], DATES)
    grid = empty_grid(3)
    grid[1][3] = 0                                   # Ann (coag) active in Night 1
    assert blocking_rules(inp, grid, 1, 1, 0) == [2]
    assert blocking_rules(inp, grid, 1, 1, 2) == [2]
    assert blocking_rules(inp, grid, 1, 1, 4) == [2]
    assert blocked_slots(inp, grid, 1, 1) == [0, 1, 2, 4]   # slot 3 is taken; own cell test below


def test_rule2_standby_never_blocks_and_standby_coag_does_not_count():
    inp = make_inputs([("Ann", "C"), ("Bob", "C")], DATES)
    grid = empty_grid(3)
    grid[1][3] = 0
    assert blocking_rules(inp, grid, 1, 1, 5) == []
    assert blocking_rules(inp, grid, 1, 1, 6) == []
    grid = empty_grid(3)
    grid[1][5] = 0                                   # Ann coag in Standby D/E
    assert blocked_slots(inp, grid, 1, 1) == []


def test_rule2_non_coag_person_and_other_dates_not_blocked():
    inp = make_inputs([("Ann", "C"), ("Bob", ""), ("Cy", "C")], DATES)
    grid = empty_grid(3)
    grid[1][0] = 0
    assert blocking_rules(inp, grid, 1, 1, 2) == []
    assert blocking_rules(inp, grid, 2, 0, 2) == []  # other date
    grid[1][1] = 1                                   # a non-coag active cell does not count
    grid[1][0] = EMPTY_CELL
    assert blocking_rules(inp, grid, 2, 1, 2) == []


def test_rule2_own_cell_ignored_and_off_switch():
    inp = make_inputs([("Ann", "C"), ("Bob", "C")], DATES)
    grid = empty_grid(3)
    grid[1][0] = 0
    assert blocking_rules(inp, grid, 0, 1, 0) == []   # the cell itself is ignored
    inp = make_inputs([("Ann", "C"), ("Bob", "C")], DATES, rules_off=(2,))
    assert blocking_rules(inp, grid, 1, 1, 2) == []


def test_rule2_sorts_before_other_rules():
    inp = make_inputs([("Ann", "C"), ("Bob", "Cd")], DATES, exempt=[("Bob", 1)])
    grid = empty_grid(3)
    grid[1][3] = 0
    grid[1][5] = 1                                    # Bob also in Standby D/E (rule 3)
    assert blocking_rules(inp, grid, 1, 1, 0) == [2, 3, 4, 6]


# --- rule 8: yearly cap ----------------------------------------------------------

def test_active_dates_before_counts_active_cells_on_earlier_dates_only():
    inp = make_inputs([("Ann", ""), ("Bob", "")], DATES)
    grid = empty_grid(3)
    assert active_dates_before(inp, grid, 0, 2) == 0
    grid[0][0] = 0
    grid[1][5] = 0                                    # standby does not count
    grid[2][3] = 0                                    # not before date 2
    assert active_dates_before(inp, grid, 0, 2) == 1
    assert active_dates_before(inp, grid, 0, 1) == 1
    grid[1][4] = 1
    assert active_dates_before(inp, grid, 0, 0) == 0
    assert active_dates_before(inp, grid, 1, 2) == 1


def test_active_dates_before_counts_a_date_once():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    grid[0][0] = 0
    grid[0][1] = 0                                    # corrupt grid: two active cells, one date
    assert active_dates_before(inp, grid, 0, 2) == 1


def cap_grid(max_active, rules_off=()):
    inp = make_inputs([("Ann", "")], ["2027-01-01", "2027-01-05", "2027-01-09", "2027-01-13"],
                      max_active=max_active, rules_off=rules_off)
    grid = [[EMPTY_CELL] * 7 for _ in range(4)]
    return inp, grid


def test_rule8_blocks_active_at_the_cap_not_standby():
    inp, grid = cap_grid(2)
    grid[0][0] = 0
    assert blocking_rules(inp, grid, 0, 2, 0) == []
    grid[1][2] = 0
    assert blocking_rules(inp, grid, 0, 2, 0) == [8]
    assert blocking_rules(inp, grid, 0, 2, 3) == [8]
    assert blocking_rules(inp, grid, 0, 2, 5) == []
    assert blocking_rules(inp, grid, 0, 2, 6) == []
    assert blocking_rules(inp, grid, 0, 1, 2) == []   # own cell; only one date before date 1


def test_rule8_backward_only_and_off_switch_and_ascending():
    inp, grid = cap_grid(1)
    grid[3][0] = 0                                    # later date does not count backward
    assert blocking_rules(inp, grid, 0, 2, 1) == []
    grid[0][0] = 0
    assert blocking_rules(inp, grid, 0, 2, 1) == [8]
    inp, grid = cap_grid(1, rules_off=(8,))
    grid[0][0] = 0
    assert blocking_rules(inp, grid, 0, 2, 1) == []
    inp = make_inputs([("Ann", "d")], ["2027-01-01", "2027-01-05"], max_active=1)
    grid = [[EMPTY_CELL] * 7 for _ in range(2)]
    grid[0][0] = 0
    assert blocking_rules(inp, grid, 0, 1, 0) == [6, 8]


def test_forward_cap_block_counts_approved_later_active_cells():
    inp, grid = cap_grid(2)
    ap = [[False] * 7 for _ in range(4)]
    grid[0][0] = 0
    assert forward_cap_block(inp, grid, ap, 0, 1, 0) is False
    grid[3][1] = 0                                    # later, active, but not approved
    assert forward_cap_block(inp, grid, ap, 0, 1, 0) is False
    ap[3][1] = True
    assert forward_cap_block(inp, grid, ap, 0, 1, 0) is True    # 1 before + 1 approved >= 2
    assert forward_cap_block(inp, grid, ap, 0, 1, 5) is False   # standby slot never blocked
    assert forward_cap_block(inp, grid, ap, 0, 0, 0) is False   # 0 + 1 < 2


def test_forward_cap_block_ignores_standby_and_earlier_and_off():
    inp, grid = cap_grid(1)
    ap = [[False] * 7 for _ in range(4)]
    grid[3][5] = 0
    ap[3][5] = True                                   # approved standby does not count
    assert forward_cap_block(inp, grid, ap, 0, 1, 0) is False
    grid[0][0] = 0
    ap[0][0] = True                                   # earlier date counts via active_dates_before only
    assert forward_cap_block(inp, grid, ap, 0, 1, 0) is True
    assert forward_cap_block(inp, grid, ap, 0, 0, 0) is False
    inp, grid = cap_grid(1, rules_off=(8,))
    grid[0][0] = 0
    assert forward_cap_block(inp, grid, ap, 0, 1, 0) is False


def test_forward_cap_block_only_approved_later_cells_without_earlier():
    inp, grid = cap_grid(2)
    ap = [[False] * 7 for _ in range(4)]
    for d in (2, 3):
        grid[d][0] = 0
        ap[d][0] = True
    assert forward_cap_block(inp, grid, ap, 0, 0, 1) is True    # 0 + 2 >= 2
    assert forward_cap_block(inp, grid, ap, 0, 1, 1) is True
    assert forward_cap_block(inp, grid, ap, 0, 2, 1) is False   # 0 + 1 < 2


# --- rule 7 rewritten: rest after night -------------------------------------------------

OPTS = ["", "T", "A", "TA"]
B, OK = True, False
# Slots: 0 Day 1 (active), 3 Night 1 (active), 5 Standby D/E, 6 Standby N.
# Each case: (day offsets from 2027-03-01 with the date under test last, earlier cells as
# {index: 'N' or 'D'}, expected (Day blocked, Night blocked) for options "", "T", "A", "TA").
# Hand derived from the rule text: n1 / n2 / n3 = night on the previous 1 / 2 / 3 consecutive
# dates; 1: n1 and n2 -> blocked; 2: n1 only -> Day blocked, Night allowed only with T;
# 3: n2 and n3 (no n1) -> blocked; 4: otherwise Day allowed, Night blocked when an earlier night
# is in the same run unless A.
ALLOWED = ((OK, OK), (OK, OK), (OK, OK), (OK, OK))
BOTH = ((B, B), (B, B), (B, B), (B, B))
FIRST_REST = ((B, B), (B, OK), (B, B), (B, OK))          # n1 only
ONE_BLOCK = ((OK, B), (OK, B), (OK, OK), (OK, OK))        # rest complete, earlier night in run
REST_CASES = [
    # run of 2
    ([0, 1], {0: 'N'}, FIRST_REST),
    ([0, 1], {0: 'D'}, ALLOWED),
    ([0, 1], {}, ALLOWED),
    # run of 3
    ([0, 1, 2], {0: 'N', 1: 'N'}, BOTH),                  # n1, n2
    ([0, 1, 2], {0: 'N'}, ONE_BLOCK),                     # n2 only
    ([0, 1, 2], {1: 'N'}, FIRST_REST),
    ([0, 1, 2], {}, ALLOWED),
    # run of 4
    ([0, 1, 2, 3], {0: 'N', 1: 'N', 2: 'N'}, BOTH),       # n1, n2 (three nights)
    ([0, 1, 2, 3], {0: 'N', 1: 'N'}, BOTH),               # n2, n3: second rest day
    ([0, 1, 2, 3], {0: 'N'}, ONE_BLOCK),                  # n3 only, rest complete
    ([0, 1, 2, 3], {1: 'N', 2: 'N'}, BOTH),
    ([0, 1, 2, 3], {0: 'N', 2: 'N'}, FIRST_REST),         # n1 only (n2 off)
    ([0, 1, 2, 3], {1: 'N'}, ONE_BLOCK),                  # n2 only
    ([0, 1, 2, 3], {2: 'N'}, FIRST_REST),
    # run of 5
    ([0, 1, 2, 3, 4], {0: 'N', 1: 'N'}, ONE_BLOCK),       # n3 only (n2 off): rest complete
    ([0, 1, 2, 3, 4], {0: 'N', 1: 'N', 2: 'N'}, BOTH),    # n2, n3
    ([0, 1, 2, 3, 4], {0: 'N', 2: 'N'}, ONE_BLOCK),       # n2 only
    ([0, 1, 2, 3, 4], {1: 'N', 2: 'N'}, BOTH),            # n2, n3
    ([0, 1, 2, 3, 4], {3: 'N'}, FIRST_REST),
    ([0, 1, 2, 3, 4], {0: 'N'}, ONE_BLOCK),
    ([0, 1, 2, 3, 4], {0: 'N', 3: 'N'}, FIRST_REST),
    ([0, 1, 2, 3, 4], {0: 'N', 1: 'N', 2: 'N', 3: 'N'}, BOTH),
    # runs broken by a gap in the dates
    ([0, 2], {0: 'N'}, ALLOWED),                          # previous date is not the previous day
    ([0, 1, 3, 4], {0: 'N', 1: 'N'}, ALLOWED),            # nights before the gap are another run
    ([0, 1, 2, 4], {1: 'N', 2: 'N'}, ALLOWED),
    ([0, 1, 3, 4], {2: 'N'}, FIRST_REST),                 # night right before, same run
    ([0, 1, 3, 4], {0: 'N', 2: 'N'}, FIRST_REST),
]


def rest_case(offsets, cells, flags):
    dates = []
    for o in offsets:
        dates.append("2027-03-%02d" % (1 + o))
    inp = make_inputs([("Ann", flags)], dates)
    grid = empty_grid(len(dates))
    for i in cells:
        grid[i][3 if cells[i] == 'N' else 0] = 0
    return inp, grid, len(dates) - 1


def test_rest_blocked_table():
    for offsets, cells, expected in REST_CASES:
        for oi in range(4):
            inp, grid, d = rest_case(offsets, cells, OPTS[oi])
            label = (offsets, cells, OPTS[oi])
            assert rest_blocked(inp, grid, 0, d, 0) is expected[oi][0], label
            assert rest_blocked(inp, grid, 0, d, 3) is expected[oi][1], label
            assert rest_blocked(inp, grid, 0, d, 5) is False, label
            assert rest_blocked(inp, grid, 0, d, 6) is False, label


def test_blocking_rules_reports_rule_7_from_rest_blocked():
    inp, grid, d = rest_case([0, 1, 2], {0: 'N', 1: 'N'}, "T")
    assert blocking_rules(inp, grid, 0, d, 0) == [7]
    assert blocking_rules(inp, grid, 0, d, 3) == [7]
    assert blocking_rules(inp, grid, 0, d, 5) == []
    inp, grid, d = rest_case([0, 1], {0: 'N'}, "T")
    assert blocking_rules(inp, grid, 0, d, 3) == []


def test_rest_blocked_ignores_the_tested_cell_and_other_people():
    inp = make_inputs([("Ann", ""), ("Bob", "")], DATES)
    grid = empty_grid(3)
    grid[0][3] = 1                                    # Bob's night, not Ann's
    assert rest_blocked(inp, grid, 0, 1, 0) is False
    grid[0][3] = 0
    grid[1][0] = 0                                    # the tested cell itself
    assert rest_blocked(inp, grid, 0, 1, 0) is True   # still blocked by the night, not by itself
    grid[0][3] = EMPTY_CELL
    assert rest_blocked(inp, grid, 0, 1, 0) is False


def test_options_are_ignored_when_rule_7_is_off():
    inp, grid, d = rest_case([0, 1], {0: 'N'}, "TA")
    inp.settings.rules[7] = False
    assert blocking_rules(inp, grid, 0, d, 0) == []
    assert blocking_rules(inp, grid, 0, d, 3) == []


# --- forward_night_block, generalised -----------------------------------------------------

def fwd_case(offsets, flags="", count=1):
    dates = []
    for o in offsets:
        dates.append("2027-03-%02d" % (1 + o))
    inp = make_inputs([("Ann", flags)], dates)
    return inp, empty_grid(len(dates)), approved_grid(len(dates))


def test_forward_later_day_cell_blocks_night_the_day_before():
    inp, grid, ap = fwd_case([0, 1, 2])
    grid[1][0] = 0
    ap[1][0] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is True
    assert forward_night_block(inp, grid, ap, 0, 0, 0) is False      # not a Night slot


def test_forward_night_two_days_after_a_single_night():
    # Night placed on day 0, approved Night on day 2: n2 only for the later cell, which is
    # allowed again only with Night-off-night-off.
    for flags, expected in (("", True), ("T", True), ("A", False), ("TA", False)):
        inp, grid, ap = fwd_case([0, 1, 2], flags)
        grid[2][3] = 0
        ap[2][3] = True
        assert forward_night_block(inp, grid, ap, 0, 0, 3) is expected, flags


def test_forward_looks_beyond_the_next_day():
    # Approved Day cell on day 2: with a night on day 0 it is the n2 case, allowed (rest done).
    inp, grid, ap = fwd_case([0, 1, 2])
    grid[2][0] = 0
    ap[2][0] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False
    # Approved Night on day 1 (T) and approved Day on day 2: that Day already breaks rule 7 on its
    # own (rest day after the single night on day 1), so a night on day 0 changes nothing: False.
    inp, grid, ap = fwd_case([0, 1, 2], "T")
    grid[1][3] = 0
    ap[1][3] = True
    grid[2][0] = 0
    ap[2][0] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False
    # With a rest day in between: nights on days 0 and 1 (T), approved Day on day 3 is allowed
    # without the night on day 0 (second rest day not reached) but blocked with it: True.
    inp, grid, ap = fwd_case([0, 1, 2, 3], "T")
    grid[1][3] = 0
    ap[1][3] = True
    grid[3][0] = 0
    ap[3][0] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is True


def test_forward_non_consecutive_later_date_never_blocks():
    inp, grid, ap = fwd_case([0, 2])
    grid[1][0] = 0
    ap[1][0] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False
    inp, grid, ap = fwd_case([0, 1, 3])
    grid[2][0] = 0
    ap[2][0] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False


def test_forward_unapproved_cells_and_never_overwrites():
    inp, grid, ap = fwd_case([0, 1])
    grid[1][0] = 0                                    # not approved
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False
    ap[1][0] = True
    grid[0][3] = 1                                    # cell already filled: never overwrite
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False
    assert grid[0][3] == 1
    # a GAP cell (where an approval goes) is tested, and restored afterwards
    grid[0][3] = GAP
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is True
    assert grid[0][3] == GAP


def test_forward_ignores_later_cells_already_blocked_before_the_night():
    # An A person holds an approved pair of nights on days 2 and 3: the second one already
    # breaks rule 7 on its own. A harmless night on day 0 must not be refused because of it.
    inp, grid, ap = fwd_case([0, 1, 2, 3], "A")
    grid[2][3] = 0
    ap[2][3] = True
    grid[3][3] = 0
    ap[3][3] = True
    assert rest_blocked(inp, grid, 0, 3, 3) is True       # already blocked, nothing placed
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False
    # a later cell that the new night newly blocks still counts
    inp, grid, ap = fwd_case([0, 1, 2], "")
    grid[1][0] = 0
    ap[1][0] = True
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is True


def test_forward_night_block_leaves_the_grid_unchanged():
    for flags in ("", "T", "A"):
        inp, grid, ap = fwd_case([0, 1, 2], flags)
        grid[1][0] = 0
        ap[1][0] = True
        grid[2][3] = 0
        ap[2][3] = True
        before = [list(row) for row in grid]
        forward_night_block(inp, grid, ap, 0, 0, 3)
        assert grid == before


# --- rules 9 and 10 ---------------------------------------------------------------------

def test_weekday_formula_matches_datetime():
    import datetime
    for day in range(1, 15):
        text = "2027-03-%02d" % day
        assert weekday_of(to_serial(text)) == datetime.date(2027, 3, day).weekday(), text
    for text in ("2027-01-01", "2027-12-31", "2027-02-28", "2027-03-01"):
        y, m, dd = int(text[0:4]), int(text[5:7]), int(text[8:10])
        assert weekday_of(to_serial(text)) == datetime.date(y, m, dd).weekday(), text


def test_rule9_weekday_blocks_active_not_standby():
    # 2027-02-05 Friday (4), 02-06 Saturday (5), 02-07 Sunday (6)
    inp = make_inputs([("Ann", "")], DATES, no_weekday=[("Ann", 1 << 5)])
    grid = empty_grid(3)
    assert blocked_slots(inp, grid, 0, 1) == [0, 1, 2, 3, 4]
    assert blocking_rules(inp, grid, 0, 1, 0) == [9]
    assert blocking_rules(inp, grid, 0, 1, 5) == []
    assert blocking_rules(inp, grid, 0, 1, 6) == []
    assert blocked_slots(inp, grid, 0, 0) == []
    assert blocked_slots(inp, grid, 0, 2) == []
    inp = make_inputs([("Ann", "")], DATES, no_weekday=[("Ann", (1 << 4) | (1 << 6))])
    assert blocked_slots(inp, grid, 0, 0) == [0, 1, 2, 3, 4]
    assert blocked_slots(inp, grid, 0, 1) == []
    assert blocked_slots(inp, grid, 0, 2) == [0, 1, 2, 3, 4]
    inp = make_inputs([("Ann", "")], DATES, no_weekday=[("Ann", 1 << 5)], rules_off=(9,))
    assert blocked_slots(inp, grid, 0, 1) == []


def test_rule10_holiday_blocks_active_not_standby():
    inp = make_inputs([("Ann", ""), ("Bob", "")], DATES, no_holiday=[("Ann", 1)])
    grid = empty_grid(3)
    assert blocked_slots(inp, grid, 0, 1) == [0, 1, 2, 3, 4]
    assert blocking_rules(inp, grid, 0, 1, 2) == [10]
    assert blocking_rules(inp, grid, 0, 1, 5) == []
    assert blocked_slots(inp, grid, 0, 0) == []
    assert blocked_slots(inp, grid, 1, 1) == []
    inp = make_inputs([("Ann", "")], DATES, no_holiday=[("Ann", 1)], rules_off=(10,))
    assert blocked_slots(inp, grid, 0, 1) == []


def test_rules_9_and_10_sort_after_8_and_before_nothing():
    inp = make_inputs([("Ann", "d")], DATES, exempt=[("Ann", 1)], max_active=1,
                      no_weekday=[("Ann", 1 << 5)], no_holiday=[("Ann", 1)])
    grid = empty_grid(3)
    grid[0][1] = 0                                    # an active date before: cap reached
    grid[1][2] = 0                                    # rule 3 for slot 0
    assert blocking_rules(inp, grid, 0, 1, 0) == [3, 4, 6, 8, 9, 10]
    assert blocking_rules(inp, grid, 0, 1, 5) == [3, 6]
