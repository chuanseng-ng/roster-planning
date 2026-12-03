from roster.model import EMPTY_CELL, M_ALL, M_DAY, M_EVE, M_NIGHT
from roster.rules import (blocking_rules, forward_night_block, active_dates_before,
                          forward_cap_block)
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


def test_rule7_night_blocks_next_day_non_night():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    grid[0][3] = 0
    assert blocking_rules(inp, grid, 0, 1, 0) == [7]
    assert blocking_rules(inp, grid, 0, 1, 1) == [7]
    assert blocking_rules(inp, grid, 0, 1, 2) == [7]
    assert blocking_rules(inp, grid, 0, 1, 5) == [7]
    assert blocking_rules(inp, grid, 0, 1, 3) == []
    assert blocking_rules(inp, grid, 0, 1, 4) == []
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
    for k in (0, 1, 2, 5):
        grid = empty_grid(3)
        ap = approved_grid(3)
        grid[1][k] = 0
        ap[1][k] = True
        assert forward_night_block(inp, grid, ap, 0, 0, 3) is True
        assert forward_night_block(inp, grid, ap, 0, 0, 4) is True


def test_forward_night_block_not_approved():
    inp = make_inputs([("Ann", "")], DATES)
    grid = empty_grid(3)
    ap = approved_grid(3)
    grid[1][0] = 0
    assert forward_night_block(inp, grid, ap, 0, 0, 3) is False


def test_forward_night_block_next_day_night_slots():
    inp = make_inputs([("Ann", "")], DATES)
    for k in (3, 4, 6):
        grid = empty_grid(3)
        ap = approved_grid(3)
        grid[1][k] = 0
        ap[1][k] = True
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
