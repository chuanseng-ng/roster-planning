from roster.fairness import eligible_dates, ratio_less, candidate_order, next_rand, date_ranks, RAND_M
from roster.model import M_ALL, M_DAY
from tests.helpers import make_inputs


def test_eligible_dates_excludes_exempt_and_full_day_leave_only():
    inp = make_inputs([("Ann", ""), ("Bob", "")], ["2027-01-01", "2027-02-06", "2027-02-07"],
                      exempt=[("Ann", 0)], leave=[("Ann", 1, M_ALL), ("Bob", 1, M_DAY)])
    assert eligible_dates(inp) == [1, 3]


def test_ratio_less_uses_cross_multiplication():
    assert ratio_less(1, 3, 1, 2) and not ratio_less(1, 2, 1, 3) and not ratio_less(2, 4, 1, 2)


def test_order_ratio_then_standby_then_name_zero_eligible_last():
    inp = make_inputs([("Dan", ""), ("bob", ""), ("Ann", ""), ("Cat", ""), ("Eve", "")],
                      ["2027-01-01"])
    #            Dan bob Ann Cat Eve
    active = [1, 0, 0, 0, 0]
    standby = [0, 1, 0, 0, 0]
    eligible = [4, 4, 4, 0, 4]
    assert [inp.staff[i] for i in candidate_order(inp, 0, active, standby, eligible)] == \
        ["Ann", "Eve", "bob", "Dan", "Cat"]


def test_two_zero_eligible_ordered_by_standby_then_name():
    inp = make_inputs([("Zed", ""), ("Amy", ""), ("Bea", ""), ("Cal", "")], ["2027-01-01"])
    active = [0, 0, 0, 0]
    standby = [0, 2, 0, 1]
    eligible = [0, 0, 3, 3]
    # Bea (0/3, standby 0), Cal (0/3, standby 1), then zero-eligible Zed (standby 0), Amy (2)
    assert [inp.staff[i] for i in candidate_order(inp, 0, active, standby, eligible)] == \
        ["Bea", "Cal", "Zed", "Amy"]


def test_zero_eligible_same_standby_falls_to_name():
    inp = make_inputs([("Zed", ""), ("amy", "")], ["2027-01-01"])
    assert candidate_order(inp, 0, [5, 0], [1, 1], [0, 0]) == [1, 0]


def test_equal_ratio_different_denominators_fall_to_standby():
    inp = make_inputs([("Ann", ""), ("Bob", ""), ("Cat", "")], ["2027-01-01"])
    active = [2, 1, 0]
    standby = [0, 3, 5]
    eligible = [4, 2, 4]
    # Cat 0/4 first; Ann 2/4 and Bob 1/2 are equal, Ann has fewer standby
    assert candidate_order(inp, 0, active, standby, eligible) == [2, 0, 1]


def test_name_tiebreak_uses_normalised_name():
    inp = make_inputs([(" bob ", ""), ("Ann", "")], ["2027-01-01"])
    assert candidate_order(inp, 0, [0, 0], [0, 0], [2, 2]) == [1, 0]


def test_full_tie_keeps_sheet_order():
    inp = make_inputs([("Ann", ""), ("ANN", "")], ["2027-01-01"])
    assert candidate_order(inp, 0, [0, 0], [0, 0], [2, 2]) == [0, 1]


def test_eligible_dates_excludes_weekday_and_holiday_opt_outs():
    # 2027-02-05 Fri, 02-06 Sat, 02-07 Sun, 02-08 Mon
    dates = ["2027-02-05", "2027-02-06", "2027-02-07", "2027-02-08"]
    inp = make_inputs([("Ann", ""), ("Bob", ""), ("Cy", ""), ("Dee", "")], dates,
                      no_weekday=[("Ann", (1 << 5) | (1 << 6))],
                      no_holiday=[("Bob", 0), ("Bob", 3), ("Dee", 3)],
                      exempt=[("Dee", 3)])
    # Ann loses Sat and Sun, Bob loses dates 0 and 3, Cy none, Dee: date 3 counted once.
    assert eligible_dates(inp) == [2, 2, 4, 3]


def test_eligible_dates_opt_outs_overlap_other_exclusions_once():
    dates = ["2027-02-05", "2027-02-06"]
    inp = make_inputs([("Ann", "")], dates, no_weekday=[("Ann", 1 << 4)], no_holiday=[("Ann", 0)],
                      exempt=[("Ann", 0)], leave=[("Ann", 1, M_ALL)])
    assert eligible_dates(inp) == [0]


def test_eligible_dates_opt_outs_off_with_their_rules():
    dates = ["2027-02-05", "2027-02-06"]
    inp = make_inputs([("Ann", "")], dates, no_weekday=[("Ann", 1 << 4)], no_holiday=[("Ann", 1)],
                      rules_off=(9, 10))
    assert eligible_dates(inp) == [2]


# --- seeded pseudo-random rank ------------------------------------------------------

def test_next_rand_reference_values():
    assert RAND_M == 2147483647
    assert next_rand(1) == 16807
    assert next_rand(16807) == 282475249
    assert next_rand(282475249) == 1622650073
    assert next_rand(2147483646) == 2147466840


def test_next_rand_stays_in_range_for_the_extremes():
    for x in (1, 2, 127772, 127773, 127774, 1073741823, 2147483645, 2147483646):
        y = next_rand(x)
        assert 1 <= y <= RAND_M - 1


def test_date_ranks_seed_zero_is_all_zero():
    assert date_ranks(0, 46388, 4) == [0, 0, 0, 0]
    assert date_ranks(0, 46388, 0) == []


def test_date_ranks_deterministic_and_differ_by_seed_and_date():
    a = date_ranks(1001, 46388, 6)
    assert a == date_ranks(1001, 46388, 6)
    assert len(a) == 6
    assert a != date_ranks(1002, 46388, 6)
    assert a != date_ranks(1001, 46389, 6)
    assert len(set(a)) == 6


def test_date_ranks_range_and_mixing_precondition_at_the_extremes():
    for seed in (1, 2, 999999999, 2147483646, 2147483647, 2147483648):
        for serial in (1, 46000, 46388, 47000, 2147483645, 2147483646, 2147483647, 2147483648):
            ranks = date_ranks(seed, serial, 5)
            for r in ranks:
                assert 1 <= r <= RAND_M - 1


def test_date_ranks_prefix_does_not_depend_on_staff_count():
    assert date_ranks(77, 46400, 8)[:3] == date_ranks(77, 46400, 3)


def find_seed_where_rank_order_differs(inp, n):
    for seed in range(1, 200):
        r = date_ranks(seed, inp.dates[0], n)
        if r[0] < r[1]:
            return seed, r
    raise AssertionError("no seed")


def test_seeded_rank_breaks_ties_before_name():
    inp = make_inputs([("Ann", ""), ("Bob", "")], ["2027-01-01"])
    for seed in range(1, 200):
        r = date_ranks(seed, inp.dates[0], 2)
        if r[1] < r[0]:
            inp.settings.seed = seed
            assert candidate_order(inp, 0, [0, 0], [0, 0], [2, 2]) == [1, 0]
            return
    raise AssertionError("no seed")


def test_ratio_and_standby_dominate_the_rank():
    inp = make_inputs([("Ann", ""), ("Bob", ""), ("Cat", "")], ["2027-01-01"])
    for seed in range(1, 200):
        r = date_ranks(seed, inp.dates[0], 3)
        if r[0] < r[1] < r[2]:
            inp.settings.seed = seed
            # Ann has the lowest rank but the highest ratio: she is not first, she is last.
            assert candidate_order(inp, 0, [1, 0, 0], [0, 0, 0], [2, 2, 2]) == [1, 2, 0]
            # Equal ratios: standby decides before rank (Ann has more standby).
            assert candidate_order(inp, 0, [0, 0, 0], [1, 0, 0], [2, 2, 2]) == [1, 2, 0]
            # Equal everything: the rank decides, so sheet order here.
            assert candidate_order(inp, 0, [0, 0, 0], [0, 0, 0], [2, 2, 2]) == [0, 1, 2]
            # Zero eligible dates stay last whatever the rank.
            assert candidate_order(inp, 0, [0, 0, 0], [0, 0, 0], [0, 2, 2]) == [1, 2, 0]
            return
    raise AssertionError("no seed")


def test_equal_rank_falls_to_name(monkeypatch):
    import roster.fairness as fairness
    inp = make_inputs([("Zed", ""), ("amy", "")], ["2027-01-01"])
    inp.settings.seed = 5
    monkeypatch.setattr(fairness, "date_ranks", lambda seed, serial, n: [7, 7])
    assert candidate_order(inp, 0, [0, 0], [0, 0], [2, 2]) == [1, 0]
