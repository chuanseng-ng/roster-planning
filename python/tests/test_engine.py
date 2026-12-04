import copy
import random

from roster import engine, model
from roster.engine import new_result, solve_year, max_matching
from roster.model import GAP, GAP_SENIOR, GAP_COAG, EMPTY_CELL
from tests.helpers import make_inputs


def names(inp, res, d):
    out = []
    for v in res.grid[d]:
        out.append(inp.staff[v] if v >= 0 else {GAP: "GAP", GAP_SENIOR: "GAP:S", GAP_COAG: "GAP:C"}[v])
    return out


def solved(inp):
    res = new_result(inp)
    solve_year(inp, res, 0)
    return res


BASE = [("A1", "SC"), ("A2", "S"), ("B1", ""), ("B2", ""), ("B3", ""), ("B4", ""), ("B5", ""), ("B6", "")]
# Default layout columns: 0 Day 1, 1 Day 2, 2 Evening, 3 Night 1, 4 Night 2, 5 Standby D/E, 6 Standby N.


def test_single_date_fills_in_candidate_order():
    inp = make_inputs(BASE, ["2027-01-01"])
    res = solved(inp)
    assert names(inp, res, 0) == ["A1", "B1", "B2", "A2", "B3", "B4", "B5"]
    assert res.nodes[0] == 7 and not res.cut_short[0] and res.unmet[0] == []
    assert res.active_count == [1, 1, 1, 1, 1, 0, 0, 0]
    assert res.standby_count == [0, 0, 0, 0, 0, 1, 1, 0]


def test_second_date_prefers_lowest_ratio_then_fewest_standby():
    inp = make_inputs(BASE, ["2027-01-01", "2027-03-10"])
    res = solved(inp)
    assert names(inp, res, 1) == ["A1", "B6", "B4", "A2", "B5", "B1", "B2"]


def test_only_senior_for_one_group_reserves_gap_and_uses_coag_standby():
    # Order B1..B6, S2, S1 (S1 exempt, so last). S2 -> Day 1, no senior for night: GAP:S in Night 2.
    # Coag step: S1 is the only coag person and is exempt: (a) none; (b) first standby slot in
    # column order, Standby D/E. Then B1, B2, B3 fill Day 2, Evening, Night 1 and B4 Standby N.
    staff = [("S1", "SC"), ("S2", "S")] + [("B%d" % i, "") for i in range(1, 7)]
    inp = make_inputs(staff, ["2027-01-01"], exempt=[("S1", 0)])
    res = solved(inp)
    assert names(inp, res, 0) == ["S2", "B1", "B2", "B3", "GAP:S", "S1", "B4"]
    assert not res.cut_short[0]


def test_no_coag_at_all_reserves_first_standby_slot():
    # One coag step per date: GAP:C in the first empty standby slot (Standby D/E) only; Standby N
    # is filled by B4. Score (1,0,2) equals the bound (1,0,2) at the first leaf: 7 placements.
    staff = [("S1", "S"), ("S2", "S")] + [("B%d" % i, "") for i in range(1, 7)]
    inp = make_inputs(staff, ["2027-01-01"])
    res = solved(inp)
    assert names(inp, res, 0) == ["S1", "B1", "B2", "S2", "B3", "GAP:C", "B4"]
    assert res.nodes[0] == 7 and res.unmet[0] == []


def test_matching_values():
    assert max_matching(3, [[0], [0, 1], [1]]) == 2
    assert max_matching(2, [[], []]) == 0
    assert max_matching(3, [[0, 1], [0], [2]]) == 3


def test_coag_fallback_once_per_date():
    # Coag staff C1, C2 are exempt, so they sort last and cannot take active slots.
    # Order: B1..B6, S1, S2, C1, C2. S1 -> Day 1, S2 -> Night 1, one coag step for the date:
    # C1 -> Standby D/E (fallback, penalty 1; C2 stays out), then B1, B2, B3, B4 into Day 2,
    # Evening, Night 2, Standby N. First leaf (0,0,1) equals the bound.
    staff = [("S1", "S"), ("S2", "S"), ("C1", "C"), ("C2", "C")] + [("B%d" % i, "") for i in range(1, 7)]
    inp = make_inputs(staff, ["2027-01-01"], exempt=[("C1", 0), ("C2", 0)])
    res = solved(inp)
    assert names(inp, res, 0) == ["S1", "B1", "B2", "S2", "B3", "C1", "B4"]
    assert res.nodes[0] == 7 and not res.cut_short[0] and res.unmet[0] == []


def test_coag_unmet_with_no_standby_slots():
    # Order B1, S1, S2. S1 -> Day 1, S2 -> Night 1, the single coag step is unmet and reserves
    # the last empty active slot (Night 2), B1 -> Day 2, Evening has nobody: GAP.
    # Score (2,2,2) equals the bound (gapsA 2, activeA 2, one coag requirement) at the first leaf.
    inp = make_inputs([("S1", "S"), ("S2", "S"), ("B1", "")], ["2027-01-01"], counts=(2, 1, 2, 0, 0))
    res = solved(inp)
    assert names(inp, res, 0) == ["S1", "B1", "GAP", "S2", "GAP:C"]
    assert res.unmet[0] == [] and res.nodes[0] == 5


def test_unmet_without_a_slot():
    # One Night slot only: senior step puts GAP:S in it; coag step then has no slot left.
    inp = make_inputs([("B1", "")], ["2027-01-01"], counts=(0, 0, 1, 0, 0))
    res = solved(inp)
    assert names(inp, res, 0) == ["GAP:S"]
    assert res.unmet[0] == [(-1, GAP_COAG)]


def test_plain_shortage_stops_at_the_bound():
    # A1 (senior, cannot do nights) -> Day 1; SC1 (senior + coag, only night-capable person) ->
    # Night 1 as senior N and as the date's coag; Night 2 and Standby N nobody. First leaf (2,1,0)
    # equals the bound.
    staff = [("A1", "Sn")] + [("N%02d" % i, "n") for i in range(1, 19)] + [("SC1", "SC")]
    assert len(staff) == 20
    inp = make_inputs(staff, ["2027-01-01"])
    res = solved(inp)
    assert names(inp, res, 0) == ["A1", "N01", "N02", "SC1", "GAP", "N03", "GAP"]
    assert res.cut_short[0] is False and res.nodes[0] < 100


def test_backtracking_undoes_first_senior():
    # A1 is the only senior able to do Night; A2 (senior+coag, cannot Night). The first leaf puts
    # A1 in Day 1, GAP:S in Night 2 and A2 (coag step) in Day 2: score (1,1,2). The search must
    # reach A2 -> Day 1, A1 -> Night 1 with score (0,0,0).
    staff = [("A1", "S"), ("A2", "SCn")] + [("B%d" % i, "") for i in range(1, 6)]
    inp = make_inputs(staff, ["2027-01-01"])
    res = solved(inp)
    assert names(inp, res, 0) == ["A2", "B1", "B2", "A1", "B3", "B4", "B5"]


def test_rest_after_night():
    # old: staff A1, A2 + B1..B8; A2 (night on day 0) took Night 1 again on day 1.
    # new: a night holder has no active slot the next day, so a third senior A3 is added to
    # keep a senior for each group on day 1.
    # Day 0: order A1, A2, A3, B1..B8. Senior step Day+evening: A1 -> Day 1; senior step Night:
    # A2 -> Night 1; coag step skipped (A1 is special coag and active). Slots: Day 2 A3, Evening B1,
    # Night 2 B2, Standby D/E B3, Standby N B4.
    # Day 1: active/eligible 1/2 for A1, A2, A3, B1, B2; standby B3, B4 -> order B5, B6, B7, B8,
    # B3, B4, A1, A2, A3, B1, B2. A2 and B2 (nights on day 0) are blocked from every active slot.
    # Senior step Day+evening: A1 -> Day 1; senior step Night: A2 blocked, A3 -> Night 1; then
    # Day 2 B5, Evening B6, Night 2 B7, Standby D/E B8, Standby N B3.
    staff = [("A1", "SC"), ("A2", "S"), ("A3", "S")] + [("B%d" % i, "") for i in range(1, 9)]
    inp = make_inputs(staff, ["2027-02-06", "2027-02-07"])
    res = solved(inp)
    assert names(inp, res, 0) == ["A1", "A3", "B1", "A2", "B2", "B3", "B4"]
    assert names(inp, res, 1) == ["A1", "B5", "B6", "A3", "B7", "B8", "B3"]
    for k in (3, 4):
        s = res.grid[0][k]
        for j, slot in enumerate(inp.slots):
            if res.grid[1][j] == s:
                assert not slot.active


def test_rule_switches():
    inp = make_inputs([("B%d" % i, "") for i in range(1, 8)], ["2027-01-01"], rules_off=(1, 2))
    res = solved(inp)
    assert names(inp, res, 0) == ["B1", "B2", "B3", "B4", "B5", "B6", "B7"]


def test_approved_cell_kept():
    inp = make_inputs(BASE, ["2027-01-01", "2027-03-10"])
    res = solved(inp)
    res.grid[1] = [EMPTY_CELL] * 7
    res.grid[1][0] = 7  # B6
    res.approved[1][0] = True
    solve_year(inp, res, 1)
    assert names(inp, res, 1) == ["B6", "A1", "B4", "A2", "B5", "B1", "B2"]
    assert res.grid[1].count(7) == 1
    assert res.active_count == [2, 2, 1, 1, 1, 1, 1, 1]
    assert res.standby_count == [0, 0, 1, 1, 0, 1, 1, 0]


def test_forward_night_block():
    # B1 cannot do Day/Evening but is approved in Day 1 on day 2. Without the forward block B1
    # would take Night 2 on day 1; with it, B1 goes to Standby N.
    staff = [("A1", "SC"), ("A2", "S"), ("B1", "de")] + [("B%d" % i, "") for i in range(2, 7)]
    inp = make_inputs(staff, ["2027-02-06", "2027-02-07"])
    res = new_result(inp)
    res.grid[1][0] = 2
    res.approved[1][0] = True
    solve_year(inp, res, 0)
    assert names(inp, res, 0) == ["A1", "B2", "B3", "A2", "B4", "B5", "B1"]
    assert res.grid[1][0] == 2


def test_node_cap(monkeypatch):
    staff = [("S1", "SC"), ("S2", "S")] + [("B%d" % i, "") for i in range(1, 7)]
    inp = make_inputs(staff, ["2027-01-01"], exempt=[("S1", 0)])
    monkeypatch.setattr(model, "NODE_CAP", 50)
    res = solved(inp)
    assert res.nodes[0] <= 51
    assert EMPTY_CELL not in res.grid[0]
    assert names(inp, res, 0) == ["S2", "B1", "B2", "B3", "GAP:S", "S1", "B4"]


def test_node_cap_small(monkeypatch):
    # The first leaf needs 7 nodes; with cap 8 the 9th node trips the cut-off.
    staff = [("S1", "SC"), ("S2", "S")] + [("B%d" % i, "") for i in range(1, 7)]
    inp = make_inputs(staff, ["2027-01-01"], exempt=[("S1", 0)])
    monkeypatch.setattr(model, "NODE_CAP", 8)
    res = solved(inp)
    assert res.cut_short[0] is True and res.nodes[0] == 9
    assert names(inp, res, 0) == ["S2", "B1", "B2", "B3", "GAP:S", "S1", "B4"]


def test_determinism():
    inp = make_inputs(BASE, ["2027-01-01", "2027-03-10", "2027-03-11"])
    a = solved(inp)
    b = solved(inp)
    assert a.grid == b.grid and a.nodes == b.nodes and a.unmet == b.unmet


def test_recount_leaves_result_unchanged():
    inp = make_inputs(BASE, ["2027-01-01", "2027-03-10"])
    res = solved(inp)
    before = copy.deepcopy(res)
    solve_year(inp, res, 1)
    assert res == before
    assert names(inp, res, 1) == ["A1", "B6", "B4", "A2", "B5", "B1", "B2"]
    solve_year(inp, res, len(inp.dates))
    assert res == before


def solved_exhaustive(inp, monkeypatch):
    """Solve the year with the early stop disabled: the bound is unreachable, so the search
    runs to completion (pruning against the best score still applies)."""
    with monkeypatch.context() as m:
        m.setattr(engine._Search, "lower_bound", lambda self: (-1, -1, -1))
        return solved(inp)


def test_penalty_prefers_unmet_coag_slot_over_fallback_plus_gap(monkeypatch):
    # Counts (1, 2, 0, 1, 1): slots Day, Evening 1, Evening 2, Standby D/E, Standby N.
    # P3, P4 ("en") can only do Day. No seniors. Hand trace, penalty = 2 per unmet + 1 per fallback.
    # Date 0: order P0..P4 (all ratios 0). Senior step -> GAP:S in Evening 2 (last empty active),
    #   (1,1,2). Coag step (a): P0 in Day first (first leaf worse), improved by P0 in Evening 1,
    #   then P3 Day, P1 Standby D/E, P2 Standby N -> (1,1,2) == bound (1,1,2): [P3,P0,GAP:S,P1,P2].
    # Date 1: eligible P0=1,P1=2,P2=1,P3=2,P4=2; active P0=1,P3=1; standby P1=1,P2=1 ->
    #   order P4,P1,P2,P3,P0. P0 on leave, P2 exempt (standby only), P3/P4 Day only.
    #   Senior -> GAP:S Evening 2 (1,1,2). Coag (a) none; (b) P2 -> Standby D/E (0,0,1) -> (1,1,3);
    #   P4 Day, P1 Evening 1, Standby N: nobody -> GAP (2,1,3). Bound: gapsA 2, activeA 1,
    #   reqG/reqA 1, p_lb 2+1 -> (2,1,3) == score, stop. The alternative GAP:C in Standby D/E with
    #   P2 in Standby N is (2,1,4), worse; the old scoring (fallback count) wrongly preferred it.
    staff = [("P0", "C"), ("P1", ""), ("P2", "C"), ("P3", "en"), ("P4", "en")]
    inp = make_inputs(staff, ["2027-02-10", "2027-02-11"], counts=(1, 2, 0, 1, 1),
                      exempt=[("P2", 1)], leave=[("P0", 1, model.M_ALL)])
    res = solved(inp)
    assert names(inp, res, 0) == ["P3", "P0", "GAP:S", "P1", "P2"]
    assert names(inp, res, 1) == ["P4", "P1", "GAP:S", "P2", "GAP"]
    ex = solved_exhaustive(inp, monkeypatch)
    assert ex.grid == res.grid and ex.unmet == res.unmet
    assert not any(ex.cut_short)


def test_early_stop_matches_exhaustive_search_random(monkeypatch):
    rng = random.Random(20261126)
    seed_rng = random.Random(7)          # separate stream: the generated cases stay as before
    checked = 0
    cap_bit = 0
    all_dates = ["2027-02-10", "2027-02-11", "2027-02-12", "2027-02-13"]
    for _ in range(400):
        n = rng.randint(4, 7)
        staff = []
        for i in range(n):
            flags = "".join(f for f in "SCden" if rng.random() < 0.25)
            staff.append(("P%d" % i, flags))
        counts = tuple(rng.choice([0, 1, 1, 2]) for _ in range(5))
        nd = rng.randint(1, 4)
        dates = all_dates[:nd]
        exempt = [(nm, d) for nm, _ in staff for d in range(nd) if rng.random() < 0.15]
        leave = [(nm, d, rng.choice([1, 2, 4, 8, 3])) for nm, _ in staff for d in range(nd)
                 if rng.random() < 0.15]
        max_active = rng.choice([1, 2, 3])
        rules_off = []
        if rng.random() < 0.3:
            rules_off.append(8)
        if rng.random() < 0.3:
            rules_off.append(2)
        inp = make_inputs(staff, dates, counts=counts, exempt=exempt, leave=leave,
                          max_active=max_active, rules_off=tuple(rules_off),
                          seed=seed_rng.randint(1, 999999999))
        res = solved(inp)
        ex = solved_exhaustive(inp, monkeypatch)
        if any(ex.cut_short):
            continue
        checked += 1
        assert res.grid == ex.grid and res.unmet == ex.unmet and res.nodes <= ex.nodes
        if 8 not in rules_off and max(res.active_count) >= max_active and nd > max_active:
            cap_bit += 1
    assert checked >= 300
    assert cap_bit > 10


# --- rule 2 per date, rule 8 --------------------------------------------------------

def test_senior_who_is_coag_satisfies_both_and_second_coag_stays_out_of_active_slots():
    # Order A0, A1, A2, B1..B4. A1 (senior+coag) -> Day 1, A2 (senior) -> Night 1; the coag step
    # is skipped (A1 is an active coag). A0 (coag, first in order) is refused every active slot
    # and takes Standby D/E; B1, B2, B3, B4 fill Day 2, Evening, Night 2, Standby N. Score
    # (0,0,0) equals the bound at the first leaf: 6 placements plus A0 = 7 nodes.
    staff = [("A0", "C"), ("A1", "SC"), ("A2", "S")] + [("B%d" % i, "") for i in range(1, 5)]
    inp = make_inputs(staff, ["2027-01-01"])
    res = solved(inp)
    assert names(inp, res, 0) == ["A1", "B1", "B2", "A2", "B3", "A0", "B4"]
    assert res.nodes[0] == 7 and res.unmet[0] == []
    assert res.active_count == [0, 1, 1, 1, 1, 1, 0]
    assert res.standby_count == [1, 0, 0, 0, 0, 0, 1]


def test_rule_2_off_lets_coag_people_be_active_together():
    staff = [("A0", "C"), ("A1", "SC"), ("A2", "S")] + [("B%d" % i, "") for i in range(1, 5)]
    inp = make_inputs(staff, ["2027-01-01"], rules_off=(2,))
    res = solved(inp)
    assert names(inp, res, 0) == ["A1", "A0", "B1", "A2", "B2", "B3", "B4"]
    assert res.nodes[0] == 7


def test_coag_step_tries_all_active_slots_across_groups():
    # Rule 1 off. A0 (coag, cannot do Day/Evening) is the first in order; the coag step tries every
    # active slot in column order and A0 is eligible only for Night 1. Then B1, B2, B3 fill
    # Day 1, Day 2, Evening, B4 Night 2, B5 Standby D/E, B6 Standby N.
    staff = [("A0", "Cde")] + [("B%d" % i, "") for i in range(1, 7)]
    inp = make_inputs(staff, ["2027-01-01"], rules_off=(1,))
    res = solved(inp)
    assert names(inp, res, 0) == ["B1", "B2", "B3", "A0", "B4", "B5", "B6"]
    assert res.nodes[0] == 7


def test_approved_standby_coag_skips_the_coag_step():
    # A0 approved in Standby D/E. No coag step (no penalty, no placement): A1 -> Day 1, A2 ->
    # Night 1, B1 Day 2, B2 Evening, B3 Night 2, B4 Standby N: 6 placements.
    staff = [("A0", "C"), ("A1", "S"), ("A2", "S")] + [("B%d" % i, "") for i in range(1, 5)]
    inp = make_inputs(staff, ["2027-01-01"])
    res = new_result(inp)
    res.grid[0][5] = 0
    res.approved[0][5] = True
    solve_year(inp, res, 0)
    assert names(inp, res, 0) == ["A1", "B1", "B2", "A2", "B3", "A0", "B4"]
    assert res.nodes[0] == 6


def test_approved_active_coag_counts_and_blocks_other_coag_people():
    # A0 (coag) approved in Day 2, so a coag person is already active. Order A0, A1, A2, B1..B4.
    # Senior step DE: A1 (senior+coag) is refused all active slots, A2 -> Day 1. Senior step N: A1
    # refused, A2 used: GAP:S in Night 2. Coag step skipped. B1 Evening, B2 Night 1, A1 Standby D/E
    # (standby is never blocked), B3 Standby N. First leaf (1,1,2) is also the best: 7 nodes in all
    # (6 for the leaf, then A2 -> Evening is the only option that is strictly better than a
    # (1,1,2) leaf at that point, and its senior step N can only give (1,1,2), which is pruned).
    staff = [("A0", "C"), ("A1", "SC"), ("A2", "S")] + [("B%d" % i, "") for i in range(1, 5)]
    inp = make_inputs(staff, ["2027-01-01"])
    res = new_result(inp)
    res.grid[0][1] = 0
    res.approved[0][1] = True
    solve_year(inp, res, 0)
    assert names(inp, res, 0) == ["A2", "A0", "B1", "B2", "GAP:S", "A1", "B3"]
    assert res.nodes[0] == 7


def test_cap_reached_gives_a_plain_gap():
    # Rules 1 and 2 off, cap 1, three active slots. Date 0: P0 Day, P1 Evening, P2 Night.
    # Date 1: order P3, P4, P0, P1, P2 (ratios 0, 0, 1/2 ...). P3 Day, P4 Evening, the cap blocks P0, P1,
    # P2 from Night: GAP (1,1,0), the bound.
    staff = [("P%d" % i, "") for i in range(5)]
    inp = make_inputs(staff, ["2027-01-01", "2027-03-10"], counts=(1, 1, 1, 0, 0),
                      rules_off=(1, 2), max_active=1)
    res = solved(inp)
    assert names(inp, res, 0) == ["P0", "P1", "P2"]
    assert names(inp, res, 1) == ["P3", "P4", "GAP"]
    assert res.nodes[0] == 3 and res.nodes[1] == 3
    assert res.active_count == [1, 1, 1, 1, 1]
    inp = make_inputs(staff, ["2027-01-01", "2027-03-10"], counts=(1, 1, 1, 0, 0),
                      rules_off=(1, 2, 8), max_active=1)
    assert names(inp, solved(inp), 1) == ["P3", "P4", "P0"]


def test_cap_does_not_apply_to_standby():
    # Cap 1, counts (1,0,0,1,0): Day and Standby D/E. Date 1: P0 (capped) may still take standby.
    staff = [("P0", ""), ("P1", "")]
    inp = make_inputs(staff, ["2027-01-01", "2027-03-10"], counts=(1, 0, 0, 1, 0),
                      rules_off=(1, 2), max_active=1)
    res = solved(inp)
    assert names(inp, res, 0) == ["P0", "P1"]
    assert names(inp, res, 1) == ["P1", "P0"]


def test_forward_cap_block_keeps_an_earlier_date_free_for_an_approved_later_one():
    # Cap 1. P0 is approved in Day on date 1, so P0 cannot also be active on date 0.
    staff = [("P%d" % i, "") for i in range(5)]
    inp = make_inputs(staff, ["2027-01-01", "2027-03-10"], counts=(1, 1, 1, 0, 0),
                      rules_off=(1, 2), max_active=1)
    res = new_result(inp)
    res.grid[1][0] = 0
    res.approved[1][0] = True
    solve_year(inp, res, 0)
    assert names(inp, res, 0) == ["P1", "P2", "P3"]
    assert names(inp, res, 1) == ["P0", "P4", "GAP"]


# --- night patterns and opt-outs ---------------------------------------------------------

def test_two_nights_person_pairs_nights_then_rests_two_days():
    # Rule 1 and 2 off, counts (0, 0, 1, 0, 0): one Night slot only. T may work two nights in a row
    # and then rests two days; the others share the remaining nights.
    # Order day 0: P0..P3 (ratios 0): P0 -> Night. Day 1: P1, P2, P3 (0/4) before P0 (1/4), but
    # we want the T pair: with P0 flagged T and everybody else blocked, P0 repeats.
    staff = [("P0", "T"), ("P1", "n"), ("P2", "n")]
    dates = ["2027-02-10", "2027-02-11", "2027-02-12", "2027-02-13", "2027-02-14"]
    inp = make_inputs(staff, dates, counts=(0, 0, 1, 0, 0), rules_off=(1, 2, 8))
    res = solved(inp)
    # only P0 can do nights: day 0 night, day 1 night (second of the pair), days 2 and 3 are
    # rest days (GAP), day 4 a new night would be a second block: not allowed without A.
    assert [names(inp, res, d) for d in range(5)] == [["P0"], ["P0"], ["GAP"], ["GAP"], ["GAP"]]
    inp = make_inputs(staff, dates, counts=(0, 0, 1, 0, 0), rules_off=(1, 2, 8))
    inp.alt_nights[0] = True
    res = solved(inp)
    assert [names(inp, res, d) for d in range(5)] == [["P0"], ["P0"], ["GAP"], ["GAP"], ["P0"]]
    inp = make_inputs([("P0", ""), ("P1", "n"), ("P2", "n")], dates, counts=(0, 0, 1, 0, 0),
                      rules_off=(1, 2, 8))
    res = solved(inp)
    assert [names(inp, res, d) for d in range(5)] == [["P0"], ["GAP"], ["GAP"], ["GAP"], ["GAP"]]


def test_weekday_opt_out_keeps_a_person_out_of_active_slots_but_allows_standby():
    # 2027-02-05 Friday, 02-06 Saturday. Counts (1, 0, 0, 1, 0): Day and Standby D/E.
    # Order date 0: P0, P1. P0 opted out of Friday: P1 -> Day, P0 -> Standby D/E.
    staff = [("P0", ""), ("P1", "")]
    inp = make_inputs(staff, ["2027-02-05", "2027-02-06"], counts=(1, 0, 0, 1, 0), rules_off=(1, 2),
                      no_weekday=[("P0", 1 << 4)])
    res = solved(inp)
    assert names(inp, res, 0) == ["P1", "P0"]
    # eligible: P0 1 (Saturday only), P1 2. Date 1: P0 ratio 0/1, P1 1/2 -> P0 -> Day.
    assert res.eligible == [1, 2]
    assert names(inp, res, 1) == ["P0", "P1"]


def test_holiday_opt_out_keeps_a_person_out_of_active_slots():
    staff = [("P0", ""), ("P1", "")]
    inp = make_inputs(staff, ["2027-02-05", "2027-02-06"], counts=(1, 0, 0, 1, 0), rules_off=(1, 2),
                      no_holiday=[("P0", 0)])
    res = solved(inp)
    assert names(inp, res, 0) == ["P1", "P0"]
    assert res.eligible == [1, 2]


def test_forward_night_block_in_the_search():
    # Counts (1, 0, 1, 0, 0): Day and Night. P0 (cannot do Day, so only a Night is possible on
    # day 0) is approved in Day on day 1, so a night on day 0 would break rule 7 for that cell.
    # Order P0..P4: Day -> P1 (P0 cannot), Night -> P2 (P0 forward-blocked).
    staff = [("P0", "d"), ("P1", ""), ("P2", ""), ("P3", ""), ("P4", "")]
    inp = make_inputs(staff, ["2027-02-10", "2027-02-11"], counts=(1, 0, 1, 0, 0), rules_off=(1, 2))
    res = new_result(inp)
    res.grid[1][0] = 0
    res.approved[1][0] = True
    solve_year(inp, res, 0)
    assert names(inp, res, 0) == ["P1", "P2"]
    assert names(inp, res, 1) == ["P0", "P3"]
    # With rule 7 off P0 takes the night.
    inp = make_inputs(staff, ["2027-02-10", "2027-02-11"], counts=(1, 0, 1, 0, 0),
                      rules_off=(1, 2, 7))
    res = new_result(inp)
    res.grid[1][0] = 0
    res.approved[1][0] = True
    solve_year(inp, res, 0)
    assert names(inp, res, 0) == ["P1", "P0"]


def test_early_stop_matches_exhaustive_search_with_options_random(monkeypatch):
    rng = random.Random(20261203)
    seed_rng = random.Random(11)         # separate stream: the generated cases stay as before
    checked = 0
    options_seen = 0
    base = ["2027-02-%02d" % day for day in range(8, 15)]
    for _ in range(300):
        n = rng.randint(4, 7)
        staff = []
        for i in range(n):
            flags = "".join(f for f in "SCdenTA" if rng.random() < (0.3 if f in "TA" else 0.22))
            staff.append(("P%d" % i, flags))
        counts = tuple(rng.choice([0, 1, 1, 2]) for _ in range(5))
        nd = rng.randint(1, 5)
        start = rng.randint(0, 2)
        step = []
        idx = start
        for _ in range(nd):
            step.append(idx)
            idx += 1 if rng.random() < 0.8 else 2
        dates = []
        for i in step:
            dates.append(base[i] if i < len(base) else "2027-02-%02d" % (8 + i))
        exempt = [(nm, d) for nm, _ in staff for d in range(nd) if rng.random() < 0.1]
        leave = [(nm, d, rng.choice([1, 2, 4, 8, 3])) for nm, _ in staff for d in range(nd)
                 if rng.random() < 0.1]
        no_weekday = [(nm, rng.randint(1, 127)) for nm, _ in staff if rng.random() < 0.2]
        no_holiday = [(nm, d) for nm, _ in staff for d in range(nd) if rng.random() < 0.1]
        max_active = rng.choice([1, 2, 3, 99])
        rules_off = []
        for r in (2, 8, 9, 10):
            if rng.random() < 0.15:
                rules_off.append(r)
        inp = make_inputs(staff, dates, counts=counts, exempt=exempt, leave=leave,
                          max_active=max_active, rules_off=tuple(rules_off),
                          no_weekday=no_weekday, no_holiday=no_holiday,
                          seed=seed_rng.randint(1, 999999999))
        res = solved(inp)
        ex = solved_exhaustive(inp, monkeypatch)
        if any(ex.cut_short):
            continue
        checked += 1
        assert res.grid == ex.grid and res.unmet == ex.unmet and res.nodes <= ex.nodes, (
            staff, dates, counts, exempt, leave, no_weekday, no_holiday, max_active, rules_off)
        if any(inp.two_nights) or any(inp.alt_nights) or any(inp.no_weekday) \
                or any(any(row) for row in inp.no_holiday):
            options_seen += 1
    assert checked >= 250
    assert options_seen >= 200
