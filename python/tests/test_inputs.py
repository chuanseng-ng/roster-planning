from roster.csvio import RawTables, read_scenario, write_rows, STAFF_HEADER
from roster.inputs import build_inputs
from roster.validate import validate
from roster.model import to_serial, weekday_of

def tables(lastyear=(), leave=(), rules=None, holidays=None, staff=None, max_active="3", seed=""):
    r = {"Rule 8": "Y", "Rule 1": "Y", "Rule 2": "Y", "Rule 4": "Y", "Rule 5": "Y", "Rule 6": "Y", "Rule 7": "N",
         "Rule 9": "Y", "Rule 10": "Y"}
    if rules:
        r.update(rules)
    settings = [["Year", "2027"], ["Count Day", "2"], ["Count Evening", "1"], ["Count Night", "2"],
                ["Count Standby D/E", "1"], ["Count Standby N", "1"]]
    for k in ["Rule 1", "Rule 2", "Rule 4", "Rule 5", "Rule 6", "Rule 7"]:
        settings.append([k, r[k]])
    settings.append(["Rule 8", r["Rule 8"]])
    settings.append(["Max active dates", max_active])
    settings.append(["Rule 9", r["Rule 9"]])
    settings.append(["Rule 10", r["Rule 10"]])
    settings.append(["Seed", seed])
    settings.append(["Seed used", ""])
    if staff is None:
        staff = [["Ann", "Y", "Haem", "Night", "", "", "", ""], ["Bob", "N", "", "", "", "", "", ""]]
    if holidays is None:
        holidays = [["New Year's Day", "2027-01-01", "N"], ["Good Friday", "2027-03-26", "N"],
                    ["Good Friday", "2027-03-27", "N"]]
    return RawTables(staff, holidays, [list(x) for x in lastyear], [list(x) for x in leave], settings)

LY = [[" good friday ", "2026-04-03", "Ann", "Day 1"], ["Good Friday", "2026-04-03", "Bob", "Standby N"]]
LV = [["Ann", "2027-03-26", "2027-03-27", "Day"], ["Ann", "2027-03-27", "2027-03-27", "Night"]]

def test_exemption_by_holiday_name_ignores_standby_and_case():
    raw = tables(lastyear=LY)
    assert validate(raw) == []
    inp = build_inputs(raw)
    assert inp.exempt == [[False, True, True], [False, False, False]]

def test_rule4_off_clears_exemptions():
    inp = build_inputs(tables(lastyear=LY, rules={"Rule 4": "N"}))
    assert inp.exempt == [[False, False, False], [False, False, False]]

def test_leave_masks_cover_range_and_combine():
    raw = tables(leave=LV)
    assert validate(raw) == []
    assert build_inputs(raw).leave == [[0, 1, 5], [0, 0, 0]]

def test_rule5_and_rule6_off_clear_masks():
    inp = build_inputs(tables(leave=LV, rules={"Rule 5": "N", "Rule 6": "N"}))
    assert inp.leave == [[0, 0, 0], [0, 0, 0]]
    assert inp.cannot == [0, 0]
    inp = build_inputs(tables(leave=LV))
    assert inp.cannot == [4, 0]

def test_role_list_detects_special_coag():
    staff = [["A", "N", "Haem, special coag ", "", "", "", "", ""],
             ["B", "N", "Haem, special  coag", "", "", "", "", ""],
             ["C", "N", "Special Coagulation", "", "", "", "", ""]]
    inp = build_inputs(tables(staff=staff))
    assert inp.coag == [True, False, False]

def test_dates_sorted_and_names_follow():
    hol = [["Zeta ", "2027-12-25", "N"], ["Alpha", "2027-01-01", "N"], ["Mid", "2027-06-01", "N"]]
    inp = build_inputs(tables(holidays=hol))
    assert inp.dates == [to_serial("2027-01-01"), to_serial("2027-06-01"), to_serial("2027-12-25")]
    assert inp.holiday == ["Alpha", "Mid", "Zeta"]
    assert inp.staff == ["Ann", "Bob"]
    assert inp.senior == [True, False]
    assert inp.settings.counts == [2, 1, 2, 1, 1]
    assert inp.settings.rules[7] is False

def test_read_scenario_roundtrip(tmp_path):
    raw = tables(lastyear=LY, leave=LV)
    write_rows(str(tmp_path / "staff.csv"), STAFF_HEADER, raw.staff)
    write_rows(str(tmp_path / "holidays.csv"), ["Holiday name", "Date", "Added"], raw.holidays)
    write_rows(str(tmp_path / "lastyear.csv"), ["Holiday name", "Date", "Staff name", "Slot"], raw.lastyear)
    write_rows(str(tmp_path / "leave.csv"), ["Staff name", "From date", "To date", "Shift"], raw.leave)
    write_rows(str(tmp_path / "settings.csv"), ["Key", "Value"], raw.settings)
    back = read_scenario(str(tmp_path))
    assert back == raw
    (tmp_path / "leave.csv").unlink()
    assert read_scenario(str(tmp_path)).leave == []


def test_rule_8_and_max_active_read():
    inp = build_inputs(tables())
    assert inp.settings.rules[8] is True and inp.settings.max_active == 3
    inp = build_inputs(tables(rules={"Rule 8": "n"}, max_active=" 12 "))
    assert inp.settings.rules[8] is False and inp.settings.max_active == 12


def test_staff_header_has_the_eight_columns():
    assert STAFF_HEADER == ["Name", "Senior", "Role", "Cannot do", "Two nights then two off",
                            "Night-off-night-off", "Not on weekdays", "Not on holidays"]


def test_short_staff_rows_are_padded_to_eight_columns(tmp_path):
    (tmp_path / "staff.csv").write_text("Name,Senior,Role,Cannot do\nAnn,Y,Haem,Night\n",
                                        encoding="utf-8")
    for name in ("holidays", "settings"):
        (tmp_path / (name + ".csv")).write_text("a,b,c\n", encoding="utf-8")
    assert read_scenario(str(tmp_path)).staff == [["Ann", "Y", "Haem", "Night", "", "", "", ""]]


OPT_STAFF = [["Ann", "Y", "", "", "y", "", "Mon, Wednesday", " good friday "],
             ["Bob", "N", "", "", "N", " Y ", "sun,,sat", "New Year's Day,Good Friday"],
             ["Cy", "N", "", "", "", "", "", ""]]


def test_night_options_read_y_n_blank():
    raw = tables(staff=OPT_STAFF, rules={"Rule 7": "Y"})
    assert validate(raw) == []
    inp = build_inputs(raw)
    assert inp.two_nights == [True, False, False]
    assert inp.alt_nights == [False, True, False]


def test_rule_7_off_clears_night_options():
    inp = build_inputs(tables(staff=OPT_STAFF))             # tables() has Rule 7 off
    assert inp.two_nights == [False, False, False]
    assert inp.alt_nights == [False, False, False]


def test_weekday_masks_bit0_is_monday():
    inp = build_inputs(tables(staff=OPT_STAFF))
    assert inp.no_weekday == [1 | 4, 64 | 32, 0]
    inp = build_inputs(tables(staff=OPT_STAFF, rules={"Rule 9": "N"}))
    assert inp.no_weekday == [0, 0, 0]


def test_weekday_all_names_map_to_their_bits():
    words = "mon tue wed thu fri sat sun".split()
    full = "Monday Tuesday Wednesday Thursday Friday Saturday Sunday".split()
    for i in range(7):
        for w in (words[i], full[i].upper()):
            staff = [["A", "N", "", "", "", "", " " + w + " ", ""]]
            assert build_inputs(tables(staff=staff)).no_weekday == [1 << i]


def test_holiday_opt_out_matrix_by_name_and_case():
    hol = [["New Year's Day", "2027-01-01", "N"], ["Good Friday", "2027-03-26", "N"],
           ["Good Friday", "2027-03-27", "N"]]
    inp = build_inputs(tables(staff=OPT_STAFF))
    assert inp.no_holiday == [[False, True, True], [True, True, True], [False, False, False]]
    inp = build_inputs(tables(staff=OPT_STAFF, rules={"Rule 10": "N"}))
    assert inp.no_holiday == [[False] * 3] * 3


def test_weekday_formula_agrees_with_datetime_for_consecutive_2027_dates():
    import datetime
    for day in range(1, 15):
        d = datetime.date(2027, 6, day)
        assert weekday_of(to_serial(d.isoformat())) == d.weekday()


def test_rules_dict_has_rules_9_and_10():
    inp = build_inputs(tables())
    assert inp.settings.rules[9] is True and inp.settings.rules[10] is True
    inp = build_inputs(tables(rules={"Rule 9": "n", "Rule 10": "N"}))
    assert inp.settings.rules[9] is False and inp.settings.rules[10] is False


def test_seed_blank_means_zero_and_a_number_is_read():
    assert build_inputs(tables()).settings.seed == 0
    assert build_inputs(tables(seed=" 1234 ")).settings.seed == 1234
    assert build_inputs(tables(seed="999999999")).settings.seed == 999999999


def test_seed_used_is_not_read_by_build_inputs():
    raw = tables(seed="5")
    raw.settings[-1][1] = "77"
    assert build_inputs(raw).settings.seed == 5
