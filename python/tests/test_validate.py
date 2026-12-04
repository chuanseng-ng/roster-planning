from roster.csvio import RawTables
from roster.validate import validate

def good():
    settings = [["Year", "2027"], ["Count Day", "2"], ["Count Evening", "1"], ["Count Night", "2"],
                ["Count Standby D/E", "1"], ["Count Standby N", "1"], ["Rule 1", "Y"],
                ["Rule 2", "Y"], ["Rule 4", "Y"], ["Rule 5", "Y"], ["Rule 6", "Y"], ["Rule 7", "N"],
                ["Rule 8", "Y"], ["Max active dates", "3"], ["Rule 9", "Y"], ["Rule 10", "Y"],
                ["Seed", ""], ["Seed used", ""]]
    staff = [["Ann", "Y", "Haem, special coag", "Night", "Y", "", "Mon, tuesday", "good friday"],
             ["Bob", "N", "", "", "", "N", "", ""],
             ["Cy", "N", "", "Day, Evening", " y ", " n ", " SAT ,, sunday ",
              "New Year's Day, Good Friday,"]]
    holidays = [["New Year's Day", "2027-01-01", "N"], ["Good Friday", "2027-03-26", "N"]]
    lastyear = [["Good Friday", "2026-04-03", "Ann", "Day 1"]]
    leave = [["Bob", "2027-03-26", "2027-03-27", "Day"]]
    return RawTables(staff, holidays, lastyear, leave, settings)

def check(raw, msg):
    assert msg in validate(raw)

def test_good_tables_have_no_messages():
    assert validate(good()) == []

def test_missing_key():
    raw = good()
    raw.settings = raw.settings[1:]
    check(raw, "Settings: missing key Year")

def test_year_not_whole():
    raw = good()
    raw.settings[0][1] = "20x7"
    check(raw, "Settings: Year must be a whole number")

def test_count_range():
    raw = good()
    raw.settings[1][1] = "10"
    check(raw, "Settings: Count Day must be a whole number from 0 to 9")

def test_rule_yn():
    raw = good()
    raw.settings[6][1] = "maybe"
    check(raw, "Settings: Rule 1 must be Y or N")

def test_rule_8_yn():
    raw = good()
    raw.settings[12][1] = "maybe"
    assert validate(raw) == ["Settings: Rule 8 must be Y or N"]


def test_max_active_dates_valid_forms():
    for ok in ["1", "3", "10", "99", " 7 ", "07"]:
        raw = good()
        raw.settings[13][1] = ok
        assert validate(raw) == [], ok


def test_max_active_dates_invalid_forms():
    msg = "Settings: Max active dates must be a whole number from 1 to 99"
    for bad in ["0", "00", "100", "-1", "1.5", "x", "", "9 9", "1e1"]:
        raw = good()
        raw.settings[13][1] = bad
        assert validate(raw) == [msg], bad


def test_new_keys_missing_give_only_missing_messages():
    raw = good()
    raw.settings = raw.settings[:12] + raw.settings[14:]
    assert validate(raw) == ["Settings: missing key Rule 8", "Settings: missing key Max active dates"]


def test_rule_9_and_10_yn_in_key_order():
    raw = good()
    raw.settings[14][1] = "maybe"
    raw.settings[15][1] = ""
    assert validate(raw) == ["Settings: Rule 9 must be Y or N", "Settings: Rule 10 must be Y or N"]


def test_settings_keys_end_with_seed_and_seed_used():
    from roster.model import SETTINGS_KEYS, SWITCHABLE_RULES
    assert len(SETTINGS_KEYS) == 18
    assert SETTINGS_KEYS[14:] == ["Rule 9", "Rule 10", "Seed", "Seed used"]
    assert SWITCHABLE_RULES == [1, 2, 4, 5, 6, 7, 8, 9, 10]


def test_staff_option_columns_accept_y_n_blank_in_any_case():
    raw = good()
    raw.staff[1][4] = "y"
    raw.staff[1][5] = " Y "
    assert validate(raw) == []


def test_staff_two_nights_and_alt_nights_must_be_y_n_or_blank():
    raw = good()
    raw.staff[1][4] = "maybe"
    raw.staff[1][5] = "1"
    assert validate(raw) == ["Staff row 2: Two nights then two off must be Y, N or blank",
                             "Staff row 2: Night-off-night-off must be Y, N or blank"]


def test_staff_unknown_weekday_reports_each_word_as_entered_trimmed():
    raw = good()
    raw.staff[0][6] = " Mon,Funday , wed, Thurs,,"
    assert validate(raw) == ["Staff row 1: unknown weekday Funday",
                             "Staff row 1: unknown weekday Thurs"]


def test_staff_weekday_full_and_short_names_all_accepted():
    raw = good()
    raw.staff[1][6] = "MON,tue,Wed,THU,fri,Sat,sun,Monday,TUESDAY,wednesday,Thursday,Friday,Saturday,Sunday"
    assert validate(raw) == []


def test_staff_holiday_must_be_on_the_holidays_sheet():
    raw = good()
    raw.staff[1][7] = " good FRIDAY , Boxing Day ,, Easter  Monday"
    assert validate(raw) == [
        "Staff row 2: holiday Boxing Day in Not on holidays is not on the Holidays sheet",
        "Staff row 2: holiday Easter  Monday in Not on holidays is not on the Holidays sheet"]


def test_staff_option_messages_follow_cannot_do_in_column_order():
    raw = good()
    raw.staff[1][3] = "Lunch"
    raw.staff[1][4] = "q"
    raw.staff[1][5] = "q"
    raw.staff[1][6] = "xx"
    raw.staff[1][7] = "yy"
    assert validate(raw) == [
        "Staff row 2: unknown Cannot do value Lunch",
        "Staff row 2: Two nights then two off must be Y, N or blank",
        "Staff row 2: Night-off-night-off must be Y, N or blank",
        "Staff row 2: unknown weekday xx",
        "Staff row 2: holiday yy in Not on holidays is not on the Holidays sheet"]


def test_staff_holiday_check_uses_the_holidays_table_even_when_a_row_is_blank_named():
    raw = good()
    raw.holidays[0][0] = ""
    raw.staff[1][7] = "New Year's Day"
    msgs = validate(raw)
    assert "Staff row 2: holiday New Year's Day in Not on holidays is not on the Holidays sheet" in msgs


def test_staff_name_blank():
    raw = good()
    raw.staff[1][0] = "  "
    check(raw, "Staff row 2: name is blank")

def test_staff_duplicate():
    raw = good()
    raw.staff[2][0] = " ann "
    check(raw, "Staff row 3: duplicate name ann")

def test_staff_ascii():
    raw = good()
    raw.staff[1][0] = "Zoë"
    check(raw, "Staff row 2: name must use plain ASCII characters")

def test_staff_name_gap():
    raw = good()
    raw.staff[1][0] = " gap "
    check(raw, "Staff row 2: name cannot be GAP")

def test_staff_senior():
    raw = good()
    raw.staff[1][1] = "Q"
    check(raw, "Staff row 2: Senior must be Y or N")

def test_staff_cannot_do():
    raw = good()
    raw.staff[1][3] = "Day, Lunch,"
    check(raw, "Staff row 2: unknown Cannot do value Lunch")

def test_holiday_name_blank():
    raw = good()
    raw.holidays[0][0] = ""
    check(raw, "Holidays row 1: holiday name is blank")

def test_holiday_ascii():
    raw = good()
    raw.holidays[0][0] = "Café Day"
    check(raw, "Holidays row 1: holiday name must use plain ASCII characters")

def test_holiday_invalid_date():
    raw = good()
    raw.holidays[0][1] = "2027-02-30"
    check(raw, "Holidays row 1: invalid date")

def test_holiday_outside_year():
    raw = good()
    raw.holidays[0][1] = "2026-12-31"
    check(raw, "Holidays row 1: date is outside year 2027")

def test_holiday_duplicate_date():
    raw = good()
    raw.holidays[1][1] = "2027-01-01"
    check(raw, "Holidays row 2: duplicate date 2027-01-01")

def test_lastyear_unknown_staff():
    raw = good()
    raw.lastyear[0][2] = "Zed"
    check(raw, "LastYear row 1: unknown staff name Zed")

def test_lastyear_unknown_holiday():
    raw = good()
    raw.lastyear[0][0] = "Boxing Day"
    check(raw, "LastYear row 1: holiday name Boxing Day is not on the Holidays sheet")

def test_lastyear_slot_blank():
    raw = good()
    raw.lastyear[0][3] = " "
    check(raw, "LastYear row 1: Slot is blank")

def test_leave_unknown_staff():
    raw = good()
    raw.leave[0][0] = "Zed"
    check(raw, "Leave row 1: unknown staff name Zed")

def test_leave_invalid_date():
    raw = good()
    raw.leave[0][1] = "27-03-26"
    check(raw, "Leave row 1: invalid date")

def test_leave_from_after_to():
    raw = good()
    raw.leave[0][1] = "2027-03-28"
    check(raw, "Leave row 1: From date is after To date")

def test_leave_unknown_shift():
    raw = good()
    raw.leave[0][3] = "Lunch"
    check(raw, "Leave row 1: unknown Shift Lunch")

def test_all_problems_reported_together():
    raw = good()
    raw.staff[1][1] = "Q"
    raw.leave[0][3] = "Lunch"
    assert validate(raw) == ["Staff row 2: Senior must be Y or N",
                             "Leave row 1: unknown Shift Lunch"]

YEAR_MSG = "Settings: Year must be a whole number"

def test_year_rejected_forms():
    for bad in ["27", "02027", "1899", "20270"]:
        raw = good()
        raw.settings[0][1] = bad
        assert YEAR_MSG in validate(raw), bad

def test_year_accepted_forms():
    for ok in ["1900", "2027", " 2027 "]:
        raw = good()
        raw.settings[0][1] = ok
        raw.holidays = []
        raw.lastyear = []
        raw.leave = []
        assert YEAR_MSG not in validate(raw), ok

def test_holiday_date_before_1900():
    for bad in ["0027-01-01", "1899-12-31"]:
        raw = good()
        raw.holidays[0][1] = bad
        check(raw, "Holidays row 1: invalid date")

def test_leave_from_before_1900():
    raw = good()
    raw.leave[0][1] = "1899-12-31"
    check(raw, "Leave row 1: invalid date")

def test_exact_missing_key():
    raw = good()
    raw.settings = [row for row in raw.settings if row[0] != "Rule 4"]
    assert validate(raw) == ["Settings: missing key Rule 4"]

def test_exact_staff_name_blank():
    raw = good()
    raw.staff[2][0] = ""
    assert validate(raw) == ["Staff row 3: name is blank"]

def test_exact_bad_year_skips_outside_year_check():
    raw = good()
    raw.settings[0][1] = "20x7"
    raw.holidays[0][1] = "2026-12-31"
    assert validate(raw) == [YEAR_MSG]


def test_seed_and_seed_used_accept_blank_and_one_to_nine_digits():
    for key, row in (("Seed", 16), ("Seed used", 17)):
        for ok in ("", " ", "1", " 42 ", "999999999", "000000007", "123456789"):
            raw = good()
            assert raw.settings[row][0] == key
            raw.settings[row][1] = ok
            assert validate(raw) == [], (key, ok)


def test_seed_and_seed_used_reject_everything_else():
    for key, row in (("Seed", 16), ("Seed used", 17)):
        msg = "Settings: " + key + " must be blank or a whole number from 1 to 999999999"
        for bad in ("0", "000", "1000000000", "0000000001", "-5", "1.5", "12a", "1 2", "abc", "+3"):
            raw = good()
            raw.settings[row][1] = bad
            assert validate(raw) == [msg], (key, bad)


def test_missing_seed_keys_are_reported_in_order():
    raw = good()
    raw.settings = raw.settings[:16]
    assert validate(raw) == ["Settings: missing key Seed", "Settings: missing key Seed used"]
