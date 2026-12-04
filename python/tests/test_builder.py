"""Keeps the two build paths in step.

build/build.ps1 (PowerShell) and build/modBuilder.bas (run from inside Excel) must build the
same workbook. Neither can be executed here, so these tests compare their source text:
sheet names, headers, sample-data loads, buttons, sheet notes and the output file name.
"""
import importlib.util
import pathlib
import re

ROOT = pathlib.Path(__file__).resolve().parents[2]
PS1 = (ROOT / "build" / "build.ps1").read_text(encoding="ascii")
BAS_PATH = ROOT / "build" / "modBuilder.bas"
BAS = BAS_PATH.read_bytes().decode("ascii").replace("\r\n", "\n")
GUIDE = (ROOT / "docs" / "build-in-excel.md").read_text(encoding="utf-8")

_spec = importlib.util.spec_from_file_location("check_vba", ROOT / "tools" / "check_vba.py")
check_vba = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(check_vba)


def single_quoted(text):
    return re.findall(r"'([^']*)'", text)


def double_quoted(text):
    return re.findall(r'"([^"]*)"', text)


def ps1_sheet_names():
    m = re.search(r"^\$sheetNames\s*=\s*@\((.*?)\)\s*$", PS1, re.MULTILINE)
    assert m, "build.ps1 has no $sheetNames = @(...) line"
    return single_quoted(m.group(1))


def bas_sheet_lists():
    return [double_quoted(m) for m in re.findall(r"^\s*sheetList = Array\((.*)\)\s*$", BAS, re.MULTILINE)]


def test_builder_passes_the_vba_checker():
    assert check_vba.check_text("modBuilder", BAS_PATH.read_bytes()) == []


def test_builder_entry_point_exists():
    assert re.search(r"^Public Sub BuildPlanner\(\)\s*$", BAS, re.MULTILINE)


def test_sheet_names_and_order_match():
    lists = bas_sheet_lists()
    assert len(lists) == 3, "expected sheetList in SetupSheets, FormatSheets and AddNotes"
    names = ps1_sheet_names()
    assert lists[0] == names                      # SetupSheets
    assert lists[2] == names                      # AddNotes
    assert lists[1] == [n for n in names if n not in ("Approvals", "Test")]   # FormatSheets


def test_headers_match():
    ps1 = {}
    for sheet, body in re.findall(r"Write-Header \$sheetObjs\['(\w+)'\]\s+@\((.*?)\)\s*$", PS1, re.MULTILINE):
        ps1[sheet] = single_quoted(body)
    bas = {}
    for sheet, body in re.findall(r'WriteHeader wb\.Worksheets\("(\w+)"\), Array\((.*)\)\s*$', BAS, re.MULTILINE):
        bas[sheet] = double_quoted(body)
    assert len(ps1) == 9
    assert bas == ps1


def test_sample_data_loads_match():
    ps1 = {}
    for sheet, name, width, cols in re.findall(
            r"Load-Table \$sheetObjs\['(\w+)'\]\s+\(Join-Path \$fixDir '([\w.]+)'\)\s+(\d+)\s+@\(([\d, ]*)\)", PS1):
        ps1[sheet] = (name, int(width), sorted(int(c) for c in cols.replace(" ", "").split(",") if c))
    bas = {}
    for sheet, name, width, c1, c2 in re.findall(
            r'LoadTable wb\.Worksheets\("(\w+)"\), repo & "\\fixtures\\normal_year\\([\w.]+)", (\d+), (\d+), (\d+)', BAS):
        bas[sheet] = (name, int(width), sorted(c for c in (int(c1), int(c2)) if c))
    assert len(ps1) == 4
    assert bas == ps1
    assert "(Join-Path $fixDir 'settings.csv')" in PS1
    assert r'repo & "\fixtures\normal_year\settings.csv"' in BAS
    assert r'repo & "\fixtures\testsheet.csv"' in BAS


def test_buttons_match():
    ps1 = set(re.findall(r"Add-Button \S+\s+'(\w+)'\s+(\d+)\s+(\d+)\s+'([^']+)'\s+'([\w.]+)'", PS1))
    bas = set(re.findall(r'AddButton wb\.Worksheets\("\w+"\), "(\w+)", (\d+), (\d+), "([^"]+)", "([\w.]+)"', BAS))
    assert len(ps1) == 5
    assert bas == ps1


def test_button_sheets_match():
    bas = {m[1]: m[0] for m in re.findall(r'AddButton wb\.Worksheets\("(\w+)"\), "\w+", \d+, \d+, "([^"]+)"', BAS)}
    assert bas == {"Generate roster": "Settings", "Start new year": "Settings", "Run self-test": "Settings",
                   "Expand long weekends": "Holidays", "Apply approvals": "Review"}


def test_button_macros_exist_in_modmain():
    modmain = (ROOT / "src" / "vba" / "modMain.bas").read_bytes().decode("ascii")
    for macro in set(re.findall(r'"(modMain\.\w+)"', BAS)):
        proc = macro.split(".")[1]
        assert re.search(r"^Public Sub %s\(\)" % proc, modmain, re.MULTILINE), macro


def test_sheet_notes_match():
    ps1 = {}
    for sheet, body in re.findall(r"^\s*\$sheetNotes\['(\w+)'\]\s*=\s*(.*)$", PS1, re.MULTILINE):
        ps1[sheet] = single_quoted(body)
    bas = {}
    for sheet, body in re.findall(r'^\s*Case "(\w+)"\n\s*NoteFor = (.*)$', BAS, re.MULTILINE):
        bas[sheet] = double_quoted(body)
    assert sorted(ps1) == sorted(ps1_sheet_names())
    assert bas == ps1


def test_holiday_reminder_and_output_name_match():
    for text in ("Sample dates - verify against MOM", "PHRosterPlanner.xlsm", "modSelfTest.SelfTestSilent"):
        assert text in PS1
        assert text in BAS


def test_fixtures_are_ascii():
    # modBuilder reads the CSV files byte for byte as ANSI text, so they must stay ASCII.
    for path in sorted((ROOT / "fixtures").rglob("*.csv")):
        assert all(b < 128 for b in path.read_bytes()), path


def test_guide_names_the_module_and_macro():
    assert "build\\modBuilder.bas" in GUIDE
    assert "BuildPlanner" in GUIDE


def test_both_builders_expect_18_settings_keys():
    from roster import model
    assert len(model.SETTINGS_KEYS) == 18
    rows = (ROOT / "fixtures" / "normal_year" / "settings.csv").read_text(encoding="ascii").splitlines()
    assert len(rows) == 19                                  # header + 18 keys
    assert re.search(r"\$nSet -ne 18\b", PS1)
    assert "should hold 18 keys" in PS1
    assert "# Settings rows 2-19" in PS1
    assert "If rowCount <> 19 Then" in BAS
    assert "a header and 18 keys" in BAS
    assert "ReDim block(1 To 18, 1 To 2)" in BAS
    assert "For r = 1 To 18" in BAS
    assert "ws.Cells(19, 2)).Value2 = block" in BAS


def test_settings_note_has_the_seed_line_in_both_builders():
    assert "'Seed: blank = new shuffle each time.'" in PS1
    assert '"Seed: blank = new shuffle each time."' in BAS


def test_both_builders_ship_a_blank_seed():
    # The sample settings carry a fixed Seed for the self-test fixtures, but the Settings sheet of
    # the built workbook must leave Seed blank so each Generate roster gives a new shuffle.
    assert "if ($src[0] -ne 'Seed') { $setData[$r, 1] = $src[1] }" in PS1
    assert 'If csvRows(r + 1, 1) <> "Seed" Then' in BAS
