from roster.model import NIGHT, M_ALL, weekday_of


def blocking_rules(inp, grid, s, d, k):
    """Rules among 2 to 10 (not 1) that stop staff s taking slot k on date index d, ascending.
    The cell (d, k) itself is ignored. Backward only: later dates are never looked at."""
    out = []
    slot = inp.slots[k]
    # Rule 2: a second special coag person in an active slot on this date.
    if inp.settings.rules[2] and slot.active and inp.coag[s]:
        for j in range(len(inp.slots)):
            if j != k and inp.slots[j].active and grid[d][j] >= 0 and grid[d][j] != s \
                    and inp.coag[grid[d][j]]:
                out.append(2)
                break
    # Rule 3: already in another cell of this date.
    for j in range(len(inp.slots)):
        if j != k and grid[d][j] == s:
            out.append(3)
            break
    # Rule 4: exempt, for active slots only.
    if slot.active and inp.exempt[s][d]:
        out.append(4)
    # Rule 5: leave.
    lv = inp.leave[s][d]
    if (lv & M_ALL) != 0 or (lv & slot.mask) != 0:
        out.append(5)
    # Rule 6: cannot-do flags.
    if (inp.cannot[s] & slot.mask) != 0:
        out.append(6)
    # Rule 7: rest after night.
    if inp.settings.rules[7]:
        if rest_blocked(inp, grid, s, d, k):
            out.append(7)
    # Rule 8: yearly cap on active dates, for active slots only.
    if inp.settings.rules[8] and slot.active:
        if active_dates_before(inp, grid, s, d) >= inp.settings.max_active:
            out.append(8)
    # Rule 9: weekday opt-out, for active slots only.
    if slot.active and ((inp.no_weekday[s] >> weekday_of(inp.dates[d])) & 1) == 1:
        out.append(9)
    # Rule 10: holiday opt-out, for active slots only.
    if slot.active and inp.no_holiday[s][d]:
        out.append(10)
    return out


def consecutive(inp, d):
    """True when date index d exists and follows date index d - 1 by exactly one calendar day."""
    if d <= 0 or d >= len(inp.dates):
        return False
    return inp.dates[d] - inp.dates[d - 1] == 1


def night_on(inp, grid, s, x):
    """True when s holds a Night cell on date index x."""
    for j in range(len(inp.slots)):
        if inp.slots[j].kind == NIGHT and grid[x][j] == s:
            return True
    return False


def rest_blocked(inp, grid, s, d, k):
    """Rule 7 for staff s in slot k on date index d: True when the rest after night forbids it.
    Standby slots are never blocked. Backward only; the cell (d, k) itself is ignored."""
    if not inp.slots[k].active:
        return False
    n1 = False
    n2 = False
    n3 = False
    if consecutive(inp, d):
        n1 = night_on(inp, grid, s, d - 1)
        if consecutive(inp, d - 1):
            n2 = night_on(inp, grid, s, d - 2)
            if consecutive(inp, d - 2):
                n3 = night_on(inp, grid, s, d - 3)
    is_night = inp.slots[k].kind == NIGHT
    if n1 and n2:
        return True
    if n1:
        if is_night and inp.two_nights[s]:
            return False
        return True
    if n2 and n3:
        return True
    if is_night and not inp.alt_nights[s]:
        # one night block per run: any earlier night in the same run blocks a new one
        x = d
        while consecutive(inp, x):
            x -= 1
            if night_on(inp, grid, s, x):
                return True
    return False


def active_dates_before(inp, grid, s, d):
    """Number of date indexes d2 < d on which s holds an active slot in grid."""
    n = 0
    for d2 in range(d):
        for j in range(len(inp.slots)):
            if inp.slots[j].active and grid[d2][j] == s:
                n += 1
                break
    return n


def forward_cap_block(inp, grid, approved, s, d, k):
    """True when rule 8 is on, slot k is active, and the active dates of s before d plus the
    later dates on which s holds an approved active cell reach max_active."""
    if not inp.settings.rules[8]:
        return False
    if not inp.slots[k].active:
        return False
    n = active_dates_before(inp, grid, s, d)
    for d2 in range(d + 1, len(inp.dates)):
        for j in range(len(inp.slots)):
            if inp.slots[j].active and approved[d2][j] and grid[d2][j] == s:
                n += 1
                break
    return n >= inp.settings.max_active


def forward_night_block(inp, grid, approved, s, d, k):
    """True when rule 7 is on, slot k is a Night slot, and putting s there would make an
    already approved later cell of s in the same run break rule 7. Cell (d, k) may be empty or
    a GAP code (an approval fills a GAP cell); it is never overwritten when it holds a person."""
    if not inp.settings.rules[7]:
        return False
    if inp.slots[k].kind != NIGHT:
        return False
    if grid[d][k] >= 0:
        return False
    # rest_blocked for every approved later cell of s in the run, before the night is written
    before = []
    x = d + 1
    while consecutive(inp, x):
        for j in range(len(inp.slots)):
            if approved[x][j] and grid[x][j] == s:
                before.append(rest_blocked(inp, grid, s, x, j))
        x += 1
    saved = grid[d][k]
    grid[d][k] = s
    result = False
    i = 0
    x = d + 1
    while consecutive(inp, x):
        for j in range(len(inp.slots)):
            if approved[x][j] and grid[x][j] == s:
                if (not before[i]) and rest_blocked(inp, grid, s, x, j):
                    result = True
                i += 1
        x += 1
    grid[d][k] = saved
    return result
