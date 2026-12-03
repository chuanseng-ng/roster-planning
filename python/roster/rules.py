from roster.model import NIGHT, SBY_N, M_ALL


def blocking_rules(inp, grid, s, d, k):
    """Rules among 2,3,4,5,6,7,8 that stop staff s taking slot k on date index d, ascending.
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
    # Rule 7: no day/evening work straight after a night.
    if inp.settings.rules[7] and d > 0:
        if inp.dates[d - 1] == inp.dates[d] - 1:
            if slot.kind != NIGHT and slot.kind != SBY_N:
                for j in range(len(inp.slots)):
                    if inp.slots[j].kind == NIGHT and grid[d - 1][j] == s:
                        out.append(7)
                        break
    # Rule 8: yearly cap on active dates, for active slots only.
    if inp.settings.rules[8] and slot.active:
        if active_dates_before(inp, grid, s, d) >= inp.settings.max_active:
            out.append(8)
    return out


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
    """True when staff s on a night slot k of date d would collide with an approved
    day/evening/standby D/E cell of s on the next calendar day (rule 7)."""
    if not inp.settings.rules[7]:
        return False
    if inp.slots[k].kind != NIGHT:
        return False
    if d + 1 >= len(inp.dates):
        return False
    if inp.dates[d + 1] != inp.dates[d] + 1:
        return False
    for j in range(len(inp.slots)):
        kind = inp.slots[j].kind
        if kind != NIGHT and kind != SBY_N:
            if approved[d + 1][j] and grid[d + 1][j] == s:
                return True
    return False
