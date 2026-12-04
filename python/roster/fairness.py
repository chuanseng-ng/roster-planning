from roster.model import M_ALL, norm, weekday_of

RAND_M = 2147483647


def eligible_dates(inp):
    """Per staff: number of dates that are not exempt, not full-day leave and not opted out
    (weekday or holiday)."""
    out = []
    for s in range(len(inp.staff)):
        n = 0
        for d in range(len(inp.dates)):
            ok = not inp.exempt[s][d] and (inp.leave[s][d] & M_ALL) == 0
            if ((inp.no_weekday[s] >> weekday_of(inp.dates[d])) & 1) == 1:
                ok = False
            if inp.no_holiday[s][d]:
                ok = False
            if ok:
                n += 1
        out.append(n)
    return out


def ratio_less(a1, e1, a2, e2):
    """Is a1/e1 strictly lower than a2/e2; requires e1, e2 > 0."""
    return a1 * e2 < a2 * e1


def next_rand(x):
    """Park-Miller step with Schrage's method (integer only, never leaves signed 32-bit range).
    Requires 1 <= x <= RAND_M - 1."""
    hi = x // 127773
    lo = x % 127773
    x = 16807 * lo - 2836 * hi
    if x <= 0:
        x = x + RAND_M
    return x


def date_ranks(seed, serial, n_staff):
    """Rank per staff index (sheet order) for the date with this Excel serial. Seed 0 gives no
    shuffle: every rank is 0, so the order falls through to the name."""
    if seed == 0:
        return [0] * n_staff
    x = (seed % (RAND_M - 1)) + 1                 # 1 .. M-1
    x = next_rand(x)
    k = serial % (RAND_M - 1)                     # mix the date in without overflow
    if x <= (RAND_M - 1) - k:
        x = x + k
    else:
        x = x - ((RAND_M - 1) - k)
    x = next_rand(x)
    x = next_rand(x)
    ranks = []
    for s in range(n_staff):
        x = next_rand(x)
        ranks.append(x)
    return ranks


def _before(inp, ranks, active_count, standby_count, eligible, x, y):
    """True when staff x must be tried strictly before staff y."""
    zx = eligible[x] == 0
    zy = eligible[y] == 0
    if zx != zy:
        return zy
    if not zx:
        if ratio_less(active_count[x], eligible[x], active_count[y], eligible[y]):
            return True
        if ratio_less(active_count[y], eligible[y], active_count[x], eligible[x]):
            return False
    if standby_count[x] != standby_count[y]:
        return standby_count[x] < standby_count[y]
    if ranks[x] != ranks[y]:
        return ranks[x] < ranks[y]
    nx = norm(inp.staff[x])
    ny = norm(inp.staff[y])
    if nx != ny:
        return nx < ny
    return False


def candidate_order(inp, d, active_count, standby_count, eligible):
    """Staff indexes in the order they are tried for date index d: staff with no eligible dates
    last, then lowest active/eligible ratio, then fewest standby, then the seeded rank of that
    date, then name. Stable insertion sort."""
    ranks = date_ranks(inp.settings.seed, inp.dates[d], len(inp.staff))
    order = []
    for s in range(len(inp.staff)):
        order.append(s)
    for i in range(1, len(order)):
        cur = order[i]
        j = i - 1
        while j >= 0 and _before(inp, ranks, active_count, standby_count, eligible, cur, order[j]):
            order[j + 1] = order[j]
            j -= 1
        order[j + 1] = cur
    return order
