"""Finding which spreadsheet rows hold the people on a scanned page.

Nothing here trusts File Name columns, progress files or saved row ranges.
Each scanned half is located in the sheet by its CONTENT: a local sequence
alignment (Smith-Waterman) of the page's person-rows against every sheet
row, scored by field similarity. The alignment is monotonic, so shifted,
missing, duplicated and reordered records show up as gaps and weak pairs,
which are reported rather than silently accepted.

A matched row is "strong" only when its own content clearly matches on at
least two fields, or when both neighbours match their neighbours in
sequence (position evidence). Weak rows are never BLUE or RED.

Two people whose rows were exchanged (row A holds the person who belongs on row B,
and B the one who belongs on A) are found by find_swaps and matched by
content; their confirmed cells are colored ORANGE.
"""
from checker.normalize import is_blank, similarity

GAP = -0.7
MATCH_FLOOR = 0.5          # similarity at which a pair scores zero
STRONG_SIM = 0.75
NEIGHBOUR_SIM = 0.6
DUP_SIM = 0.85


def pair_similarity(page_row: dict, sheet_row: dict, fields: list, weights: dict, kinds: dict, conv: dict):
    """(similarity 0..1, number of fields compared)."""
    total = wsum = 0.0
    n = 0
    for f in fields:
        a, b = sheet_row.get(f), page_row.get(f)
        if is_blank(a) or is_blank(b):
            continue
        w = weights.get(f, 1.0)
        total += w * similarity(kinds[f], a, b, conv)
        wsum += w
        n += 1
    if n == 0:
        return 0.0, 0
    return total / wsum, n


def _local_align(sim, n_page: int, n_sheet: int, masked=None):
    """Best local alignment. sim(k, j) -> (s, nfields). Returns (score, path)
    with path = [(k, j)] where k or j is None for a gap."""
    masked = masked or set()
    prev = [0.0] * (n_sheet + 1)
    back = []
    best = (0.0, 0, 0)
    for k in range(1, n_page + 1):
        cur = [0.0] * (n_sheet + 1)
        bk = [0] * (n_sheet + 1)
        for j in range(1, n_sheet + 1):
            if (j - 1) in masked:
                s = 0.0
            else:
                s = sim(k - 1, j - 1)[0]
            diag = prev[j - 1] + (s - MATCH_FLOOR) * 2
            up = prev[j] + GAP          # page row k has no sheet row
            left = cur[j - 1] + GAP     # sheet row j is not on this page
            v, b = 0.0, 0
            if diag > v:
                v, b = diag, 1
            if up > v:
                v, b = up, 2
            if left > v:
                v, b = left, 3
            cur[j], bk[j] = v, b
            if v > best[0]:
                best = (v, k, j)
        back.append(bk)
        prev = cur
    score, k, j = best
    path = []
    while k > 0 and j > 0:
        b = back[k - 1][j]
        if b == 0:
            break
        if b == 1:
            path.append((k - 1, j - 1))
            k, j = k - 1, j - 1
        elif b == 2:
            path.append((k - 1, None))
            k -= 1
        else:
            path.append((None, j - 1))
            j -= 1
    path.reverse()
    return score, path


SWAP_SIM = 0.8             # each person must clearly match the other's row
SWAP_GAIN = 0.25           # ... and clearly better than the row they sit on


def find_swaps(sim, pos, n: int, m: int) -> list:
    """Pairs of people whose sheet rows were exchanged: page rows p < q that
    belong on sheet rows a < b by the order of the rows around them, while
    row a holds q and row b holds p. Every one of the four comparisons must
    be decisive; anything less stays an ordinary alignment finding.
    pos: page index -> sheet index for rows already located by content.
    Returns [(p, q, a, b)] with 0-based indexes, no row used twice."""
    anchors = {k: j for k, j in pos.items() if sim(k, j)[0] >= NEIGHBOUR_SIM}

    def belongs(k, skip):
        for d in range(1, n):
            for kk in (k - d, k + d):
                if kk in anchors and kk not in skip:
                    return anchors[kk] + (k - kk)
        return None

    found = []
    for p in range(n):
        for q in range(p + 1, n):
            a, b = belongs(p, (p, q)), belongs(q, (p, q))
            if a is None or b is None or not (0 <= a < b < m):
                continue
            if any(kk not in (p, q) and anchors[kk] in (a, b) and sim(kk, anchors[kk])[0] >= STRONG_SIM
                   for kk in anchors):
                continue                      # someone else really is on one of those rows
            (s_pb, n_pb), (s_qa, n_qa) = sim(p, b), sim(q, a)
            s_pa, s_qb = sim(p, a)[0], sim(q, b)[0]
            if (n_pb >= 2 and n_qa >= 2 and s_pb >= SWAP_SIM and s_qa >= SWAP_SIM
                    and s_pa < STRONG_SIM and s_qb < STRONG_SIM
                    and s_pb >= s_pa + SWAP_GAIN and s_qa >= s_qb + SWAP_GAIN):
                found.append((s_pb + s_qa, p, q, a, b))
    swaps, used_k, used_j = [], set(), set()
    for _score, p, q, a, b in sorted(found, reverse=True):
        if {p, q} & used_k or {a, b} & used_j:
            continue
        swaps.append((p, q, a, b))
        used_k |= {p, q}
        used_j |= {a, b}
    return sorted(swaps)


def align_half(page_rows: list, sheet_rows: list, fields: list, weights: dict, kinds: dict, conv: dict) -> dict:
    """page_rows: [{field: value}] in page order (ditto marks resolved).
    sheet_rows: [(sheet_row_number, {field: value})] in sheet order.

    Returns {"pairs": {page_index: info}, "anomalies": [...], "score", "second",
    "block": (first_row, last_row) or None}."""
    cache = {}

    def sim(k, j):
        key = (k, j)
        if key not in cache:
            cache[key] = pair_similarity(page_rows[k], sheet_rows[j][1], fields, weights, kinds, conv)
        return cache[key]

    n, m = len(page_rows), len(sheet_rows)
    result = {"pairs": {}, "anomalies": [], "score": 0.0, "second": 0.0, "block": None, "extra_rows": []}
    if n == 0 or m == 0 or not fields:
        result["anomalies"].append({"type": "not_located", "detail": "nothing to align"})
        return result
    score, path = _local_align(sim, n, m)
    matched = [(k, j) for k, j in path if k is not None and j is not None]
    result["score"] = score
    if not matched or score < 1.0:
        result["anomalies"].append({"type": "not_located",
                                    "detail": "this page's rows were not found in the sheet with any confidence"})
        return result
    j0, j1 = matched[0][1], matched[-1][1]
    result["block"] = (sheet_rows[j0][0], sheet_rows[j1][0])

    # A second, separate block that also matches well: duplicated pages or
    # a page entered twice. The alignment of this page is then uncertain.
    masked = set(range(max(0, j0 - n), min(m, j1 + n + 1)))
    second, path2 = _local_align(sim, n, m, masked)
    result["second"] = second
    matched2 = [(k, j) for k, j in path2 if k is not None and j is not None]
    competing = second >= 0.6 * score and len(matched2) >= 3
    if competing:
        result["anomalies"].append({
            "type": "competing_block",
            "detail": f"sheet rows {sheet_rows[matched2[0][1]][0]}-{sheet_rows[matched2[-1][1]][0]} also match "
                      f"this page (score {second:.1f} vs {score:.1f}): possible duplicated page",
            "rows": [sheet_rows[j][0] for _k, j in matched2]})

    # Two people whose rows were exchanged: pos holds where each person IS
    # (by content), seq where each person BELONGS (by order on the page).
    pos = {k: j for k, j in matched}
    swaps = find_swaps(sim, pos, n, m)
    swapped_page = {k for p, q, _a, _b in swaps for k in (p, q)}
    swapped_rows = {j for _p, _q, a, b in swaps for j in (a, b)}
    pos = {k: j for k, j in pos.items() if k not in swapped_page and j not in swapped_rows}
    seq = dict(pos)
    belongs = {}
    for p, q, a, b in swaps:
        pos[p], pos[q], seq[p], seq[q] = b, a, a, b
        belongs[p], belongs[q] = a, b
    matched = sorted(pos.items())

    for k, j in matched:
        s, nf = sim(k, j)
        neighbours = sum(1 for dk in (-1, 1)
                         if k + dk in seq and seq[k + dk] == seq[k] + dk and sim(k + dk, pos[k + dk])[0] >= NEIGHBOUR_SIM)
        at_edge = (k == matched[0][0] or k == matched[-1][0])
        strong = (s >= STRONG_SIM and nf >= 2) or neighbours == 2 or (at_edge and neighbours == 1 and s >= 0.5)
        result["pairs"][k] = {"row": sheet_rows[j][0], "sim": round(s, 3), "fields": nf,
                              "neighbours": neighbours, "strong": strong and not competing, "notes": []}
        if k in belongs:
            other = sheet_rows[belongs[k]][0]
            result["pairs"][k]["swapped_with"] = other
            result["pairs"][k]["notes"].append(f"rows swapped: this person belongs on sheet row {other}")
    for p, q, a, b in swaps:
        ra, rb = sheet_rows[a][0], sheet_rows[b][0]
        result["anomalies"].append({
            "type": "swapped_rows", "rows": [ra, rb], "page_rows": [p + 1, q + 1],
            "detail": f"sheet rows {ra} and {rb} are swapped: row {ra} holds page row {q + 1} "
                      f"and row {rb} holds page row {p + 1}"})

    # Gaps inside the block.
    first_k, last_k = matched[0][0], matched[-1][0]
    for k in range(n):
        if k not in pos:
            where = "inside" if first_k < k < last_k else "at the edge of"
            result["anomalies"].append({"type": "missing_row", "page_row": k + 1,
                                        "detail": f"page row {k + 1} has no matching sheet row ({where} the block)"})
    for j in range(j0, j1 + 1):
        if j in pos.values():
            continue
        row_no = sheet_rows[j][0]
        empty = all(is_blank(v) for v in sheet_rows[j][1].values())
        dup_of = None
        for k, jj in matched:
            if abs(jj - j) <= 2 and sim(k, j)[0] >= DUP_SIM and sim(k, j)[1] >= 2:
                dup_of = sheet_rows[jj][0]
                break
        if empty:
            kind, detail = "blank_row", f"sheet row {row_no} is blank inside this page's block"
        elif dup_of:
            kind, detail = "duplicate_row", f"sheet row {row_no} repeats the record on sheet row {dup_of}"
        else:
            kind, detail = "extra_row", f"sheet row {row_no} sits inside this page's block but matches no person on it"
        result["anomalies"].append({"type": kind, "row": row_no, "detail": detail})
        result["extra_rows"].append(row_no)

    # Offset changes along the block: rows shifted by an insertion/deletion.
    last_off = None
    for k, j in sorted(seq.items()):
        off = j - k
        if last_off is not None and off != last_off:
            result["anomalies"].append({
                "type": "shift", "page_row": k + 1,
                "detail": f"from page row {k + 1} on, sheet rows are shifted by {off - last_off:+d}"})
        last_off = off

    # Page rows with no partner that DO appear nearby, out of order.
    used = set(pos.values())
    for k in range(n):
        if k in pos:
            continue
        for j in range(max(0, j0 - n), min(m, j1 + n + 1)):
            if j in used:
                continue
            s, nf = sim(k, j)
            if s >= DUP_SIM and nf >= 2:
                row_no = sheet_rows[j][0]
                used.add(j)
                result["anomalies"].append({
                    "type": "reordered", "row": row_no, "page_row": k + 1,
                    "detail": f"page row {k + 1} is on sheet row {row_no}, out of order with its neighbours"})
                if row_no not in result["extra_rows"]:
                    result["extra_rows"].append(row_no)
                break

    # Weak pairs whose sheet row clearly belongs to another person on this page:
    # a repeat of a neighbouring record (duplicate + the real person missing),
    # or records out of order.
    for k, j in matched:
        own = sim(k, j)[0]
        if own >= STRONG_SIM:
            continue
        for k2 in range(n):
            if k2 == k:
                continue
            s2, nf2 = sim(k2, j)
            if nf2 >= 2 and s2 >= max(0.8, own + 0.25):
                row_no = sheet_rows[j][0]
                result["pairs"][k]["strong"] = False
                if k2 in pos and abs(pos[k2] - j) <= 2:
                    result["pairs"][k]["notes"].append(f"sheet row repeats page row {k2 + 1}")
                    result["anomalies"].append({
                        "type": "duplicate_row", "row": row_no,
                        "detail": f"sheet row {row_no} repeats the record on sheet row {sheet_rows[pos[k2]][0]} "
                                  f"(page row {k2 + 1})"})
                    result["anomalies"].append({
                        "type": "missing_row", "page_row": k + 1,
                        "detail": f"page row {k + 1} has no matching sheet row (sheet row {row_no} holds a "
                                  f"repeat instead)"})
                else:
                    result["pairs"][k]["notes"].append(f"sheet row looks like page row {k2 + 1}")
                    result["anomalies"].append({
                        "type": "reordered", "row": row_no, "page_row": k + 1,
                        "detail": f"sheet row {row_no} is aligned with page row {k + 1} but its content "
                                  f"matches page row {k2 + 1} (records reordered?)"})
                break

    # A record found out of order is reported once, as "reordered".
    moved_rows = {a["row"] for a in result["anomalies"] if a["type"] == "reordered" and "row" in a}
    moved_page = {a["page_row"] for a in result["anomalies"] if a["type"] == "reordered" and "page_row" in a}
    result["anomalies"] = [a for a in result["anomalies"] if not (
        (a["type"] == "extra_row" and a.get("row") in moved_rows) or
        (a["type"] == "missing_row" and a.get("page_row") in moved_page and "repeat" not in a["detail"]))]
    return result


def align_strip(strip_rows: list, page_rows: list, lo: int, hi: int, fields: list, kinds: dict, conv: dict) -> dict:
    """Maps rows read from one full-resolution strip to page rows lo..hi
    (0-based, inclusive). Positional when the counts agree, else by content
    within one row of the band. Returns {page_index: strip_index}."""
    expected = hi - lo + 1
    if len(strip_rows) == expected:
        return {lo + i: i for i in range(expected)}
    a, b = max(0, lo - 1), min(len(page_rows) - 1, hi + 1)
    window = page_rows[a:b + 1]
    weights = {f: 1.0 for f in fields}

    def sim(i, w):
        return pair_similarity(strip_rows[i], window[w], fields, weights, kinds, conv)

    _score, path = _local_align(sim, len(strip_rows), len(window))
    out = {}
    for i, w in path:
        if i is None or w is None:
            continue
        k = a + w
        if lo <= k <= hi and sim(i, w)[0] >= 0.5:
            out[k] = i
    return out

