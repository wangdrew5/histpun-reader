#!/usr/bin/env python3
"""Stand-in for the `claude` CLI in the Checker tests (copied onto PATH as
`claude`). It never contacts Claude: it answers each Checker pass from a
fixture describing what the register "really" says.

Environment:
  CHECKER_FAKE_FIXTURE  JSON: {"pages": {stem: {"page_number", "rows": [{field: spec}]}},
                               "fail": [{"pass", "stem", "mode": "rate_limit"|"error", "times"}]}
                        spec: "text"  or  {"value", "raw", "ditto", "legibility", "alternatives",
                                           "p1": {...}, "p2": {...}, "adj": {...}}
  CHECKER_FAKE_LOG      every call is appended here as one JSON line
  CHECKER_FAKE_STATE    counts used by "times"
  CHECKER_FAKE_PYPATH   path to add for importing checker.normalize
"""
import json
import os
import re
import sys

sys.path.insert(0, os.environ["CHECKER_FAKE_PYPATH"])
sys.path.insert(0, os.path.join(os.environ["CHECKER_FAKE_PYPATH"], "scripts"))
from checker.normalize import MATCHING, compare  # noqa: E402

KINDS = {"name": "name", "age": "age", "time_of_conviction": "date", "when_received": "date", "offence": "offence"}

args = sys.argv[1:]
prompt = args[args.index("-p") + 1]
fx = json.load(open(os.environ["CHECKER_FAKE_FIXTURE"]))
kind = re.search(r"CHECKER PASS (\w+)", prompt).group(1)
paths = re.findall(r"(/\S+?\.jpg)", prompt)
stem = os.path.basename(paths[0]).split("_")[0]


def log(extra=None):
    with open(os.environ["CHECKER_FAKE_LOG"], "a") as f:
        f.write(json.dumps({"pass": kind, "stem": stem, "model": args[args.index("--model") + 1]
                            if "--model" in args else None, **(extra or {})}) + "\n")


if fx.get("auth_error"):
    log({"failed": "auth"})
    print(json.dumps({"type": "result", "is_error": True,
                      "result": "Failed to authenticate: OAuth session expired and could not be refreshed"}))
    sys.exit(1)

state_path = os.environ["CHECKER_FAKE_STATE"]
state = json.load(open(state_path)) if os.path.exists(state_path) else {}
for i, rule in enumerate(fx.get("fail", [])):
    if rule["pass"] == kind and rule["stem"] == stem and state.get(str(i), 0) < rule.get("times", 1):
        state[str(i)] = state.get(str(i), 0) + 1
        json.dump(state, open(state_path, "w"))
        log({"failed": rule["mode"]})
        if rule["mode"] == "rate_limit":
            print(json.dumps({"type": "result", "is_error": True,
                              "result": "You've hit your session limit · resets 8pm"}))
            sys.exit(1)
        print("simulated crash", file=sys.stderr)
        sys.exit(1)
log()

page = fx["pages"][stem]


def spec(row, field):
    s = page["rows"][row][field]
    return {"value": s} if isinstance(s, str) else s


def cell(row, field, which):
    s = spec(row, field)
    s = {**s, **s.get(which, {})}
    value = s.get("value", "")
    leg = s.get("legibility", "blank" if value == "" and not s.get("ditto") else "clear")
    return {"raw": s.get("raw", value), "value": value, "ditto": bool(s.get("ditto")), "legibility": leg,
            "alternatives": s.get("alternatives", []), "note": s.get("note", "")}


def emit(structured):
    print(json.dumps({"type": "result", "is_error": False, "structured_output": structured, "total_cost_usd": 0}))


n = len(page["rows"])
if kind == "page":
    schema = json.loads(args[args.index("--json-schema") + 1])
    fields = [f for f in schema["properties"]["rows"]["items"]["properties"]
              if f not in ("row_number", "y_top", "y_bottom", "anchor")]
    cols = [{"field": f, "x_left": 0.05 + 0.1 * i, "x_right": 0.14 + 0.1 * i} for i, f in enumerate(fields)]
    rows = []
    for k in range(n):
        r = {"row_number": k + 1, "y_top": 0.1 + 0.04 * k, "y_bottom": 0.14 + 0.04 * k, "anchor": str(7000 + k)}
        r.update({f: cell(k, f, "p1") for f in fields})
        rows.append(r)
    emit({"page_number": page.get("page_number", {"value": "", "legibility": "illegible"}),
          "columns": cols, "rows": rows})
elif kind == "strips":
    rows = []
    for m in re.finditer(r'- strip "(\w+)": (\S+)\n  fields: ([^\n]+)', prompt):
        sid, path, fields = m.group(1), m.group(2), [f.strip() for f in m.group(3).split(",")]
        lo, hi = map(int, re.search(r"_strip_r(\d+)-(\d+)_", path).groups())
        drop = page.get("strip_drop_rows", [])
        pos = 0
        for k in range(lo - 1, hi):
            if k + 1 in drop:
                continue
            pos += 1
            rows.append({"strip_id": sid, "position": pos,
                         "cells": [{"field": f, **cell(k, f, "p2")} for f in fields]})
    emit({"rows": rows})
elif kind == "adjudicate":
    rows = []
    for m in re.finditer(r'- target "(\w+)": (\S+)\n(.*?)(?=\n- target |\n\nTranscription conventions|\Z)',
                         prompt, re.S):
        tid, path, body = m.group(1), m.group(2), m.group(3)
        k, field = re.search(r"_adj_r(\d+)_(.+)_[0-9a-f]{10}\.jpg$", path).groups()
        k = int(k) - 1
        s = spec(k, field)
        truth = {**s, **s.get("adj", {})}
        t = truth.get("value", "")
        cands = re.findall(r'^    ([A-Z]): (?:"(.*)"|\(empty cell\))$', body, re.M)
        verdicts = []
        for label, text in cands:
            forced = truth.get("verdicts", {}).get(text)
            if forced:
                v = forced
            elif text == "" or t == "":
                v = "consistent" if text == t else "inconsistent"
            else:
                v = "consistent" if compare(KINDS.get(field, "text"), text, t) in MATCHING else "inconsistent"
            verdicts.append({"label": label, "verdict": v, "evidence": f"fake: register says {t!r}"})
        if truth.get("adj_drop_verdicts"):        # a reply that leaves this target's verdicts out
            verdicts = verdicts[:1]
        rows.append({"target_id": tid, "transcription": t, "legibility": truth.get("adj_legibility", "clear"),
                     "candidates": verdicts, "note": ""})
    emit({"rows": rows})
