"""Test harness for the Production Plan workbook.

Run:  RECALC_SCRIPT=/path/to/recalc.py python tools/tests/run_tests.py [scenario-filter ...]

Builds the workbook from JSON test data (generator --data), recalculates it in
LibreOffice, then checks every calculated output against an independent Python
reference implementation of the rules.
"""
import datetime as dt
import json
import math
import os
import re
import subprocess
import sys
import zipfile
from collections import Counter

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
GEN = os.path.join(HERE, "..", "build_production_plan.py")
# A script that recalculates an .xlsx in LibreOffice and prints a JSON summary with "total_errors".
RECALC = os.environ.get("RECALC_SCRIPT", "recalc.py")
OUT = os.environ.get("TEST_OUT", os.path.join(HERE, "out"))
# PLAN_LANG=ar builds the Arabic workbook; expected texts are then translated with the same dictionary.
LANG = os.environ.get("PLAN_LANG", "en")
if LANG == "ar":
    sys.path.insert(0, os.path.join(HERE, ".."))
    from i18n_ar_text import SHEETS as _SHEETS, TRANSLATIONS as _TR

    def TR(s):
        return _TR.get(s, s) if isinstance(s, str) else s

    def SH(s):
        return _SHEETS[s]
else:
    def TR(s):
        return s

    def SH(s):
        return s
FOOTNOTE = ("Var. = % complete minus % of time elapsed (percentage points). Deadline counts from the status "
            "date to the baseline end.")
os.makedirs(OUT, exist_ok=True)

STATUSES = ["Not Started", "In Progress", "In Review", "Rework", "On Hold", "Completed", "Cancelled"]
ACTIVE = {"In Progress", "In Review", "Rework", "On Hold"}
PRIOS = ["Critical", "High", "Medium", "Low"]
PHASES = ["Initiation", "Pre-Production", "Production", "Post-Production", "Review & QA", "Delivery", "Closed"]
HEALTH_ORDER = ["Delayed", "At Risk", "On Track", "Not Started", "Completed", "Cancelled"]
GANTT_HEALTH = {"On Track", "At Risk", "Delayed", "Not Started", "Completed", "Cancelled"}
WEEKEND = {"Sat-Sun": (5, 6), "Fri-Sat": (4, 5), "Thu-Fri": (3, 4)}
WEEK_START = {"Sat-Sun": 0, "Fri-Sat": 6, "Thu-Fri": 5}  # python weekday of first work day
P0, P1, M0, M1, R0, R1, T0, T1 = 7, 66, 7, 106, 7, 56, 7, 31
TL0, WEEKS, G0 = 13, 52, 8
EPOCH = dt.date(1899, 12, 30)


def D(v):
    """Cell value -> date (or None)."""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)):
        return EPOCH + dt.timedelta(days=int(round(v)))
    return v


def blank(v):
    return v is None or v == ""


def _json_default(o):
    if isinstance(o, (dt.date, dt.datetime)):
        return o.isoformat()
    raise TypeError(o)


# --------------------------------------------------------------------------- build
def build(name, data):
    jp = os.path.join(OUT, name + ".json")
    xp = os.path.join(OUT, name + ".xlsx")
    with open(jp, "w") as fh:
        json.dump(data, fh, default=_json_default)
    cmd = [sys.executable, GEN, xp, "--data", jp] + (["--lang", "ar"] if LANG == "ar" else [])
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode:
        raise RuntimeError(r.stderr[-2000:])
    return xp, recalc(xp)


def recalc(xp):
    r = subprocess.run([sys.executable, RECALC, xp, "120"], capture_output=True, text=True)
    out = r.stdout[r.stdout.index("{"):]
    return json.loads(out)


# --------------------------------------------------------------------------- reference model
def networkdays(a, b, weekend, hols):
    n, d = 0, a
    while d <= b:
        if d.weekday() not in WEEKEND[weekend] and d not in hols:
            n += 1
        d += dt.timedelta(1)
    return n


def ref_project(p, SD, cfg, hols, phase_first="Initiation", phase_last="Closed"):
    nm, prog, typ, lead, prio, phase, status, start, end, fc, pct, note = p[:12]
    ovr = p[12] if len(p) > 12 else None
    st = status or ""
    pv = pct or 0
    out = {"name": nm}
    out["dur"] = (end - start).days + 1 if start and end else None
    if start and end:
        out["planned"] = 0 if SD < start else (1 if SD >= end else ((SD - start).days + 1) / ((end - start).days + 1))
    else:
        out["planned"] = None
    pl = out["planned"]
    out["var"] = None if pl is None else pv - pl
    out["spi"] = None if (pl is None or pl == 0) else pv / pl
    out["slip"] = (fc - end).days if (end and fc) else None
    closed = st in ("Completed", "Cancelled")
    out["deadline"] = (end - SD).days if (end and not closed) else None
    tgt = fc or end
    if closed or not tgt:
        out["wdl"] = None
    else:
        out["wdl"] = 0 if tgt < SD else networkdays(SD, tgt, cfg["weekend"], hols)
    var = round(out["var"] or 0, 4)
    if st == "Completed":
        h = "Completed"
    elif st == "Cancelled":
        h = "Cancelled"
    elif ovr:
        h = ovr
    elif end and SD > end:
        h = "Delayed"
    elif start and SD < start and st in ("Not Started", ""):
        h = "Not Started"
    elif not end:
        h = "At Risk" if st in ("Rework", "On Hold") else "On Track"
    elif var <= -cfg["red"]:
        h = "Delayed"
    elif var <= -cfg["amber"] or st in ("Rework", "On Hold") or (out["slip"] or 0) > 0:
        h = "At Risk"
    else:
        h = "On Track"
    out["health"] = h
    iss = []
    if not lead: iss.append("No lead")
    if not prio: iss.append("No priority")
    if not st: iss.append("No status")
    if not start: iss.append("No start date")
    if not end: iss.append("No end date")
    if start and end and end < start: iss.append("End before start")
    if start and fc and fc < start: iss.append("Forecast/actual end before start")
    if pv >= 1 and st != "Completed": iss.append("100% but not Completed")
    if st == "Completed" and pv < 1: iss.append("Completed below 100%")
    if st == "Not Started" and pv > 0: iss.append("Not Started but progress above 0%")
    if st == "Completed" and not fc: iss.append("Completed without actual end date")
    if st == "Completed" and fc and fc > SD: iss.append("Actual end after status date")
    ph = phase or ""
    if ph and ph == phase_last and st and st not in ("Completed", "Cancelled"):
        iss.append("Closed phase but status open")
    if st == "Completed" and ph and phase_last and ph != phase_last: iss.append("Completed but phase not Closed")
    if st == "Not Started" and ph and phase_first and ph != phase_first: iss.append("Not Started but phase under way")
    out["check"] = ", ".join(iss) if iss else "OK"
    out.update(status=st, lead=TR(lead) or "", prio=prio or "", start=start, end=end, fc=fc, pct=pv, note=note)
    out["active"] = st in ACTIVE
    out["open"] = st not in ("Completed", "Cancelled")
    out["L"] = max(0, out["dur"] or 0)
    return out


def month_add(d, m):
    y, mo = d.year + (d.month - 1 + m) // 12, (d.month - 1 + m) % 12 + 1
    return dt.date(y, mo, 1)


def ref_all(data):
    cfg = data["settings"]
    SD = cfg["status_date"] or dt.date.today()
    hols = {h[1] for h in data.get("holidays", [])}
    phases = [x for x in (data["phases"] if "phases" in data else PHASES) if x not in (None, "")]
    pf, pl = (phases[0], phases[-1]) if phases else ("", "")
    rows = []  # (row index 1..60, ref) for non-empty project rows
    for i, p in enumerate(data["projects"]):
        if p and p[0]:
            rows.append((i + 1, ref_project(p, SD, cfg, hols, pf, pl)))
    R = {"SD": SD, "rows": rows}
    refs = [x for _, x in rows]
    R["total"] = len(refs)
    R["active"] = sum(x["active"] for x in refs)
    R["completed"] = sum(x["status"] == "Completed" for x in refs)
    R["not_started"] = sum(x["status"] == "Not Started" for x in refs)
    R["open"] = sum(x["open"] for x in refs)
    act_dated = [x for x in refs if x["active"] and x["planned"] is not None]
    R["avg_prog"] = (sum(x["pct"] for x in act_dated) / len(act_dated)) if act_dated else "-"
    R["avg_planned"] = (sum(x["planned"] for x in act_dated) / len(act_dated)) if act_dated else None
    ev = sum(x["pct"] * x["L"] for x in act_dated)
    pv = sum(x["planned"] * x["L"] for x in act_dated)
    R["spi"] = ev / pv if pv else "-"
    hc = Counter(x["health"] for x in refs)
    R["health_counts"] = hc
    R["status_counts"] = Counter(x["status"] for x in refs)
    R["due_window"] = sum(1 for x in refs if x["deadline"] is not None and 0 <= x["deadline"] <= cfg["lookahead"])
    # pipeline
    opn = [x for x in refs if x["open"]]
    pipe = [sum(1 for x in opn if x["end"] and x["end"] < SD)]
    edges = []
    for m in range(5):
        frm = SD if m == 0 else month_add(SD, m)
        to = month_add(SD, m + 1) - dt.timedelta(1)
        edges.append((frm, to))
        pipe.append(sum(1 for x in opn if x["end"] and frm <= x["end"] <= to))
    pipe.append(sum(1 for x in opn if x["end"] and x["end"] > edges[-1][1]))
    pipe.append(sum(1 for x in opn if not x["end"]))
    R["pipeline"] = pipe
    R["pipe_edges"] = edges
    # team
    team = []
    for t in data["team"]:
        nm, role, cap = t
        lo = TR(nm).lower()
        e = sum(1 for x in refs if x["lead"].lower() == lo and x["active"])
        f = sum(1 for x in refs if x["lead"].lower() == lo and x["prio"] in ("Critical", "High") and x["open"])
        g = sum(1 for x in refs if x["lead"].lower() == lo and x["health"] in ("At Risk", "Delayed"))
        h = e / cap if cap else None
        stt = None if h is None else ("Over-allocated" if h > 1 else ("At capacity" if h == 1 else "Available"))
        team.append((nm, e, f, g, h, stt))
    R["team"] = team
    R["no_lead_active"] = sum(1 for x in refs if x["active"] and not x["lead"])
    # milestones
    ms = []
    for m in data["milestones"]:
        proj, name, planned, actual = m[0], m[1], m[2], m[3]
        if not proj or not name:
            ms.append(("", None)); continue
        if actual:
            s = "Achieved" if (not planned or actual <= planned) else "Achieved late"
        elif not planned:
            s = "No date"
        elif planned < SD:
            s = "Overdue"
        elif planned <= SD + dt.timedelta(cfg["lookahead"]):
            s = "Due soon"
        else:
            s = "Upcoming"
        if not planned:
            v = None
        elif actual:
            v = (actual - planned).days
        elif SD > planned:
            v = (SD - planned).days
        else:
            v = None
        ms.append((s, v))
    R["ms"] = ms
    # risks
    rk = []
    for i, r in enumerate(data["risks"]):
        typ, proj, desc, P, I = r[0], r[1], r[2], r[3], r[4]
        status = r[8]
        sc = P * I if (desc and P and I) else None
        rating = None if sc is None else ("High" if sc >= 15 else ("Medium" if sc >= 8 else "Low"))
        rk.append(dict(i=i + 1, type=typ, proj=proj, desc=desc, score=sc, rating=rating, status=status))
    R["risks"] = rk
    R["open_issues"] = sum(1 for r in rk if r["type"] == "Issue" and r["status"] != "Closed")
    R["open_risks"] = sum(1 for r in rk if r["type"] == "Risk" and r["status"] != "Closed")
    R["open_risks_high"] = sum(1 for r in rk if r["type"] == "Risk" and r["status"] != "Closed" and r["rating"] == "High")
    top = sorted([r for r in rk if r["score"] is not None and r["status"] != "Closed"], key=lambda r: (-r["score"], r["i"]))
    R["top_risks"] = top[:6]
    # dashboard table order
    hr = lambda h: HEALTH_ORDER.index(h) + 1 if h in HEALTH_ORDER else 7
    pr = lambda p: PRIOS.index(p) + 1 if p in PRIOS else 5
    ek = lambda e: (e - EPOCH).days - 40000 if e else 99999
    R["dash_order"] = [x["name"] for _, x in sorted(rows, key=lambda t: (hr(t[1]["health"]), pr(t[1]["prio"]),
                                                                          ek(t[1]["end"]), t[0]))]
    # gantt order
    R["gantt_order"] = [x["name"] for _, x in sorted(rows, key=lambda t: ((t[1]["start"] - EPOCH).days - 40000
                                                                          if t[1]["start"] else 99999, t[0]))]
    # look-ahead events
    win_end = SD + dt.timedelta(cfg["lookahead"])
    evs = []
    for idx, x in rows:
        if x["start"] and x["status"] in ("Not Started", "") and SD <= x["start"] <= win_end:
            evs.append((x["start"], idx, "Kick-off", x["name"]))
    for idx, x in rows:
        if x["end"] and x["open"] and SD <= x["end"] <= win_end:
            evs.append((x["end"], 60 + idx, "Delivery", x["name"]))
    for i, m in enumerate(data["milestones"]):
        if m[0] and m[1] and m[2] and not m[3] and SD <= m[2] <= win_end:
            evs.append((m[2], 120 + i + 1, "Milestone", m[0]))
    evs.sort()
    R["events"] = evs[:6]
    return R


# --------------------------------------------------------------------------- checks
class Checker:
    def __init__(self, label):
        self.label, self.n, self.fails = label, 0, []

    def eq(self, what, got, exp, tol=1e-9):
        self.n += 1
        ok = False
        if isinstance(exp, float) or isinstance(got, float):
            try:
                ok = abs(float(got) - float(exp)) <= tol
            except (TypeError, ValueError):
                ok = False
        else:
            ok = got == exp
        if not ok:
            self.fails.append(f"{what}: got {got!r}, expected {exp!r}")
        return ok

    def true(self, what, cond):
        self.n += 1
        if not cond:
            self.fails.append(what)

    def report(self):
        status = "PASS" if not self.fails else "FAIL"
        print(f"[{status}] {self.label}: {self.n - len(self.fails)}/{self.n} checks")
        for f in self.fails[:60]:
            print("     -", f)
        if len(self.fails) > 25:
            print(f"     ... {len(self.fails) - 25} more")
        return not self.fails


def anchors(ws, row, c1=2, c2=54):
    """Values of the visible cells of a dashboard row (merged anchors / single cells), left to right."""
    merged = {}
    for mr in ws.merged_cells.ranges:
        if mr.min_row <= row <= mr.max_row:
            merged[(mr.min_row, mr.min_col)] = mr
    vals, c = [], c1
    while c <= c2:
        mr = None
        for (r0, col0), m in merged.items():
            if m.min_col <= c <= m.max_col:
                mr = m
                break
        if mr:
            vals.append(ws.cell(mr.min_row, mr.min_col).value)
            c = mr.max_col + 1
        else:
            vals.append(ws.cell(row, c).value)
            c += 1
    return vals


def dash_layout(path):
    """Find the rows of the dashboard tables from the formula workbook."""
    wb = openpyxl.load_workbook(path)
    ws = wb[SH("Dashboard")]
    tab, la = [], []
    for r in range(1, 120):
        f1 = ws.cell(r, 57).value
        f2 = ws.cell(r, 58).value
        if isinstance(f1, str) and "SMALL(" in f1 and "!$I$" in f1:
            tab.append(r)
        if isinstance(f2, str) and "SMALL(" in f2 and "!$Y$" in f2:
            la.append(r)
    note = tab[-1] + 1 if tab else None  # footnote row directly below the table
    return tab, la, note


def check_workbook(label, data, path, res, extra=None):
    C = Checker(label)
    C.eq("recalc errors", res.get("total_errors"), 0)
    if res.get("total_errors"):
        C.fails.append(str(res.get("error_summary"))[:600])
    R = ref_all(data)
    SD = R["SD"]
    wb = openpyxl.load_workbook(path, data_only=True)
    S, P, Cc, Db, Tm, Ms, Rk, Tl = (wb[SH(n)] for n in ("Settings", "Projects", "Calc", "Dashboard", "Team",
                                                     "Milestones", "Risks & Issues", "Timeline"))
    C.eq("effective status date", D(S["C10"].value), SD)
    # --- Projects calculated columns
    refmap = dict(R["rows"])
    for i in range(60):
        r = P0 + i
        x = refmap.get(i + 1)
        if not x:
            for col in range(16, 25):
                C.true(f"Projects row {r} col {col} should be blank", blank(P.cell(r, col).value))
            continue
        nm = x["name"]
        g = lambda c: P.cell(r, c).value
        C.eq(f"{nm} duration", g(16) if not blank(g(16)) else None, x["dur"])
        C.eq(f"{nm} planned%", g(17) if not blank(g(17)) else None, x["planned"], 1e-9) if x["planned"] is not None \
            else C.true(f"{nm} planned% blank", blank(g(17)))
        if x["var"] is None:
            C.true(f"{nm} variance blank", blank(g(18)))
        else:
            C.eq(f"{nm} variance", g(18), x["var"], 1e-9)
        if x["spi"] is None:
            C.true(f"{nm} SPI blank (got {g(19)!r})", blank(g(19)))
        else:
            C.eq(f"{nm} SPI", g(19), x["spi"], 1e-9)
        C.eq(f"{nm} slip", None if blank(g(20)) else int(g(20)), x["slip"])
        C.eq(f"{nm} deadline", None if blank(g(21)) else int(g(21)), x["deadline"])
        C.eq(f"{nm} workdays left", None if blank(g(22)) else int(g(22)), x["wdl"])
        C.eq(f"{nm} health", g(23), TR(x["health"]))
        exp_chk = TR("OK") if x["check"] == "OK" else "".join(TR(i + ", ") for i in x["check"].split(", "))[:-2]
        C.eq(f"{nm} data check", g(24), exp_chk)
    # --- KPIs
    kv = lambda row, k: Db.cell(row, 2 + 9 * k).value
    C.eq("KPI total", kv(9, 0), R["total"])
    C.eq("KPI active", kv(9, 1), R["active"])
    C.eq("KPI completed", kv(9, 2), R["completed"])
    if R["total"]:
        C.eq("KPI completed caption", kv(11, 2), f"{round(R['completed'] / R['total'] * 100 + 1e-9):.0f}" + TR("% of all projects"))
    C.eq("KPI not started", kv(9, 3), R["not_started"])
    C.eq("KPI avg progress", kv(9, 4), R["avg_prog"], 1e-9)
    if R["avg_planned"] is not None:
        C.eq("KPI avg planned caption", kv(11, 4),
             TR("vs ") + f"{math.floor(R['avg_planned'] * 100 + 0.5)}" + TR("% planned to date"))
    else:
        C.eq("KPI avg planned caption", kv(11, 4), TR("no dated active projects"))
    C.eq("KPI SPI", kv(9, 5), R["spi"], 1e-9)
    for k, h in enumerate(["On Track", "At Risk", "Delayed"]):
        C.eq(f"KPI {h}", kv(14, k), R["health_counts"].get(h, 0))
        if R["open"]:
            exp = f"{math.floor(R['health_counts'].get(h, 0) / R['open'] * 100 + 0.5)}" + TR("% of open projects")
            C.eq(f"KPI {h} caption", kv(16, k), exp)
    C.eq("KPI due in window", kv(14, 3), R["due_window"])
    C.eq("KPI due label", kv(13, 3), TR("DUE IN NEXT ") + str(data['settings']['lookahead']) + TR(" DAYS"))
    C.eq("KPI open issues", kv(14, 4), R["open_issues"])
    C.eq("KPI open risks", kv(14, 5), R["open_risks"])
    C.eq("KPI open risks caption", kv(16, 5), f"{R['open_risks_high']}" + TR(" rated High"))
    # --- chart sources
    for i, h in enumerate(["On Track", "At Risk", "Delayed", "Not Started", "Completed"]):
        C.eq(f"doughnut {h}", Cc.cell(7 + i, 28).value, R["health_counts"].get(h, 0))
    for i, s in enumerate(STATUSES):
        C.eq(f"status bar {s}", Cc.cell(16 + i, 28).value, R["status_counts"].get(s, 0))
    labels = [Cc.cell(26 + i, 27).value for i in range(8)]
    for i, v in enumerate(R["pipeline"]):
        C.eq(f"pipeline bucket {labels[i]!r}", Cc.cell(26 + i, 28).value, v)
    C.eq("pipeline sums to open projects", sum(Cc.cell(26 + i, 28).value for i in range(8)), R["open"])
    mon = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    for m, (frm, to) in enumerate(R["pipe_edges"]):
        C.eq(f"pipeline from {m}", D(Cc.cell(27 + m, 29).value), frm)
        C.eq(f"pipeline to {m}", D(Cc.cell(27 + m, 30).value), to)
        C.true(f"pipeline label {m} {labels[m + 1]!r} starts with {mon[frm.month - 1]}",
               str(labels[m + 1]).startswith(TR(mon[frm.month - 1])))
    # --- team
    for j, (nm, e, f, g, h, stt) in enumerate(R["team"]):
        r = T0 + j
        C.eq(f"team {nm} active", Tm.cell(r, 5).value, e)
        C.eq(f"team {nm} crit/high", Tm.cell(r, 6).value, f)
        C.eq(f"team {nm} at risk/delayed", Tm.cell(r, 7).value, g)
        C.eq(f"team {nm} load", Tm.cell(r, 8).value, h, 1e-9)
        C.eq(f"team {nm} status", Tm.cell(r, 9).value, TR(stt))
    C.eq("team active without lead", Tm.cell(T1 + 2, 5).value, R["no_lead_active"])
    # --- milestones
    for j, (s, v) in enumerate(R["ms"]):
        r = M0 + j
        got_s = Ms.cell(r, 8).value
        C.eq(f"milestone row {r} status", None if blank(got_s) else got_s, TR(s) or None)
        got_v = Ms.cell(r, 9).value
        C.eq(f"milestone row {r} variance", None if blank(got_v) else int(got_v), v)
    # --- risks
    for rr in R["risks"]:
        r = R0 + rr["i"] - 1
        sc = Rk.cell(r, 13).value
        C.eq(f"risk {rr['i']} score", None if blank(sc) else sc, rr["score"])
        rt = Rk.cell(r, 14).value
        C.eq(f"risk {rr['i']} rating", None if blank(rt) else rt, TR(rr["rating"]))
    # --- dashboard tables
    tab, la, note = dash_layout(path)
    C.eq("dashboard table rows", len(tab), 15)
    exp_tab = R["dash_order"][:15]
    for k, r in enumerate(tab):
        vals = [v for v in anchors(Db, r)]
        got = vals[1] if len(vals) > 1 else None
        if k < len(exp_tab):
            C.eq(f"dashboard table rank {k + 1}", got, TR(exp_tab[k]))
            x = next(x for _, x in R["rows"] if x["name"] == exp_tab[k])
            C.eq(f"dashboard rank {k + 1} health", vals[11], TR(x["health"]))
            C.eq(f"dashboard rank {k + 1} lead", vals[2], x["lead"] or TR("Unassigned"))
        else:
            C.true(f"dashboard table row {k + 1} blank (got {got!r})", blank(got))
    nt = Db.cell(note, 2).value if note else None
    if R["total"] > 15:
        C.eq("dashboard 'showing N of M' note", nt, TR("Showing the 15 most critical of ") + str(R['total'])
             + TR(" projects - full list on the Projects sheet."))
    else:
        C.eq("dashboard footnote is the legend", nt, TR(FOOTNOTE))
    # look-ahead
    for j, r in enumerate(la):
        vals = anchors(Db, r, 2, 27)
        vals = [v for v in vals if v is not None or True][:4]
        if j < len(R["events"]):
            d_, _, typ, proj = R["events"][j]
            C.eq(f"look-ahead {j + 1} date", D(vals[0]), d_)
            C.eq(f"look-ahead {j + 1} type", vals[1], TR(typ))
            C.eq(f"look-ahead {j + 1} project", vals[2], TR(proj))
        elif j == 0:
            C.eq("look-ahead empty message", vals[2], TR("Nothing scheduled in this window."))
    # top risks
    for j, r in enumerate(la):
        vals = anchors(Db, r, 29, 54)
        vals = [v for v in vals][:4]
        if j < len(R["top_risks"]):
            t = R["top_risks"][j]
            C.eq(f"top risk {j + 1} rating", vals[0], TR(t["rating"]))
            C.eq(f"top risk {j + 1} desc", vals[3], TR(t["desc"]))
        elif j == 0:
            C.eq("top risks empty message", vals[2], TR("No open risks or issues."))
    # data-check line
    dq = Db["B6"].value
    if R["total"] == 0:
        C.eq("data check line (empty)", dq, TR("Data check: no projects yet - add them on the Projects sheet."))
    else:
        nfix = sum(1 for _, x in R["rows"] if x["check"] != "OK")
        exp = (TR("Data check: all projects have complete and consistent data.") if nfix == 0 else
               TR("Data check: ") + str(nfix) + TR(" project(s) to fix - see the Data Check column on the Projects sheet."))
        C.eq("data check line", dq, exp)
    # --- timeline
    check_gantt(C, data, R, wb)
    if extra:
        extra(C, data, R, wb, path)
    ok = C.report()
    return ok, C


def check_gantt(C, data, R, wb):
    Tl, S = wb[SH("Timeline")], wb[SH("Settings")]
    SD = R["SD"]
    cfg = data["settings"]
    gs = D(S["C13"].value)
    ws_day = WEEK_START[cfg["weekend"]]
    C.eq("timeline start weekday", gs.weekday(), ws_day)
    starts = [x["start"] for _, x in R["rows"] if x["start"]]
    if cfg.get("timeline_start"):
        t = cfg["timeline_start"]
        C.true(f"timeline start {gs} within the week of {t}", gs <= t < gs + dt.timedelta(7))
    elif starts:
        anchor = max(min(starts), SD - dt.timedelta(182))
        C.true(f"timeline start {gs} within week of anchor {anchor}", gs <= anchor < gs + dt.timedelta(7))
    else:
        C.true(f"timeline start {gs} within week of status date", gs <= SD < gs + dt.timedelta(7))
    weeks = [D(Tl.cell(7, TL0 + k).value) for k in range(WEEKS)]
    C.eq("week header 1", weeks[0], gs)
    C.true("week headers step 7 days", all((weeks[k + 1] - weeks[k]).days == 7 for k in range(WEEKS - 1)))
    # order
    exp = R["gantt_order"]
    for k in range(60):
        r = G0 + k
        got = Tl.cell(r, 3).value
        if k < len(exp):
            C.eq(f"gantt row {k + 1}", got, TR(exp[k]))
        else:
            C.true(f"gantt row {k + 1} blank (got {got!r})", blank(got))
    by_name = {x["name"]: x for _, x in R["rows"]}
    ms_by_proj = {}
    for m in data["milestones"]:
        if m[0] and m[1] and m[2]:
            ms_by_proj.setdefault(TR(m[0]).lower(), []).append(m[2])
    for k, nm in enumerate(exp):
        r = G0 + k
        x = by_name[nm]
        E, F_ = D(Tl.cell(r, 5).value), D(Tl.cell(r, 6).value)
        H = Tl.cell(r, 8).value
        C.eq(f"gantt {nm} start", E, x["start"])
        C.eq(f"gantt {nm} end", F_, x["end"])
        C.eq(f"gantt {nm} health", H, TR(x["health"]))
        gh = {TR(h) for h in GANTT_HEALTH}
        # diamonds
        dia = {k2 for k2 in range(WEEKS) if Tl.cell(r, TL0 + k2).value == "◆"}
        exp_d = {k2 for k2 in range(WEEKS) for md in ms_by_proj.get(TR(nm).lower(), [])
                 if weeks[k2] <= md < weeks[k2] + dt.timedelta(7)}
        C.eq(f"gantt {nm} milestone diamonds", sorted(dia), sorted(exp_d))
        if not x["start"]:
            continue
        # emulate the conditional formatting from the cell values
        I_, J_, K_ = Tl.cell(r, 9).value, Tl.cell(r, 10).value, Tl.cell(r, 11).value
        I_, K_ = D(I_), D(K_)
        if isinstance(J_, dt.datetime):
            Jf = (J_ - dt.datetime(1899, 12, 30)).total_seconds() / 86400
        elif isinstance(J_, (int, float)):
            Jf = J_
        else:
            Jf = (D(J_) - EPOCH).days
        cls = []
        for w in weeks:
            ws_ = (w - EPOCH).days
            inbar = E is not None and w <= I_ and w + dt.timedelta(6) >= E
            if inbar and w > K_:
                cls.append("hatch")
            elif inbar and H in gh and (max(ws_, (E - EPOCH).days) + min(ws_ + 6, (I_ - EPOCH).days)) / 2 < Jf:
                cls.append("done")
            elif inbar and H in gh:
                cls.append("remain")
            else:
                cls.append(None)
        # independent expectations
        base_end = max(x["end"], x["start"]) if x["end"] else max(x["start"], SD)
        bar_end = max(base_end, x["fc"] or base_end)
        if x["health"] in ("Delayed", "At Risk", "On Track") and base_end < SD:
            bar_end = max(bar_end, SD)
        exp_bar = [w <= bar_end and w + dt.timedelta(6) >= x["start"] for w in weeks]
        C.eq(f"gantt {nm} bar weeks", [c is not None for c in cls], exp_bar)
        exp_hatch = [eb and w > base_end for eb, w in zip(exp_bar, weeks)]
        C.eq(f"gantt {nm} hatched weeks", [c == "hatch" for c in cls], exp_hatch)
        done = sum(1 for c in cls if c == "done")
        seq = [c for c in cls if c in ("done", "remain")]
        C.true(f"gantt {nm} done part is one block at the start of the bar {seq}",
               seq == sorted(seq, key=lambda c: c != "done"))
        span = [c for c, w in zip(cls, weeks) if c is not None and w <= base_end]
        if x["pct"] <= 0:
            C.eq(f"gantt {nm} no done weeks at 0%", done, 0)
        elif x["pct"] >= 1:
            C.eq(f"gantt {nm} all weeks done at 100%", sum(1 for c in cls if c == "remain"), 0)
        elif x["end"] and x["end"] >= x["start"] and gs <= x["start"]:
            prog_date = x["start"] + dt.timedelta(days=x["pct"] * ((x["end"] - x["start"]).days + 1))
            exp_done = sum(1 for w in weeks if w + dt.timedelta(days=3) < prog_date
                           and w <= x["end"] and w + dt.timedelta(6) >= x["start"])
            C.true(f"gantt {nm} done weeks {done} ~ {exp_done} (pct {x['pct']})", abs(done - exp_done) <= 1)
