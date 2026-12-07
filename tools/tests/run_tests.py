"""Scenario runner for the Production Plan workbook tests."""
import copy
import datetime as dt
import random
import re
import subprocess
import sys
import zipfile

import openpyxl

sys.path.insert(0, __import__("os").path.dirname(__file__))
from harness import (GEN, OUT, STATUSES, PRIOS, PHASES, LANG, TR, SH, Checker, build, recalc, check_workbook, D,  # noqa: E402
                     blank)

d = dt.date
ONLY = set(sys.argv[1:])


def sample_data():
    """The generator's built-in template data, as a plain dict."""
    src = open(GEN).read()
    head = src.split("# ==========================================================================\nwb = Workbook()")[0]
    ns = {"__name__": "x"}
    argv = sys.argv
    sys.argv = ["x", "/dev/null"]
    try:
        exec(compile(head, GEN, "exec"), ns)
    finally:
        sys.argv = argv
    return dict(settings=dict(ns["SETTINGS"]), team=[list(t) for t in ns["TEAM"]],
                projects=[list(p) for p in ns["PROJECTS"]], milestones=[list(m) for m in ns["MILESTONES"]],
                risks=[list(r) for r in ns["RISKS"]], changes=[list(c) for c in ns["CHANGES"]],
                programs=list(ns["PROGRAMS"]), holidays=[list(h) for h in ns["HOLIDAYS"]])


def proj(name, status, start, end, pct, lead="Team Member 1", prio="High", fc=None, override=None, prog="Program A",
         phase="Production"):
    return [name, prog, "Video Production", lead, prio, phase, status, start, end, fc, pct, "", override]


results = []


def run(label, data, extra=None):
    if ONLY and not any(o in label for o in ONLY):
        return
    xp, res = build(re.sub(r"\W+", "_", label), data)
    ok, C = check_workbook(label, data, xp, res, extra)
    results.append((label, ok, C.n, len(C.fails)))
    return xp


# --------------------------------------------------------------------------- 1. the template itself
base = sample_data()
run("01 template sample data", base)

# --------------------------------------------------------------------------- 2. empty workbook
empty = copy.deepcopy(base)
for k in ("team", "projects", "milestones", "risks", "changes", "programs", "holidays"):
    empty[k] = []
empty["settings"]["status_date"] = d(2027, 3, 15)
run("02 completely empty template", empty)

# --------------------------------------------------------------------------- 3. health rule matrix & boundaries
SD = d(2027, 1, 10)
b = copy.deepcopy(base)
b["settings"].update(status_date=SD, amber=0.10, red=0.20, weekend="Fri-Sat")
s0, e0 = SD - dt.timedelta(9), SD + dt.timedelta(10)  # 20-day project, 50% elapsed
b["projects"] = [
    proj("B01 exactly amber (-10 pts)", "In Progress", s0, e0, 0.40),
    proj("B02 just above amber", "In Progress", s0, e0, 0.41),
    proj("B03 exactly red (-20 pts)", "In Progress", s0, e0, 0.30),
    proj("B04 just above red", "In Progress", s0, e0, 0.31),
    proj("B05 ahead of plan", "In Progress", s0, e0, 0.90),
    proj("B06 rework on plan", "Rework", s0, e0, 0.50),
    proj("B07 on hold on plan", "On Hold", s0, e0, 0.50),
    proj("B08 forecast slip", "In Progress", s0, e0, 0.50, fc=e0 + dt.timedelta(5)),
    proj("B09 forecast early", "In Progress", s0, e0, 0.50, fc=e0 - dt.timedelta(3)),
    proj("B10 past end, open", "In Review", SD - dt.timedelta(40), SD - dt.timedelta(1), 0.95),
    proj("B11 ends on status date", "In Progress", SD - dt.timedelta(30), SD, 0.95),
    proj("B12 starts on status date", "Not Started", SD, SD + dt.timedelta(30), 0),
    proj("B13 future start", "Not Started", SD + dt.timedelta(5), SD + dt.timedelta(60), 0),
    proj("B14 not started but should have", "Not Started", SD - dt.timedelta(20), SD + dt.timedelta(20), 0),
    proj("B15 completed late", "Completed", s0, SD - dt.timedelta(2), 1, fc=SD + dt.timedelta(0)),
    proj("B16 completed below 100", "Completed", s0, e0, 0.8),
    proj("B17 cancelled", "Cancelled", s0, e0, 0.3),
    proj("B18 override on track", "In Progress", s0, e0, 0.10, override="On Track"),
    proj("B19 override delayed", "In Progress", s0, e0, 0.90, override="Delayed"),
    proj("B20 no end date", "In Progress", s0, None, 0.30),
    proj("B21 no end date, rework", "Rework", s0, None, 0.30),
    proj("B22 no start date", "In Progress", None, e0, 0.30),
    proj("B23 no dates at all", "", None, None, 0, lead="", prio=""),
    proj("B24 end before start", "In Progress", e0, s0, 0.5),
    proj("B25 one-day project today", "In Progress", SD, SD, 0.5),
    proj("B26 100% not completed", "In Review", s0, e0, 1.0),
    proj("B27 blank status future", "", SD + dt.timedelta(3), SD + dt.timedelta(40), 0),
    proj("B28 delayed fc past end", "In Progress", SD - dt.timedelta(50), SD - dt.timedelta(5), 0.7,
         fc=SD + dt.timedelta(20)),
    proj("B29 lower-case lead", "In Progress", s0, e0, 0.5, lead="team member 2"),
    proj("B30 unlisted lead", "In Progress", s0, e0, 0.5, lead="Contractor X"),
    # Data Check consistency rules
    proj("B31 forecast before start", "In Progress", s0, e0, 0.5, fc=s0 - dt.timedelta(1)),
    proj("B32 forecast on start day", "In Progress", s0, e0, 0.5, fc=s0),
    proj("B33 not started with progress", "Not Started", SD + dt.timedelta(5), SD + dt.timedelta(60), 0.05,
         phase="Initiation"),
    proj("B34 completed, no actual end", "Completed", s0, e0, 1, phase="Closed"),
    proj("B35 completed on status date", "Completed", s0, SD, 1, fc=SD, phase="Closed"),
    proj("B36 completed after status date", "Completed", s0, SD, 1, fc=SD + dt.timedelta(1), phase="Closed"),
    proj("B37 closed phase, in review", "In Review", s0, e0, 0.9, phase="Closed"),
    proj("B38 closed phase, cancelled", "Cancelled", s0, e0, 0.3, phase="Closed"),
    proj("B39 closed phase, blank status", "", s0, e0, 0.3, phase="Closed"),
    proj("B40 completed in delivery", "Completed", s0, SD - dt.timedelta(1), 1, fc=SD - dt.timedelta(1),
         phase="Delivery"),
    proj("B41 completed, blank phase", "Completed", s0, SD - dt.timedelta(1), 1, fc=SD - dt.timedelta(1), phase=""),
    proj("B42 not started in pre-production", "Not Started", SD + dt.timedelta(5), SD + dt.timedelta(60), 0,
         phase="Pre-Production"),
    proj("B43 not started in initiation", "Not Started", SD + dt.timedelta(5), SD + dt.timedelta(60), 0,
         phase="Initiation"),
    proj("B44 not started, blank phase", "Not Started", SD + dt.timedelta(5), SD + dt.timedelta(60), 0, phase=""),
    proj("B45 cancelled in production", "Cancelled", s0, e0, 0.4),
    proj("B46 everything wrong", "Not Started", e0, s0, 1, lead="", prio="", fc=s0 - dt.timedelta(30),
         phase="Closed"),
]
b["milestones"] = [
    ["B01 exactly amber (-10 pts)", "M early", SD - dt.timedelta(5), SD - dt.timedelta(6), "", ""],
    ["B01 exactly amber (-10 pts)", "M on time", SD - dt.timedelta(5), SD - dt.timedelta(5), "", ""],
    ["B02 just above amber", "M late", SD - dt.timedelta(5), SD - dt.timedelta(1), "", ""],
    ["B03 exactly red (-20 pts)", "M overdue", SD - dt.timedelta(1), None, "", ""],
    ["B04 just above red", "M today", SD, None, "", ""],
    ["B05 ahead of plan", "M window edge", SD + dt.timedelta(30), None, "", ""],
    ["B05 ahead of plan", "M after window", SD + dt.timedelta(31), None, "", ""],
    ["b06 REWORK on plan", "M case-insensitive", SD + dt.timedelta(3), None, "", ""],
    ["B07 on hold on plan", "M no date", None, None, "", ""],
    ["B08 forecast slip", "M achieved no plan", None, SD - dt.timedelta(2), "", ""],
    ["", "orphan milestone", SD, None, "", ""],
]
b["risks"] = [
    ["Risk", "B01", "score 15 high", 3, 5, "", "", None, "Open", None],
    ["Risk", "B02", "score 14 medium", 2, 7, "", "", None, "Open", None],  # invalid impact 7 (no DV in data)
    ["Risk", "B02", "score 8 medium", 2, 4, "", "", None, "Monitoring", None],
    ["Risk", "B03", "score 7 low", 1, 7, "", "", None, "Open", None],
    ["Issue", "B03", "issue closed 25", 5, 5, "", "", None, "Closed", None],
    ["Issue", "B03", "issue open 20", 5, 4, "", "", None, "In Progress", None],
    ["Risk", "B04", "", 5, 5, "", "", None, "Open", None],  # no description -> no score
    ["Risk", "B04", "no impact", 5, None, "", "", None, "Open", None],
    ["Assumption", "B04", "assumption 6", 2, 3, "", "", None, "", None],
    ["Risk", "B05", "high 25", 5, 5, "", "", None, "Open", None],
    ["Risk", "B05", "closed risk", 5, 5, "", "", None, "Closed", None],
]
run("03 health rules & boundaries (Fri-Sat)", b)

# --------------------------------------------------------------------------- 4. randomised full-capacity datasets
NAMES = ["Atlas", "Beacon", "Cobalt", "Delta", "Ember", "Falcon", "Granite", "Harbor", "Iris", "Juniper", "Kestrel",
         "Lumen", "Meridian", "Nova", "Onyx", "Prism", "Quartz", "Raven", "Sierra", "Tundra"]


def random_data(seed, weekend, n_proj=60, n_ms=100, n_rk=50, holidays=True):
    rng = random.Random(seed)
    SD = d(2026, 12, 31) + dt.timedelta(rng.randint(-200, 200))
    data = copy.deepcopy(base)
    data["settings"].update(status_date=SD, weekend=weekend, lookahead=rng.choice([14, 30, 45, 60]),
                            amber=rng.choice([0.05, 0.10, 0.15]), red=rng.choice([0.20, 0.25, 0.30]))
    team = [[f"Person {i + 1}", "Role", rng.randint(1, 5)] for i in range(25)]
    data["team"] = team
    projects = []
    for i in range(n_proj):
        status = rng.choice(STATUSES + ["In Progress"] * 3 + [""])
        start = SD + dt.timedelta(rng.randint(-220, 120)) if rng.random() > 0.06 else None
        if start:
            end = start + dt.timedelta(rng.randint(0, 260)) if rng.random() > 0.08 else None
            if end and rng.random() < 0.03:
                end = start - dt.timedelta(rng.randint(1, 15))
        else:
            end = SD + dt.timedelta(rng.randint(-60, 200)) if rng.random() > 0.4 else None
        fc = None
        if end and rng.random() < 0.3:
            fc = end + dt.timedelta(rng.randint(-15, 70))
        if status == "Completed":
            pct = 1.0 if rng.random() > 0.1 else 0.85
        elif status == "Not Started":
            pct = 0 if rng.random() > 0.1 else 0.05
        else:
            pct = rng.choice([0, 1, round(rng.random(), 2), round(rng.random(), 2), round(rng.random(), 2)])
        lead = rng.choice([t[0] for t in team] + [""] + ["person 3"])
        prio = rng.choice(PRIOS + [""])
        ovr = rng.choice([None] * 10 + ["On Track", "At Risk", "Delayed"])
        # phases: mostly consistent with the status, sometimes contradictory or blank
        phase = rng.choice(PHASES + [""])
        if status == "Completed":
            phase = "Closed" if rng.random() < 0.7 else phase
            if rng.random() < 0.75:
                fc = (end or SD) + dt.timedelta(rng.randint(-20, 10))
        elif status == "Not Started" and rng.random() < 0.7:
            phase = "Initiation"
        projects.append([f"{NAMES[i % 20]} {i + 1:02d}", "Program A", "Video Production", lead, prio, phase,
                         status, start, end, fc, pct, "", ovr])
    data["projects"] = projects
    names = [p[0] for p in projects]
    ms = []
    for i in range(n_ms):
        pl = SD + dt.timedelta(rng.randint(-150, 200)) if rng.random() > 0.05 else None
        ac = (pl or SD) + dt.timedelta(rng.randint(-10, 15)) if rng.random() < 0.35 else None
        ms.append([rng.choice(names + ["Not a project"]), f"Milestone {i + 1}", pl, ac, "", ""])
    data["milestones"] = ms
    rk = []
    for i in range(n_rk):
        rk.append([rng.choice(["Risk", "Issue", "Assumption", "Dependency"]), rng.choice(names),
                   f"Item {i + 1}" if rng.random() > 0.05 else "", rng.randint(1, 5), rng.randint(1, 5), "", "",
                   None, rng.choice(["Open", "In Progress", "Monitoring", "Closed", ""]), None])
    data["risks"] = rk
    if holidays:
        data["holidays"] = [[f"H{i}", SD + dt.timedelta(rng.randint(-10, 120))] for i in range(rng.randint(3, 25))]
    return data


run("04 random 60 projects, Fri-Sat weekend + holidays", random_data(1, "Fri-Sat"))
run("05 random 60 projects, Sat-Sun weekend + holidays", random_data(2, "Sat-Sun"))
run("06 random 60 projects, Thu-Fri weekend + holidays", random_data(3, "Thu-Fri"))
run("07 random 25 projects, no holidays", random_data(4, "Fri-Sat", 25, 40, 20, holidays=False))
run("08 random 9 projects", random_data(5, "Sat-Sun", 9, 12, 5))

# --------------------------------------------------------------------------- 5. settings variations
v = copy.deepcopy(base)
v["settings"].update(status_date=None, lookahead=14, timeline_start=d(2026, 11, 4), amber=0.05, red=0.15,
                     weekend="Sat-Sun")
run("09 blank status date = today, timeline start override, 14-day window", v)

# --------------------------------------------------------------------------- 6. gaps in the project list
g = copy.deepcopy(base)
g["projects"] = [p if i % 3 else None for i, p in enumerate(base["projects"])] + [None, None] + base["projects"][:2]
g["projects"][-2] = list(g["projects"][-2]); g["projects"][-2][0] = "Project Alpha 2"
g["projects"][-1] = list(g["projects"][-1]); g["projects"][-1][0] = "Project Bravo 2"
run("10 blank rows between projects", g)

# --------------------------------------------------------------------------- 6b. renamed phase list with gaps
ph = copy.deepcopy(base)
ph["phases"] = ["", "Brief", "Make", "", "Ship", "Done", ""]
SD = ph["settings"]["status_date"]
ph["projects"] = [
    proj("P01 done & completed", "Completed", SD - dt.timedelta(90), SD - dt.timedelta(10), 1,
         fc=SD - dt.timedelta(10), phase="Done"),
    proj("P02 done but in progress", "In Progress", SD - dt.timedelta(30), SD + dt.timedelta(30), 0.6, phase="Done"),
    proj("P03 completed in ship", "Completed", SD - dt.timedelta(90), SD - dt.timedelta(10), 1,
         fc=SD - dt.timedelta(9), phase="Ship"),
    proj("P04 not started in brief", "Not Started", SD + dt.timedelta(10), SD + dt.timedelta(90), 0, phase="Brief"),
    proj("P05 not started in make", "Not Started", SD + dt.timedelta(10), SD + dt.timedelta(90), 0, phase="Make"),
    proj("P06 old phase name", "Completed", SD - dt.timedelta(90), SD - dt.timedelta(10), 1,
         fc=SD - dt.timedelta(10), phase="Closed"),
]
run("12 renamed phase list with gaps (Data Check phase rules)", ph)


# --------------------------------------------------------------------------- 7. dropdown lists, validation, charts
def list_test():
    label = "11 dropdown lists (gaps, growth) & validation rules"
    if ONLY and not any(o in label for o in ONLY):
        return
    C = Checker(label)
    data = copy.deepcopy(base)
    data["types"] = [f"Type {i}" for i in range(1, 21)]  # full list (20)
    data["projects"] = data["projects"] + [None, None] + [["Late Project", "", "", "", "", "", "In Progress",
                                                         d(2026, 12, 1), d(2027, 1, 30), None, 0.3, ""]]
    xp, res = build("11_lists", data)
    C.eq("recalc errors (base)", res.get("total_errors"), 0)
    wb = openpyxl.load_workbook(xp)
    S, T = wb[SH("Settings")], wb[SH("Team")]
    S["F9"] = None           # gap in Types
    S["G26"] = "Archive"     # Phase added at the very end of the list area (after a gap)
    S["H8"] = None           # gap in Programs
    S["H12"] = 2027          # numeric program name
    T["B8"] = None           # remove Team Member 2 (gap)
    T["B20"] = "New Hire"    # new team member after a gap
    T["C20"], T["D20"] = "Editor", 2
    X = wb.create_sheet("ListTest")
    names = ["List_Type", "List_Phase", "List_Program", "List_Team", "List_Projects"]
    for j, nm in enumerate(names):
        X.cell(1, j + 1, f"=ROWS({nm})")
        for i in range(25):
            X.cell(2 + i, j + 1, f'=IF({i + 1}>ROWS({nm}),"",INDEX({nm},{i + 1}))')
    xp2 = xp.replace(".xlsx", "_edited.xlsx")
    wb.save(xp2)
    res2 = recalc(xp2)
    C.eq("recalc errors (edited)", res2.get("total_errors"), 0)
    w = openpyxl.load_workbook(xp2, data_only=True)["ListTest"]
    got = {nm: [w.cell(2 + i, j + 1).value for i in range(w.cell(1, j + 1).value)] for j, nm in enumerate(names)}
    exp_types = [f"Type {i}" for i in range(1, 21) if i != 3]
    phases = [TR(p) for p in ["Initiation", "Pre-Production", "Production", "Post-Production", "Review & QA",
                              "Delivery", "Closed"]] + ["Archive"]
    C.eq("List_Type skips gap, keeps all 19", got["List_Type"], exp_types)
    C.eq("List_Phase includes item after gap", got["List_Phase"], phases)
    C.eq("List_Program", got["List_Program"], [TR("Program A"), TR("Program C"), 2027])
    C.eq("List_Team", got["List_Team"], [TR(f"Team Member {i}") for i in (1, 3, 4, 5)] + ["New Hire"])
    C.eq("List_Projects (13 + one after a gap)", got["List_Projects"],
         [TR(p[0]) for p in base["projects"]] + ["Late Project"])
    # Data Check phase rules follow the edited list: "Archive" is now the last phase
    w_all = openpyxl.load_workbook(xp2, data_only=True)
    cl, pj = w_all[SH("Calc")], w_all[SH("Projects")]
    C.eq("PhaseFirst after edit", cl["AO7"].value, TR("Initiation"))
    C.eq("PhaseLast after edit", cl["AO8"].value, "Archive")
    for r in range(7, 20):
        nm = pj.cell(r, 3).value
        if nm == TR("Project Foxtrot"):
            C.eq("Foxtrot (Closed, Completed) after Archive added", pj.cell(r, 24).value,
                 TR("Completed but phase not Closed, ")[:-2])
        if nm == TR("Project Lima"):
            C.eq("Lima (Closed, Cancelled) after Archive added", pj.cell(r, 24).value, TR("OK"))

    # ---- data validation rules (parsed from the file and emulated)
    z = zipfile.ZipFile(xp)
    wbx = z.read("xl/workbook.xml").decode()
    sheets = re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"', wbx)
    rels = z.read("xl/_rels/workbook.xml.rels").decode()
    tgt = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="/?(?:xl/)?([^"]+)"', rels))
    tgt.update({k: v for v, k in re.findall(r'Target="/?(?:xl/)?([^"]+)"[^>]*Id="(rId\d+)"', rels)})
    dvs = {}
    import html
    english = {SH(k): k for k in ("Dashboard", "Projects", "Timeline", "Milestones", "Risks & Issues", "Team",
                                  "Change Log", "Settings", "Guide", "Calc")}
    for nm, rid in sheets:
        nm = english[html.unescape(nm)]
        xml = z.read("xl/" + tgt[rid]).decode()
        for m in re.finditer(r"<dataValidation ([^>]*)>(.*?)</dataValidation>", xml, re.S):
            attrs = dict(re.findall(r'(\w+)="([^"]*)"', m.group(1)))
            f1 = re.search(r"<formula1>(.*?)</formula1>", m.group(2))
            f2 = re.search(r"<formula2>(.*?)</formula2>", m.group(2))
            for rng in attrs["sqref"].split():
                dvs.setdefault(nm, []).append(dict(rng=rng, type=attrs.get("type"), op=attrs.get("operator", "between"),
                                                   f1=f1 and html.unescape(f1.group(1)), f2=f2 and f2.group(1),
                                                   stop=attrs.get("showErrorMessage") == "1" and attrs.get("errorStyle", "stop") == "stop",
                                                   blank=attrs.get("allowBlank") == "1"))
    from openpyxl.utils import range_boundaries

    def dv_for(sheet, cell):
        from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
        col, row = coordinate_from_string(cell)
        ci = column_index_from_string(col)
        hits = []
        for v_ in dvs.get(sheet, []):
            c1, r1, c2, r2 = range_boundaries(v_["rng"])
            if c1 <= ci <= c2 and r1 <= row <= r2:
                hits.append(v_)
        return hits

    # coverage: every input column on every data row has exactly one rule
    coverage = {
        "Projects": [("D", 7, 66), ("E", 7, 66), ("F", 7, 66), ("G", 7, 66), ("H", 7, 66), ("I", 7, 66),
                     ("J", 7, 66), ("K", 7, 66), ("L", 7, 66), ("M", 7, 66), ("N", 7, 66)],
        "Milestones": [("B", 7, 106), ("D", 7, 106), ("E", 7, 106), ("F", 7, 106)],
        "Risks & Issues": [("C", 7, 56), ("D", 7, 56), ("F", 7, 56), ("G", 7, 56), ("H", 7, 56), ("J", 7, 56),
                           ("K", 7, 56), ("L", 7, 56)],
        "Team": [("D", 7, 31)],
        "Change Log": [("C", 7, 56), ("D", 7, 56), ("E", 7, 56), ("K", 7, 56), ("L", 7, 56)],
        "Settings": [("C", 9, 9), ("C", 11, 11), ("C", 12, 12), ("C", 14, 14), ("C", 19, 19), ("C", 20, 20),
                     ("K", 7, 36)],
    }
    for sh, cols in coverage.items():
        for col, r1, r2 in cols:
            for r in (r1, (r1 + r2) // 2, r2):
                n = len(dv_for(sh, f"{col}{r}"))
                C.eq(f"{sh}!{col}{r} has one validation rule", n, 1)

    lists = {"List_Type": exp_types, "List_Phase": phases, "List_Program": [TR("Program A"), TR("Program C"), "2027"],
             "List_Team": got["List_Team"], "List_Projects": got["List_Projects"]}

    def accepts(sheet, cell, value):
        hits = dv_for(sheet, cell)
        if not hits:
            return "no rule"
        v_ = hits[0]
        if value is None:
            return v_["blank"] or not v_["stop"]
        if not v_["stop"]:
            return True  # warning/information only - typing is allowed
        t = v_["type"]
        if t == "list":
            items = lists[v_["f1"]] if v_["f1"] in lists else v_["f1"].strip('"').split(",")
            return str(value) in [str(i) for i in items]
        if isinstance(value, str):
            return False
        lo_, hi_ = v_["f1"], v_["f2"]
        conv = lambda f: (dt.date(*map(int, re.findall(r"\d+", f))) - dt.date(1899, 12, 30)).days if "DATE" in f else float(f)
        lo_, hi_ = conv(lo_), conv(hi_)
        num = (value - dt.date(1899, 12, 30)).days if isinstance(value, dt.date) else value
        if t == "whole" and num != int(num):
            return False
        return lo_ <= num <= hi_

    cases = [
        ("Projects", "M10", 0.75, True), ("Projects", "M10", 75, False), ("Projects", "M10", 1, True),
        ("Projects", "M10", -0.1, False), ("Projects", "M10", 0, True),
        ("Projects", "G10", "High", True), ("Projects", "G10", "Urgent", False),
        ("Projects", "I10", "In Progress", True), ("Projects", "I10", "Done", False),
        ("Projects", "N10", "Delayed", True), ("Projects", "N10", "Red", False), ("Projects", "N10", None, True),
        ("Projects", "J10", d(2026, 12, 1), True), ("Projects", "J10", d(2019, 12, 31), False),
        ("Projects", "K10", d(2041, 1, 1), False), ("Projects", "K10", "next week", False),
        ("Projects", "E10", "Type 5", True), ("Projects", "E10", "Podcast", False),
        ("Projects", "H10", "Archive", True), ("Projects", "H10", "Testing", False),
        ("Projects", "F10", "Someone New", True),  # lead: information only, typing allowed
        ("Projects", "D10", "Program Z", True),    # program: information only
        ("Milestones", "B10", "Any project", False), ("Milestones", "B10", "Project Alpha", True), ("Milestones", "D10", d(2027, 2, 1), True),
        ("Milestones", "D10", "soon", False),
        ("Risks & Issues", "F10", 3, True), ("Risks & Issues", "F10", 6, False), ("Risks & Issues", "G10", 0, False),
        ("Risks & Issues", "C10", "Issue", True), ("Risks & Issues", "C10", "Problem", False),
        ("Risks & Issues", "K10", "Closed", True), ("Risks & Issues", "K10", "Done", False),
        ("Team", "D10", 3, True), ("Team", "D10", 0, False), ("Team", "D10", 2.5, False), ("Team", "D10", 21, False),
        ("Change Log", "K10", "Approved", True), ("Change Log", "K10", "Maybe", False),
        ("Settings", "C11", 30, True), ("Settings", "C11", 400, False), ("Settings", "C14", "Sat-Sun", True),
        ("Settings", "C14", "Sun-Mon", False), ("Settings", "C19", 0.1, True), ("Settings", "C19", 10, False),
        ("Settings", "C9", d(2027, 1, 31), True), ("Settings", "C9", None, True),
        ("Settings", "K10", d(2027, 3, 1), True),
    ]
    for sh, cell, val, exp in cases:
        C.eq(f"validation {sh}!{cell} = {val!r} accepted", accepts(sh, cell, TR(val)), exp)

    # ---- chart definitions
    charts = sorted(n for n in z.namelist() if n.startswith("xl/charts/chart"))
    C.eq("number of charts", len(charts), 3)
    refs_all = []
    for n in charts:
        x = z.read(n).decode()
        refs_all.append([html.unescape(f) for f in re.findall(r"<(?:c:)?f>([^<]+)</(?:c:)?f>", x)])
        C.true(f"{n}: data labels not source-linked", 'formatCode="0;;;" sourceLinked="0"' in x)
    flat = sorted(sum(refs_all, []))
    calc = "'" + SH("Calc") + "'!"
    C.true(f"doughnut refs {flat}", calc + "$AA$7:$AA$11" in flat and calc + "$AB$7:$AB$11" in flat)
    C.true("status bar refs", calc + "$AB$16:$AB$22" in flat)
    C.true("pipeline refs include 'Later' and 'No date' (rows 26-33)", calc + "$AB$26:$AB$33" in flat)
    ok = C.report()
    results.append((label, ok, C.n, len(C.fails)))


list_test()

print()
tot = sum(r[2] for r in results)
bad = sum(r[3] for r in results)
print(f"{len(results)} scenarios, {tot} checks, {bad} failures")
