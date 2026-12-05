"""Dissertation project allocation: rank by Semester 1 average, allocate 1st/2nd/3rd choice within project capacity.
Reads the Projects and Students sheets of the allocation workbook. Same rules as the Excel workbook."""
import io
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment

def _s(v):
    return "" if v is None else str(v).strip()

def read_input(data: bytes):
    wb = load_workbook(io.BytesIO(data), data_only=True)
    for name in ("Projects", "Students"):
        if name not in wb.sheetnames:
            raise ValueError(f"The file has no '{name}' sheet. Use the allocation workbook template.")
    projects, issues = {}, []
    for r in wb["Projects"].iter_rows(min_row=2, max_col=5, values_only=True):
        pid = _s(r[0])
        if not pid:
            continue
        try:
            cap = int(r[4])
            if cap < 0: raise ValueError
        except (TypeError, ValueError):
            issues.append(("Project", pid, "Capacity is not a whole number"))
            cap = 0
        if pid in projects:
            issues.append(("Project", pid, "Duplicate project ID"))
        projects[pid] = dict(id=pid, title=_s(r[1]), supervisor=_s(r[2]), area=_s(r[3]), cap=cap)
    students, seen = [], set()
    for i, r in enumerate(wb["Students"].iter_rows(min_row=2, max_col=6, values_only=True)):
        sid = _s(r[0])
        if not sid:
            continue
        choices = [_s(r[3]), _s(r[4]), _s(r[5])]
        avg = r[2] if isinstance(r[2], (int, float)) and not isinstance(r[2], bool) else None
        probs = []
        if avg is None: probs.append("Check average")
        if any(c not in projects for c in choices): probs.append("Check choice code")
        elif len(set(choices)) < 3: probs.append("Duplicate choice")
        if sid in seen: probs.append("Duplicate student ID")
        seen.add(sid)
        for p in probs: issues.append(("Student", sid, p))
        students.append(dict(order=i, id=sid, name=_s(r[1]), avg=avg, choices=choices))
    if not projects: raise ValueError("No projects found on the Projects sheet.")
    if not students: raise ValueError("No students found on the Students sheet.")
    return projects, students, issues

def allocate(projects, students, overrides=None):
    """Serial dictatorship by average (ties: input order). Students without a numeric average are not ranked."""
    ranked = sorted([s for s in students if s["avg"] is not None], key=lambda s: (-s["avg"], s["order"]))
    used = {p: 0 for p in projects}
    rows = []
    for k, s in enumerate(ranked, 1):
        got, which = "UNALLOCATED", "-"
        for n, c in enumerate(s["choices"], 1):
            if c in projects and used[c] < projects[c]["cap"]:
                got, which = c, n
                break
        if got != "UNALLOCATED": used[got] += 1
        rows.append(dict(rank=k, **s, project=got, which=which))
    return rows, used

def build_output(projects, rows, used, issues, students):
    wb = Workbook()
    hf, fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
    def sheet(ws, header, data, widths):
        ws.append(header)
        for c in ws[1]: c.font, c.fill, c.alignment = hf, fill, Alignment(wrap_text=True)
        for d in data: ws.append(d)
        for i, w in enumerate(widths): ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = "A2"
    ws = wb.active; ws.title = "Allocation"
    data = []
    for r in rows:
        p = projects.get(r["project"])
        data.append([r["rank"], r["id"], r["name"], r["avg"], *r["choices"], r["project"],
                     r["which"], p["supervisor"] if p else "", p["area"] if p else ""])
    sheet(ws, ["Rank", "Student ID", "Name", "Semester 1 average", "Choice 1", "Choice 2", "Choice 3",
               "Allocated project", "Choice got", "Supervisor", "Expertise area"], data, [7, 12, 24, 12, 10, 10, 10, 14, 10, 20, 18])
    un = [r for r in rows if r["project"] == "UNALLOCATED"]
    ws = wb.create_sheet("Unallocated")
    sheet(ws, ["Student ID", "Name", "Average", "Choice 1", "Choice 2", "Choice 3"],
          [[r["id"], r["name"], r["avg"], *r["choices"]] for r in un], [12, 24, 10, 10, 10, 10])
    ws = wb.create_sheet("Spare capacity")
    sheet(ws, ["Project ID", "Title", "Supervisor", "Expertise area", "Capacity", "Allocated", "Places left"],
          [[p["id"], p["title"], p["supervisor"], p["area"], p["cap"], used[p["id"]], p["cap"] - used[p["id"]]]
           for p in projects.values() if p["cap"] - used[p["id"]] > 0], [11, 40, 20, 18, 10, 10, 10])
    n = len(rows)
    cnt = lambda k: sum(1 for r in rows if r["which"] == k)
    ws = wb.create_sheet("Summary")
    summ = [("Students ranked", n), ("Total project capacity", sum(p["cap"] for p in projects.values())),
            ("Allocated", n - len(un)), ("Got 1st choice", cnt(1)), ("Got 2nd choice", cnt(2)),
            ("Got 3rd choice", cnt(3)), ("Unallocated", len(un)),
            ("Students not ranked (input problems)", len(students) - n), ("Input issues", len(issues))]
    sheet(ws, ["Measure", "Value"], summ, [40, 10])
    ws = wb.create_sheet("Issues")
    sheet(ws, ["Type", "ID", "Problem"], [list(i) for i in issues] or [["", "", "No issues found"]], [10, 14, 34])
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue(), dict(summ)

def run(data: bytes):
    """Entry point used by the web page and the command line. Returns (xlsx bytes, summary dict, issues list)."""
    projects, students, issues = read_input(data)
    rows, used = allocate(projects, students)
    out, summ = build_output(projects, rows, used, issues, students)
    return out, summ, issues

if __name__ == "__main__":
    import sys
    if len(sys.argv) != 3: sys.exit("Usage: python allocate.py input.xlsx output.xlsx")
    out, summ, issues = run(open(sys.argv[1], "rb").read())
    open(sys.argv[2], "wb").write(out)
    print(summ); print(f"{len(issues)} input issue(s)")
