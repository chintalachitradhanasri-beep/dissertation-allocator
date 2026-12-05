import json, allocate
from openpyxl import load_workbook
def test_matches_workbook_reference():
    out, summ, issues = allocate.run(open("sample_input.xlsx", "rb").read())
    ws = load_workbook(__import__("io").BytesIO(out))["Allocation"]
    got = [(r[1], r[7]) for r in ws.iter_rows(min_row=2, values_only=True)]
    ref = json.load(open("reference_allocation.json"))
    assert [list(g) for g in got] == ref
    assert summ["Unallocated"] == 4 and not issues
def test_capacity_never_exceeded():
    p, s, _ = allocate.read_input(open("sample_input.xlsx", "rb").read())
    rows, used = allocate.allocate(p, s)
    assert all(used[k] <= p[k]["cap"] for k in p)
def test_bad_input_reported():
    from openpyxl import load_workbook as lw; import io
    wb = lw("sample_input.xlsx"); ws = wb["Students"]
    ws["D2"] = "P99"; ws["C3"] = "n/a"
    b = io.BytesIO(); wb.save(b)
    _, _, issues = allocate.run(b.getvalue())
    kinds = {i[2] for i in issues}
    assert "Check choice code" in kinds and "Check average" in kinds
