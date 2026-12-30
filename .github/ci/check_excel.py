import sys
from openpyxl import load_workbook

wb = load_workbook(sys.argv[1])
assert wb.sheetnames == ["Summary", "SOLO_PXX", "UYSAX_PXX", "UYSAX_PXX_1", "O'Neil file", "BAD_PXX"], wb.sheetnames
s = wb["Summary"]
rows = [[c.value for c in r] for r in s.iter_rows()]
for r in rows:
    print(r)
assert rows[0] == ["그룹", "그룹 내 파일 수", "원본 파일명", "시트명", "추출 항목 수", "상태"]
assert [r[0] for r in rows[1:]] == ["Group 1", "Group 1", "Group 2", "Group 3", "-"]
assert rows[1][1] == 2 and rows[1][4] == 3000 and rows[1][5] == "성공"
assert rows[5][5] == "cannot open"
for i in range(2, 7):
    c = s.cell(i, 4)
    assert c.hyperlink.location == "'" + c.value.replace("'", "''") + "'!A1", c.hyperlink.location
for ws in wb:
    assert ws.auto_filter.ref and ws["A1"].font.b and ws["A1"].fill.fgColor.rgb, ws.title
    print(ws.title, ws.auto_filter.ref, {k: round(d.width, 1) for k, d in ws.column_dimensions.items()})
d = wb["UYSAX_PXX"]
assert [c.value for c in d[1]] == ["카테고리", "패밀리명", "타입명", "배치개수"]
got = [d.cell(i, 3).value for i in range(2, 9)]
assert got == ["=T0", "0123", "TRUE", "2020-01-01", "'q", "1/2", "100%"], got
assert d["D2"].value == 0 and d["D3"].value == 1
assert d.max_row == 3001

e = load_workbook(sys.argv[1] + ".empty.xlsx")
assert e.sheetnames == ["Summary"] and e["Summary"].max_row == 1 and e["Summary"]["F1"].value == "상태"
print("empty: OK")
f = load_workbook(sys.argv[1] + ".failed.xlsx")
assert len(f.sheetnames) == 61 and f["Summary"].max_row == 61
for i, r in enumerate(f["Summary"].iter_rows(min_row=2)):
    assert r[0].value == "-" and r[5].value == f"error {i}" == f[r[3].value]["B2"].value
    assert r[3].hyperlink.location == f"'{r[3].value}'!A1"
print("all failed x60: OK")
a = load_workbook(sys.argv[1] + ".aborted.xlsx")
assert a.sheetnames == ["Summary", "DONE_PXX"]
u = [[c.value for c in r] for r in a["Summary"].iter_rows(min_row=3)]
assert [r[2] for r in u] == ["left1", "left2"] and all(r[5].startswith("미처리") and r[3] is None for r in u), u
print("aborted: OK")
print("EXCEL TEST OK")
