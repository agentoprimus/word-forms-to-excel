"""Compares a workbook with the table it was made from: python3 tests/book.py FILE.xlsx TABLE.json"""
import json, sys, openpyxl
wb = openpyxl.load_workbook(sys.argv[1]); t = json.load(open(sys.argv[2])); a, b = wb.worksheets; bad = n = 0
norm = lambda v: (v or '').replace('\r\n', '\n')[:32767]
for y, row in enumerate([['File', *t['columns']], *t['rows']], 1):
    for x, v in enumerate(row, 1):
        n += 1
        if norm(a.cell(y, x).value) != norm(v):
            bad += 1
            if bad < 6: print(y, x, repr(a.cell(y, x).value)[:200], repr(v)[:200])
for y, p in enumerate(t['problems'], 2):
    if norm(b.cell(y, 1).value) != p['file'] or norm(b.cell(y, 2).value) != p['text']: bad += 1; print('problem', y, b.cell(y, 2).value, p['text'][:200])
print(n, 'cells,', bad, 'wrong; sheets', wb.sheetnames)
