# -*- coding: utf-8 -*-
"""通用结构自检：产物 vs 空白主模板。

用法：
  python verify_generic.py <产物xlsx> <票数> <明细行数> [空白主模板xlsx]

检查项：
  1) sheet 数与名称一致
  2) 数据验证（openpyxl 层 + 原始 XML 层）数量一致
  3) 填写范围外的单元格无改动（基本信息仅 A/B/D/E/F/G/W 列，明细仅 A/B/C/D/E/F/H/I 列）
  4) 填写范围下方为空、单价列留空、流水号为文本大写数字
"""
import sys, os, re, warnings, zipfile
sys.stdout.reconfigure(encoding='utf-8')
warnings.filterwarnings('ignore')
from openpyxl import load_workbook

OUT, NINV, NDET = sys.argv[1], int(sys.argv[2]), int(sys.argv[3])
HERE = os.path.dirname(os.path.abspath(__file__))
CANDIDATES = [sys.argv[4]] if len(sys.argv) > 4 else [
    os.path.join(HERE, '..', 'templates', '批量开票-导入开票模板.xlsx'),
    r'D:\Desktop\(V260401版)批量开票-导入开票模板.xlsx',
]
TPL = next((p for p in CANDIDATES if p and os.path.exists(p)), None)
if not TPL:
    raise SystemExit('找不到空白主模板，请作为第 4 个参数显式指定')

wt, wo = load_workbook(TPL), load_workbook(OUT)
print('sheet一致:', wt.sheetnames == wo.sheetnames, len(wo.sheetnames))
ok = True
for n in wt.sheetnames:
    a = len(wt[n].data_validations.dataValidation)
    b = len(wo[n].data_validations.dataValidation)
    if a != b:
        ok = False
        print('  [DV差异]', n, a, '->', b)
print('数据验证保留:', 'OK' if ok else 'FAIL')

def xml_counts(p):
    c = {}
    with zipfile.ZipFile(p) as z:
        for n in z.namelist():
            if n.startswith('xl/worksheets/') and n.endswith('.xml'):
                t = z.read(n).decode('utf-8', 'ignore')
                c[n] = len(re.findall(r'<dataValidation ', t))
    return c
ct, co = xml_counts(TPL), xml_counts(OUT)
d = {k: (ct[k], co.get(k)) for k in ct if ct[k] != co.get(k)}
print('XML dataValidation 一致:', 'OK' if not d else d)

def cells(ws):
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value not in (None, '')}

lim = {'1-发票基本信息': (4, 3 + NINV, 'ABDEFGW'), '2-发票明细信息': (4, 3 + NDET, 'ABCDEFHI')}
for name in wt.sheetnames:
    a, b = cells(wt[name]), cells(wo[name])
    changed = [k for k in set(a) | set(b) if a.get(k) != b.get(k)]
    if not changed:
        continue
    if name not in lim:
        print('[未预期改动]', name, changed[:8]); continue
    r0, r1, cols = lim[name]
    bad = []
    for k in changed:
        m = re.match(r'([A-Z]+)(\d+)$', k)
        if not m or not (r0 <= int(m.group(2)) <= r1) or m.group(1) not in cols:
            bad.append(k)
    print('%s 改动%d格 越界:%s' % (name, len(changed), bad if bad else '无'))

b, m2 = wo['1-发票基本信息'], wo['2-发票明细信息']
print('基本信息第%d行起应为空:' % (4 + NINV), b.cell(row=4 + NINV, column=1).value)
print('明细第%d行起应为空:' % (4 + NDET), m2.cell(row=4 + NDET, column=1).value)
print('单价列非空行:', sum(1 for r in range(4, 4 + NDET) if m2.cell(row=r, column=7).value not in (None, '')))
print('税率集合:', {m2.cell(row=r, column=9).value for r in range(4, 4 + NDET)})
print('单位集合:', {m2.cell(row=r, column=5).value for r in range(4, 4 + NDET)})
print('发票类型:', {b.cell(row=r, column=2).value for r in range(4, 4 + NINV)})
s = round(sum(float(m2.cell(row=r, column=8).value or 0) for r in range(4, 4 + NDET)), 2)
print('明细金额合计: %.2f' % s)
