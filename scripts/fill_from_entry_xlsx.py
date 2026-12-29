# -*- coding: utf-8 -*-
"""把「开票信息录入表格」（xlsx）解析后写入广东电子税务局批量开票模板。

支持三种明细表头（按表头名定位列位，列顺序可变）：
  品名 | 数量 | 单价 | 合计
  品名 | 数量 | 单位 | 单价 | 合计
  品名 | 规格型号 | 单位 | 数量 | 单价 | 合计

用法：
  python fill_from_entry_xlsx.py <资料xlsx> <输出xlsx> <发票类型> [空白主模板xlsx]

  发票类型：普通发票 / 增值税专用发票
  空白主模板省略时，依次尝试 <本脚本目录>/../templates/批量开票-导入开票模板.xlsx
  以及 D:\\Desktop\\(V260401版)批量开票-导入开票模板.xlsx
"""
import sys, os, shutil, datetime, re
from collections import defaultdict
sys.stdout.reconfigure(encoding='utf-8')
from openpyxl import load_workbook

SRC_DATA, OUT, INV_TYPE = sys.argv[1], sys.argv[2], sys.argv[3]
CODE = '1070601130000000000'
DEFAULT_UNIT = '箱'
EPOCH = datetime.date(1899, 12, 30)

HERE = os.path.dirname(os.path.abspath(__file__))
CANDIDATES = [sys.argv[4]] if len(sys.argv) > 4 else [
    os.path.join(HERE, '..', 'templates', '批量开票-导入开票模板.xlsx'),
    r'D:\Desktop\(V260401版)批量开票-导入开票模板.xlsx',
]
SRC_TPL = next((p for p in CANDIDATES if p and os.path.exists(p)), None)
if not SRC_TPL:
    raise SystemExit('找不到空白主模板，请作为第 4 个参数显式指定：\n  ' + '\n  '.join(CANDIDATES))

ws = load_workbook(SRC_DATA, data_only=True)[load_workbook(SRC_DATA).sheetnames[0]]
rows = [[ws.cell(row=r, column=c).value for c in range(1, 8)] for r in range(1, ws.max_row + 1)]

blocks, cur, idx = [], None, None
for r in rows:
    a = r[0]
    a_s = str(a).strip() if a is not None else ''
    if a_s.startswith('发票流水号'):
        cur = {'no': str(r[1]).strip(), 'details': [], 'memo': None, 'sa': None, 'gong': None}
        blocks.append(cur); idx = None; continue
    if cur is None or a_s in ('', 'None'):
        continue
    if a_s.startswith('是否为自然人'):
        cur['natural'] = str(r[1]).strip()
    elif a_s.startswith('购买方名称'):
        cur['buyer'] = str(r[1]).strip()
    elif a_s.startswith('购买方税号'):
        cur['tin'] = '' if r[1] is None else str(r[1]).strip()
    elif a_s.startswith('税点'):
        v = r[1]
        cur['rate'] = float(str(v).replace('%', '')) if isinstance(v, str) else float(v)
    elif a_s.startswith('货物明细'):
        # 按表头名定位列位；r[1] 对应工作表 B 列（第 2 列）
        idx = {}
        for i, name in enumerate(r[1:], start=2):
            name = str(name).strip() if name is not None else ''
            name = {'规格/型号': '规格型号', '型号': '规格型号', '规格': '规格型号'}.get(name, name)
            if name in ('规格型号', '单位', '数量', '单价', '合计'):
                idx[name] = i
        if not idx:
            raise SystemExit('发票 %s 的「货物明细」表头为空/无法识别（应为 规格型号|单位|数量|单价|合计 等）：%r' % (cur['no'], r))
        if '数量' not in idx:
            raise SystemExit('发票 %s 表头未找到「数量」列：%r' % (cur['no'], r))
        if '合计' not in idx and '单价' not in idx:
            raise SystemExit('发票 %s 表头缺少「合计」列（且没有「单价」列可推算金额）：%r' % (cur['no'], r))
        if '合计' not in idx:
            print('  ! 发票 %s 表头无「合计」列，金额将按 数量×单价 补齐' % cur['no'])
    elif a_s.startswith('共'):
        for v in r[1:]:
            if isinstance(v, (int, float)):
                cur['gong'] = float(v); break
        if cur['gong'] is None:
            m = re.search(r'[：:]\s*([\d.]+)', a_s)
            cur['gong'] = float(m.group(1)) if m else None
    elif a_s.startswith('备注'):
        cur['memo'] = r[1]
    elif a_s.startswith('发票栏备注'):
        cur['sa'] = None if r[1] is None else str(r[1]).strip()
    else:
        if idx is None:
            raise SystemExit('明细行前未识别到「货物明细」表头：%r' % r)
        def pick(key):
            i = idx.get(key)
            if i is None:
                return ''
            v = r[i - 1]
            return '' if v is None else (str(v).strip() if isinstance(v, str) else v)
        d = {'name': a_s, 'spec': pick('规格型号'), 'unit': pick('单位'),
             'qty': pick('数量'), 'price': pick('单价'), 'amt': pick('合计')}
        if d['qty'] == '' or d['qty'] is None:
            raise SystemExit('发票 %s 明细「%s」缺数量' % (cur['no'], a_s))
        if d['amt'] == '' or d['amt'] is None:      # 合计缺失时按 数量×单价 兜底
            d['amt'] = round(float(d['qty']) * float(d['price']), 2)
            print('  ! %s 明细「%s」缺合计，按 数量×单价=%s 补齐' % (cur['no'], d['name'], d['amt']))
        cur['details'].append(d)

def to_date(v):
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return EPOCH + datetime.timedelta(days=int(v))
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    return None

notes = []
for b in blocks:
    # 名称：去首尾空格；半角括号→全角
    raw = b.get('buyer', '')
    nb = raw.strip().replace('(', '（').replace(')', '）')
    if nb != raw:
        notes.append('%s 名称规整：%s → %s' % (b['no'], raw, nb))
    # 「个人-姓名」「个人姓名」→ 自然人，只留姓名
    if nb.startswith('个人-') or nb.startswith('个人－') or (nb.startswith('个人') and len(nb) > 2):
        name = re.sub(r'^个人[-－]?', '', nb).strip()
        b['natural'] = '是'
        b['tin'] = ''
        notes.append('%s 自然人名称：%s → %s（税号留空）' % (b['no'], nb, name))
        nb = name
    b['buyer'] = nb
    # 备注：日期序列号转换；，、+；等统一为空格
    memo = b['memo']
    if b['sa']:
        b['memo_text'] = b['sa']
    elif memo is None or str(memo).strip() == '':
        b['memo_text'] = ''
    else:
        d = to_date(memo)
        if d:
            b['memo_text'] = '%d月%d日' % (d.month, d.day)
            notes.append('%s 备注日期序列号 %s → %s' % (b['no'], memo, b['memo_text']))
        else:
            s = str(memo).strip().replace('＋', '+').replace('+', ' ')
            s = re.sub(r'[，,;；、]', ' ', s)
            # 附注类文字（二维码交付等）不入备注，单独提示
            extra = [x for x in s.split() if '二维码' in x or '交付' in x]
            if extra:
                s = ' '.join(x for x in s.split() if x not in extra)
                notes.append('%s（%s）备注附注不入模板：%s（如需请手动加）' % (
                    b['no'], b.get('buyer', '')[:12], ' '.join(extra)))
            s = re.sub(r'(\d{4})-(\d{1,2})-(\d{1,2})', lambda m: '%d月%d日' % (int(m.group(2)), int(m.group(3))), s)
            parts = []
            for p in s.split():
                if p and p[-1] != '日' and '月' in p:
                    p += '日'
                parts.append(p)
            b['memo_text'] = ' '.join(parts)
            if b['memo_text'] != str(memo).strip():
                notes.append('%s 备注规整：%s → %s' % (b['no'], memo, b['memo_text']))
    # 金额两位
    for dd in b['details']:
        raw_amt = float(dd['amt'])
        dd['amt2'] = round(raw_amt + 1e-9, 2)
        if abs(raw_amt - dd['amt2']) > 1e-9:
            notes.append('%s 金额 %s → %.2f（保留两位）' % (b['no'], raw_amt, dd['amt2']))
    b['sum2'] = round(sum(dd['amt2'] for dd in b['details']), 2)
    if b['gong'] is not None and abs(b['sum2'] - b['gong']) > 0.005:
        notes.append('%s 明细合计 %.2f ≠ 资料「共」%.2f（以明细为准，请核对资料）' % (b['no'], b['sum2'], b['gong']))

blocks.sort(key=lambda x: x['no'])

# 重复流水号：后出现的一张改为下一个未占用号
seen, used = set(), {b['no'] for b in blocks}
for b in blocks:
    if b['no'] in seen:
        n = 1
        while '%03d' % n in used:
            n += 1
        new = '%03d' % n
        notes.append('重复流水号 %s（%s）→ 改为 %s' % (b['no'], b.get('buyer', '')[:14], new))
        b['no'] = new
        used.add(new)
    seen.add(b['no'])
blocks.sort(key=lambda x: x['no'])

shutil.copyfile(SRC_TPL, OUT)
wb = load_workbook(OUT)
w1, w2 = wb['1-发票基本信息'], wb['2-发票明细信息']
r1 = r2 = 4
grand = 0.0
for b in blocks:
    w1.cell(row=r1, column=1, value=b['no']).number_format = '@'
    w1.cell(row=r1, column=2, value=INV_TYPE)
    w1.cell(row=r1, column=4, value='是')
    w1.cell(row=r1, column=5, value='否' if b.get('natural', '否') == '否' else '是')
    w1.cell(row=r1, column=6, value=b['buyer'])
    if b.get('tin'):
        w1.cell(row=r1, column=7, value=b['tin'])
    if b['memo_text']:
        w1.cell(row=r1, column=23, value=b['memo_text'])
    r1 += 1
    for d in b['details']:
        w2.cell(row=r2, column=1, value=b['no']).number_format = '@'
        w2.cell(row=r2, column=2, value=d['name'])
        w2.cell(row=r2, column=3, value=CODE)
        if d['spec']:
            w2.cell(row=r2, column=4, value=d['spec'])
        w2.cell(row=r2, column=5, value=d['unit'] or DEFAULT_UNIT)
        w2.cell(row=r2, column=6, value=d['qty'])
        w2.cell(row=r2, column=8, value=d['amt2']).number_format = '0.00'
        w2.cell(row=r2, column=9, value=b.get('rate'))
        r2 += 1
        grand += d['amt2']
wb.save(OUT)

print('saved:', OUT)
print('票数:', len(blocks), '明细行数:', r2 - 4, '价税合计: %.2f' % grand)
print('\n[票级核对]')
for b in blocks:
    print(' %s 明细%d行 合计%.2f 共%s 税点%s 单位%s | %s | 备注:%s' % (
        b['no'], len(b['details']), b['sum2'], b['gong'], b.get('rate'),
        ','.join(sorted({str(d['unit'] or DEFAULT_UNIT) for d in b['details']})),
        b['buyer'][:30], b['memo_text']))
print('\n[处理说明]')
for n in notes:
    print(' ', n)
if not notes:
    print('  无')

# ---------- 批内查重与校验 ----------
def _num(v):
    try:
        return round(float(v), 4)
    except Exception:
        return str(v)

def _dates(s):
    return re.findall(r'\d{1,2}月\d{1,2}日', s or '')

checks = []

# 1) 同购买方 / 同税号多张票
by_buyer, by_tin = defaultdict(list), defaultdict(list)
for b in blocks:
    by_buyer[b['buyer'].strip()].append(b)
    if b.get('tin'):
        by_tin[b['tin'].strip().upper()].append(b)
for buyer, bs in by_buyer.items():
    if len(bs) > 1:
        checks.append('同买方多张票：「%s」共%d张 → %s' % (buyer, len(bs), '、'.join(x['no'] for x in bs)))
for tin, bs in by_tin.items():
    if len({x['buyer'].strip() for x in bs}) > 1:
        checks.append('同税号对应多个名称：%s → %s' % (tin, '；'.join('%s=%s' % (x['no'], x['buyer']) for x in bs)))

# 2) 整票重复（购买方 + 明细完全一致）
sig_full = defaultdict(list)
for b in blocks:
    sig = (b['buyer'].strip(), tuple((str(d['name']), str(d['spec']), str(d['unit']),
                                       _num(d['qty']), _num(d['price']), d['amt2']) for d in b['details']))
    sig_full[sig].append(b['no'])
for sig, nos in sig_full.items():
    if len(nos) > 1:
        checks.append('【疑似重复】整票重复：%s 明细完全相同 → %s' % (sig[0], '、'.join(nos)))

# 3) 同买方同金额
sig_amt = defaultdict(list)
for b in blocks:
    sig_amt[(b['buyer'].strip(), b['sum2'])].append(b['no'])
for (buyer, amt), nos in sig_amt.items():
    if len(nos) > 1:
        checks.append('【疑似重复】同买方同金额：%s 合计 %.2f → %s' % (buyer, amt, '、'.join(nos)))

# 4) 单票内重复明细行
for b in blocks:
    seen = defaultdict(list)
    for i, d in enumerate(b['details'], 1):
        seen[(str(d['name']), str(d['spec']), str(d['unit']),
              _num(d['qty']), _num(d['price']), d['amt2'])].append(i)
    for k, rows in seen.items():
        if len(rows) > 1:
            checks.append('【疑似重复】单票内重复明细：%s 第%s行完全相同（%s %s %s×%s=%.2f）' % (
                b['no'], '、'.join(map(str, rows)), k[0], k[2], k[3], k[4], k[5]))

# 5) 数量×单价≠合计
for b in blocks:
    for i, d in enumerate(b['details'], 1):
        try:
            q, p, a = float(d['qty']), float(d['price']), float(d['amt2'])
        except Exception:
            continue
        if abs(q * p - a) > 0.011:
            checks.append('数量×单价≠合计：%s 第%d行 %s：%s×%s=%.2f，票面 %.2f（差 %.2f）' % (
                b['no'], i, d['name'], d['qty'], d['price'], q * p, a, abs(q * p - a)))

# 6) 税号格式
for b in blocks:
    t = (b.get('tin') or '').strip()
    if b.get('natural') == '是':
        if t:
            checks.append('自然人税号应为空：%s（%s）税号=%s' % (b['no'], b['buyer'], t))
    else:
        if not t:
            checks.append('企业缺税号：%s（%s）' % (b['no'], b['buyer']))
        elif not re.fullmatch(r'[0-9A-Z]{15}|[0-9A-Z]{18}', t.upper()):
            checks.append('税号格式异常：%s（%s）税号=%s（长度%d，应为15或18位字母数字）' % (b['no'], b['buyer'], t, len(t)))

# 7) 同买方多张票的备注日期重叠
for buyer, bs in by_buyer.items():
    if len(bs) < 2:
        continue
    dm = {b['no']: set(_dates(b.get('memo_text', ''))) for b in bs}
    nos = [b['no'] for b in bs]
    for i in range(len(nos)):
        for j in range(i + 1, len(nos)):
            common = dm[nos[i]] & dm[nos[j]]
            if common:
                checks.append('同买方日期重叠：%s 与 %s（%s）备注日期重叠：%s' % (
                    nos[i], nos[j], buyer, '、'.join(sorted(common))))

print('\n[查重与校验]')
if checks:
    for c in checks:
        print(' ', c)
else:
    print('  无异常')
