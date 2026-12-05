"""分析 run-tests.js 的結果，並與上次存的基準比對。
用法：
  py -3.12 analyze.py                 # 列出有狀況的報價單＋與基準的差異
  py -3.12 analyze.py --save-baseline # 把這次結果存成新基準（確認沒問題後再存）
"""
import json, re, sys, os, shutil, openpyxl
sys.stdout.reconfigure(encoding='utf-8')
D = os.path.dirname(os.path.abspath(__file__))
res = json.load(open(os.path.join(D, 'out', 'results.json'), encoding='utf-8'))
ROWS = [15, 17, 19, 21, 23, 25, 27, 29]

def num(s):
    s = re.sub(r'[^\d.\-]', '', s or '')
    try: return float(s) if s else 0.0
    except: return 0.0

out = []
for i, r in enumerate(res, 1):
    items = r.get('items') or []
    flags = []
    if r.get('error'): flags.append('執行錯誤:' + r['error'])
    if not items: flags.append('解析不到品項')
    s = sum(round(num(it['qty']) * num(it['price'])) for it in items)
    total = num(r.get('totalText'))
    if items and total and abs(s - total) > 0.5: flags.append(f'品項合計{s:,.0f}≠報價總額{total:,.0f}')
    if items and not total: flags.append('抓不到報價總額')
    for it in items:
        if num(it['qty']) == 0: flags.append(f'數量空白:{it["name"][:15]}')
        if num(it['price']) == 0: flags.append(f'單價空白:{it["name"][:15]}')
        if len(it['name']) < 2: flags.append('品名過短')
    if len(items) > 8: flags.append(f'超過8筆({len(items)})')
    if r.get('vendor') in ('', '-'): flags.append('抓不到廠商')
    if r.get('errors'): flags.append('主控台錯誤:' + '; '.join(r['errors'])[:80])
    # Excel 檢查
    x = r.get('xlsx')
    ws = None
    if x and os.path.exists(x):
        try:
            ws = openpyxl.load_workbook(x)['預算內']
        except Exception as ex:
            flags.append('Excel檔案損壞:' + str(ex)[:60])
    if ws is not None:
        for k, it in enumerate(items[:8]):
            row = ROWS[k]
            a, c, e = ws[f'A{row}'].value, ws[f'C{row}'].value, ws[f'E{row}'].value
            if (a or '') != it['name'] or num(str(c)) != num(it['qty']) or num(str(e)) != num(it['price']):
                flags.append(f'Excel第{row}列不一致')
        if ws['B4'].value != '材料及用品費' or ws['B5'].value != '321辦公(事務)用品': flags.append('Excel科目錯')
        if not str(ws['I15'].value or '').startswith('測試'): flags.append('Excel用途錯')
    out.append({'n': i, 'file': r['file'], 'items': len(items), 'sum': s, 'total': total,
                'vendor': r.get('vendor'), 'sec': r.get('sec'), 'flags': flags,
                'detail': items})

json.dump(out, open(os.path.join(D, 'out', 'analysis.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
ok = [o for o in out if not o['flags']]
print(f'總數 {len(out)}，完全正確 {len(ok)}，有狀況 {len(out)-len(ok)}')
for o in out:
    if o['flags']: print(f"#{o['n']:02d} {o['file']} | {' / '.join(o['flags'])}")

# ===== 與基準比對（找出改版後「變好」或「變壞」的報價單）=====
base_path = os.path.join(D, 'out', 'baseline.json')
cur_path = os.path.join(D, 'out', 'results.json')
if '--save-baseline' in sys.argv:
    shutil.copyfile(cur_path, base_path)
    print()
    print('已把本次結果存成基準：' + base_path)
elif os.path.exists(base_path):
    def key(r): return [(i['name'], i['qty'], i['price']) for i in (r.get('items') or [])]
    old = {r['file']: r for r in json.load(open(base_path, encoding='utf-8'))}
    diffs = [r for r in res if r['file'] in old and (key(r) != key(old[r['file']]) or r.get('totalText') != old[r['file']].get('totalText'))]
    print()
    print(f'與基準相比有變化：{len(diffs)} 份')
    for r in diffs:
        o = old[r['file']]
        print(f"### {r['file']}")
        print(f"  基準: 總額={o.get('totalText')} {key(o)}")
        print(f"  本次: 總額={r.get('totalText')} {key(r)}")
else:
    print()
    print('（尚無基準；確認結果沒問題後執行 analyze.py --save-baseline）')
