# 讀 01_資料庫/植栽資料庫.xlsx → 產生 JSON、CSV、00_網頁/種植速查.html
# 用法：改完 Excel 後，在本資料夾執行  python 更新網頁.py
import csv, json
from pathlib import Path
import openpyxl

D = Path(__file__).parent
DB = D / '01_資料庫'
wb = openpyxl.load_workbook(DB / '植栽資料庫.xlsx', data_only=True)

def table(name):
    rows = [[('' if c is None else c) for c in r] for r in wb[name].iter_rows(values_only=True)]
    with open(DB / 'csv' / f'{name}.csv', 'w', newline='', encoding='utf-8-sig') as f:
        csv.writer(f).writerows(rows)
    head = rows[0]
    return [dict(zip(head, r)) for r in rows[1:] if any(r)]

M = [f'{i}月' for i in range(1, 13)]
mon = lambda r: [str(r.pop(m)) for m in M]
table('說明')
groups = [dict(g, months=mon(g)) for g in table('群組')]
items = [dict(v, months=mon(v)) for v in table('品種')]
bags = table('種子袋')
for b in bags:
    b['開袋月份'] = [int(x) for x in str(b['開袋月份']).split(',') if x.strip()]
tasks = {int(str(r['月份']).rstrip('月')): r['本月重點工作'] for r in table('月曆工作重點')}

codes = {g['代碼'] for g in groups}
bad = [v['品種'] for v in items if v['群組代碼'] not in codes] + \
      [v['品種'] for v in items if v['種子袋'] not in {b['袋號'] for b in bags}]
if bad:
    raise SystemExit(f'品種表的群組代碼或種子袋對不上：{bad}')

data = dict(groups=groups, items=items, bags=bags, tasks=tasks)
(DB / '植栽資料庫.json').write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding='utf-8')
html = (D / '00_網頁' / '網頁模板.html').read_text(encoding='utf-8')
(D / '00_網頁' / '種植速查.html').write_text(html.replace('/*DATA*/null', json.dumps(data, ensure_ascii=False)), encoding='utf-8')
print(f'完成：{len(groups)} 群組、{len(items)} 品種、{len(bags)} 袋 → 種植速查.html / JSON / CSV')
