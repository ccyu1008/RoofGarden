# 一次性：從 02_原始參考 兩份 Excel 轉成 01_資料庫/植栽資料庫.xlsx（之後只改主檔）
import re, sys
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
sys.stdout.reconfigure(encoding='utf-8')

D = Path(r'C:/CCYU/Personal/50_生活與家庭/園藝與登山')
SRC = D / '02_原始參考'
M = [f'{i}月' for i in range(1, 13)]
rng = lambda s: [int(float(x)) for x in re.findall(r'\d+(?:\.\d+)?', str(s or ''))[:2]]

# ---- 群組 ----
ws = openpyxl.load_workbook(SRC / '台北屋頂植栽與種子收納總表.xlsx', data_only=True).worksheets[0]
# 代碼: (日照, 水分, 發芽天數參考)
EXTRA = {'A1': ('半日照可', '一般', '3~5'), 'A2': ('半日照可', '一般', '5~10'), 'A3': ('半日照可', '怕濕', '4~7'),
         'A4': ('全日照', '怕濕', '3~5'), 'A5': ('半日照可', '一般', '10~21'), 'B1': ('全日照', '怕濕', '4~7'),
         'C1': ('全日照', '喜濕', '3~7'), 'D1': ('全日照', '一般', '3~5'), 'D2': ('全日照', '怕濕', '4~7'),
         'D3': ('全日照', '一般', '5~10'), 'D4': ('全日照', '一般', '7~14'), 'D5': ('全日照', '一般', '5~10'),
         'E1': ('半日照可', '怕濕', '7~14'), 'E2': ('全日照', '怕濕', '14~28'), 'E3': ('半日照可', '一般', '5~14'),
         'A6': ('全日照', '怕濕', '7~14')}
groups, seeds = [], {}
for r in ws.iter_rows(min_row=4, values_only=True):
    if not r[0] or not str(r[0]).startswith('Box'):
        continue
    code = r[1].split('.')[0]
    t, d = rng(r[5]), rng(r[10])
    groups.append([code, r[1].split('. ', 1)[1], r[2], r[4], t[0], t[1], EXTRA[code][2], d[0], d[1], r[9], r[8],
                   EXTRA[code][0], EXTRA[code][1], r[6], r[7], *[(c or '') for c in r[11:23]]])
    seeds[code] = [s.strip() for s in re.split('、| / ', r[3]) if s.strip()]
# 新增 紅菜頭（使用者提供）
groups.insert(5, ['A6', '紅菜頭(甜菜根)（可與櫻桃蘿蔔同區）', '根莖類(涼季)', '秋～春（9月～隔年3月，10～12月最佳）', 15, 22,
                  EXTRA['A6'][2], 55, 70, '12~15×20 cm（一粒聚合果長2~3株，間拔留1株）', '20~25 cm+', '全日照', '怕濕',
                  '全日照（6hr+，光足塊根才飽滿）', '極疏鬆深厚砂質壤土，忌石塊、忌積水，微鹼性佳',
                  *['涼', '涼', '涼', '', '', '', '', '', '涼', '涼', '涼', '涼']])

# ---- 品種 ----
BAG_G = {'A1': '①', 'A2': '①', 'A3': '②', 'A4': '①', 'A6': '①', 'A5': '①', 'B1': '③', 'C1': '⑤',
         'D1': '④', 'D2': '④', 'D3': '③', 'D4': '④', 'D5': '⑤', 'E1': '⑥', 'E2': '⑥', 'E3': '⑥'}
BAG_KW = [('香芹', '②'), ('巴西里', '②'), ('歐芹', '②'), ('峨蔘', '②'), ('洋甘菊', '②'), ('冰花', '②'),
          ('芹菜', '③'), ('大蔥', '③'), ('羅勒', '⑤'), ('川七', '扦插'), ('地瓜葉', '扦插')]
BAL_G = {'A4': '不適合', 'A6': '不適合', 'C1': '不適合', 'D5': '不適合'}
def bag(code, name):
    return next((b for k, b in BAG_KW if k in name), BAG_G[code])
def balcony(code, txt):
    t = str(txt or '')
    if '全期' in t or '常駐' in t: return '可全期'
    if '不需育苗' in t: return '不適合'
    return BAL_G.get(code, '育苗')
norm = lambda s: re.sub(r'\(.*?\)|（.*?）|種子|\s', '', s)

# 購買規格
ws12 = openpyxl.load_workbook(SRC / '台北屋頂種植計畫表.xlsx', data_only=True)['12 13']
specs = [str(c.value)[4:] for c in ws12['A'] if str(c.value or '').startswith('規格: ')]

rows, covered = [], set()
plan = openpyxl.load_workbook(SRC / '台北屋頂種植計畫表.xlsx', data_only=True)['種植總表']
for r in plan.iter_rows(min_row=2, values_only=True):
    if not r[1]: continue
    core = re.sub(r'種子.*|\d+(\.\d+)?g.*', '', r[1]) or r[1]
    code = next((c for c, ss in seeds.items() if core in '、'.join(ss)), None) or \
           next(c for c, ss in seeds.items() if core[:2] in '、'.join(ss))
    for s in seeds[code]:
        if norm(s) == norm(core) or norm(s).startswith(norm(core)) or norm(core).startswith(norm(s)) and len(norm(s)) > 2:
            covered.add((code, s))
    rows.append([core, code, bag(code, core), balcony(code, r[8]), r[1], r[3], r[4], r[5], r[6], r[7],
                 *[(c or '') for c in r[10:22]], r[22]])
# 群組清單中有、計畫表沒有的品種 → 以群組預設補上（月份依群組）
extra = []
for g in groups:
    code = g[0]
    for s in seeds.get(code, []):
        if (code, s) in covered or s in ('白霧種菠菜', '蕹菜(空心菜-新桃園一號)', 'H-110蒔蘿') \
                or any(norm(x[0]) == norm(s) and x[1] == code for x in rows):
            continue
        spec = min((p for p in specs if norm(p).startswith(norm(s)[:4])), key=lambda p: len(norm(p)), default='')
        extra.append([s, code, bag(code, s), balcony(code, ''), spec, '', '', '', '', '',
                      *['🟢' if c else '' for c in g[-12:]], '（依群組預設，無個別資料）'])
rows += extra
rows.append(['紅菜頭(甜菜根)', 'A6', '①', '不適合', '', '直播（勿移植）', '✔ 常溫泡水4–6hr軟化種皮', '條播，間拔留1株，株距12–15cm',
             '2–3週', '★★', *['🟢🌾', '🟢🌾', '🟡🌾', '', '', '', '', '', '🟢🌾', '🟢🌾', '🟢🌾', '🟢🌾'],
             '高溫易木質化、甜度降；間拔嫩苗與嫩葉可當沙拉或清炒。'])
order = [g[0] for g in groups]
rows.sort(key=lambda x: order.index(x[1]))
print('補上的品種:', [x[0] for x in extra])

# ---- 種子袋 ----
bags = [
    ['①', '涼季直播葉菜', '9,10,11,12,1,2,3', '屋頂直播', '撒播/條播後間拔。菠菜、紅菜頭泡水4–6hr；芫荽先搓開果殼再泡12–24hr。'],
    ['②', '涼季細籽育苗', '9,10,11,12,1,2', '北向陽台育苗 → 屋頂半日照', '需光發芽：表面播、輕壓、不覆土；萵苣勿泡水。春末加30%遮陰網。'],
    ['③', '秋季育苗', '8,9,10', '北向陽台育苗 → 屋頂全日照', '8月先播番茄、抱子甘藍；芹菜、大蔥苗期長；羽衣甘藍、娃娃菜、包心芥菜 9–10月。'],
    ['④', '春季瓜果茄椒', '1,2,3,8', '北向陽台育苗 → 屋頂全日照', '茄子/甜椒1月先播（苗期6–8週），瓜類2月播（苗期2–3週）；8月可補種秋作。瓜類濕紙巾28°C催芽。'],
    ['⑤', '暖季直播', '3,4,5,6,7,8,9', '屋頂直播', '空心菜溫水泡6–12hr、秋葵40°C溫水泡24hr、豆類泡4–8hr。盛夏主力。'],
    ['⑥', '香草與蔥', '2,3,4,9,10,11', '屋頂最通風處（獨立盆）', '蔥類種子壽命僅約1年，優先用完；百里香等細籽不覆土；迷迭香/百里香/薰衣草建議改買扦插苗。'],
    ['扦插', '非種子（扦插繁殖）', '3,4,5,6,7,8,9', '屋頂或陽台常駐角落', '川七、地瓜葉剪枝扦插，不需放冰箱。'],
]

tasks = [[r[0], r[1]] for r in openpyxl.load_workbook(SRC / '台北屋頂種植計畫表.xlsx', data_only=True)['月曆工作重點'].iter_rows(min_row=2, values_only=True) if r[0]]

# ---- 寫出 ----
wb = openpyxl.Workbook()
def sheet(name, head, data, widths):
    s = wb.create_sheet(name)
    s.append(head)
    for row in data: s.append(row)
    for c in s[1]:
        c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='2F5D50')
        c.alignment = Alignment(wrap_text=True, vertical='center')
    s.freeze_panes = 'C2'
    for i, w in enumerate(widths, 1):
        s.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
wb.remove(wb.active)
sheet('說明', ['項目', '說明'], [
    ['用途', '本檔是唯一主資料庫。修改後執行資料夾根目錄的「更新網頁.py」，會自動重產 00_網頁/種植速查.html 與 01_資料庫 的 JSON、CSV。'],
    ['群組', '同條件作物一組：適溫、採收天數、株距、日照、水分、發芽天數，以及 1~12月 播種月曆（涼/暖/全＝可播，空白＝不播）。'],
    ['品種', '每個種子一列：所屬群組代碼、種子袋、北向陽台適合度（可全期/育苗/不適合）、1~12月（🟢最佳 🟡尚可 🌾直播 🌱育苗）。'],
    ['種子袋', '冰箱分袋：袋號、開袋月份（逗號分隔）、播在哪、操作提示。品種表的「種子袋」欄要對到這裡的袋號。'],
    ['日照', '全日照＝6hr以上；半日照可＝4~6hr也能長（女兒牆邊、北向陽台）。'],
    ['水分', '喜濕＝要常澆、可積一點水；一般；怕濕＝介質要加珍珠石、不可用接水盤。'],
    ['發芽天數', '一般參考值（非原始資料），實際依溫度與種子新舊而異。'],
], [12, 110])
sheet('群組', ['代碼', '群組名稱', '作物類別', '適播季節', '適溫低°C', '適溫高°C', '發芽天數', '採收天數低', '採收天數高',
              '株距×行距', '盆深', '日照', '水分', '日照說明', '介質說明', *M], groups,
      [6, 30, 14, 22, 8, 8, 9, 9, 9, 28, 12, 10, 8, 30, 36] + [5] * 12)
sheet('品種', ['品種', '群組代碼', '種子袋', '北向陽台', '購買規格/原名', '播種方式', '泡水催芽', '每格栽培量', '分批間隔', '難度',
              *M, '注意事項'], rows, [22, 8, 7, 9, 26, 20, 26, 26, 12, 10] + [5] * 12 + [60])
sheet('種子袋', ['袋號', '袋名', '開袋月份', '播在哪', '操作提示'], bags, [7, 18, 18, 28, 80])
sheet('月曆工作重點', ['月份', '本月重點工作'], tasks, [8, 120])
out = D / '01_資料庫' / '植栽資料庫.xlsx'
wb.save(out)
print('OK', out, len(groups), '群組', len(rows), '品種')
