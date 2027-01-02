#!/usr/bin/env python3
"""母表匯出驗收：python3 _tools/test_catalog.py 母表.xlsx
在記憶體裡改母表再匯出，確認該過的過、該擋的擋。不寫檔，也不改母表。"""
import copy, hashlib, json, re, subprocess, sys, zipfile
sys.dont_write_bytecode = True
import catalog as c

path = sys.argv[1]
BOOK, NOW, SITE = c.read_xlsx(path), c.load(), json.loads((c.ROOT / '_tools/site-map.json').read_text('utf-8'))
done = fails = 0
def ok(good, name, more=''):
    global done, fails
    done += 1; fails += not good
    if not good: print('沒過', name, more)
def run(edit=None, site=SITE):
    book = copy.deepcopy(BOOK)
    if edit: edit(book)
    db, bad, notes = c.from_master(book, NOW, site)
    return db, bad or c.check(db, NOW), notes
def cell(book, sheet, first, key, col, value):
    """把某一筆的某一欄改成 value；欄名不存在就新增一欄。"""
    head, rows = c.read_sheet(book, sheet, first)
    if col not in head:
        at = next(r for _, r in book[next(n for n in book if n.startswith(sheet))] if first in r.values())
        head[col] = 'ZZ'; at['ZZ'] = col
    hit = [r for _, r in rows if r.get(head[first]) == key]
    assert hit, key
    hit[0][head[col]] = value
item = lambda b, i, col, v: cell(b, '規格總表', 'ID', i, col, v)
key = lambda b, i, col, v: cell(b, '網站母表鍵值', 'material_id', i, col, v)
def blocked(name, edit, word, site=SITE):
    _, bad, _ = run(edit, site)
    ok(any(word in b for b in bad), name, bad[:2])

# 原樣匯出
db, bad, notes = run()
I, C = {r['id']: r for r in db['items']}, {r['id']: r for r in db['categories']}
name = {r['name']: r['id'] for r in db['categories']}
ok(not bad, '原樣通過', bad[:3])
ok(db == NOW, '和 repo 裡的 JSON 相同')
ok(len(I) == len(db['items']) == 498, '498 筆、編號不重複')
ok(len(C) == len(name) == len(db['categories']), '品類編號和名稱都不重複')
ok(len(db['specs']) == 73 and len(db['stall-materials']) == 74, '規格 73、攤位材料 74')
ok(all(r['source'].startswith('舊來源｜攤位總表_10，調查 L') for r in db['stall-materials']), '攤位材料 74 列都標舊來源')
ok(sum(r['category'] == '歷史五金刊登' for r in I.values()) == 74 and sum(r['category'] == '木螺絲' for r in I.values()) == 3 and name['歷史五金刊登'] == 'cat-25' != name['木螺絲'], '共用 CAT-06-06 的兩類分開')
base = subprocess.run(['git', '-C', str(c.ROOT), 'show', 'f5127eb:shop/data/items.json'], capture_output=True, text=True).stdout
if base:
    old = {r['id']: r for r in json.loads(base)}
    moved = {i for i in old if any(old[i].get(f) != I[i].get(f) for f in old[i])}
    ok(set(old) <= set(I) and set(I) - set(old) == {'YG019BL', 'YG025BL', 'YC141WH', 'YA592', 'YXAW'}, '原 493 筆都在，只多 5 筆')
    ok(moved == {'X4', 'A03', 'A04'}, '原有欄位只有 X4、A03、A04 改變', moved)
ok(I['X4']['category'] == '腳輪與輪架' and C[name['腳輪與輪架']]['group'] == '計量與搬運', 'X4 在腳輪與輪架')

# 價格
ok(I['YG019BL']['priceRange'] == {'text': '35–1160', 'min': 35, 'max': 1160, 'currency': 'TWD', 'unit': '不同包裝總價區間，非單支'}, '範圍留文字、上下限、單位')
ok([r['id'] for r in I.values() if 'priceRange' in r] == ['YG019BL', 'YG025BL', 'YC141WH'] and not any('price' in r and 'priceRange' in r for r in I.values()), '範圍不變成單價')
for text in ('35-1,160', '35 ~ 1160', '35～1160'):
    d, b, _ = run(lambda x: item(x, 'YG019BL', '原價 NT$', text)); g = not b and next(r for r in d['items'] if r['id'] == 'YG019BL')
    ok(g and 'price' not in g and (g['priceRange']['min'], g['priceRange']['max']) == (35, 1160), '範圍寫法 ' + text, b[:2])
blocked('範圍沒寫單位', lambda b: item(b, 'YG019BL', '計價範圍', None), '要寫計價範圍')
blocked('區間填成單一數字', lambda b: item(b, 'YG019BL', '原價 NT$', 597.5), '單一數字')
blocked('上下限相反', lambda b: item(b, 'YG019BL', '原價 NT$', '1160–35'), 'min＜max')
blocked('價格打成文字', lambda b: item(b, 'S312', '原價 NT$', '約一百'), '要填數字')

# 編號、分類、規格
blocked('改掉原編號', lambda b: (item(b, 'S2', 'ID', 'S2x'), key(b, 'S2', 'material_id', 'S2x')), '原有編號不見了')
blocked('編號重複', lambda b: (item(b, 'S3', 'ID', 'S2'), key(b, 'S3', 'material_id', 'S2')), '編號重複')
blocked('兩張表分類不同', lambda b: item(b, 'S2', '產品類型', '紙箱'), '不一樣')
blocked('沒登記的新分類', lambda b: (item(b, 'YXAW', '產品類型', '鉚釘'), key(b, 'YXAW', 'category', '鉚釘')), 'site-map.json')
blocked('分類碼被改', lambda b: key(b, 'S2', 'category_id', 'CAT-09-09'), 'site-map.json')
blocked('欄名被改', lambda b: [r.update({k: '價錢'}) for _, r in b[next(n for n in b if n.startswith('規格總表'))][:6] for k, v in list(r.items()) if v == '原價 NT$'], '少了欄位')
blocked('網站品類編號重複', None, '編號重複', dict(SITE, categories=[dict(r, id='cat-25') if r['name'] == '木螺絲' else r for r in SITE['categories']]))
blocked('規格明細被清空', lambda b: item(b, 'F01', '規格明細（原值）', None), '對不上')
def longer(b):
    head, rows = c.read_sheet(b, '螺絲五金規格', 'ID')
    b['螺絲五金規格'].append((999, {head['ID']: 'F01', head['螺紋']: 'M3', head['長度 mm']: 7.0}))
d, b, _ = run(longer)
ok(not b and 7 in next(r for r in d['specs'] if r['itemId'] == 'F01' and r['size'] == 'M3')['lengthExamplesMm'], '螺絲五金規格加一列 M3×7 會連動', b[:2])

# 圖片和私有欄位
ok(not any('photoKey' in r for r in I.values()) and not any(r['set'] == 'photo' for r in db['images']), '現在沒有任何原照')
ok(sum('photoPage' in r for r in I.values()) == 243, '243 筆只連來源頁、255 筆待補')
d, b, n = run(lambda x: key(x, 'S2', 'publish_status', '可發布'))
ok(not b and 'S2' in ''.join(n) and not any(r['set'] == 'photo' for r in d['images']), '只標可發布、沒有授權依據：不顯示', b[:2])
def licensed(x): key(x, 'S2', 'publish_status', '可發布'); key(x, 'S2', c.LICENSE, '私有授權信件SECRET')
d, b, n = run(licensed)
ok(not b and not any(r['set'] == 'photo' for r in d['images']), '有授權但檔案不在：不顯示', b[:2])
shot = c.SHOP / 'photos/S2.jpg'; fresh = not shot.parent.exists(); shot.parent.mkdir(exist_ok=True); shot.write_bytes(b'test')
try:
    ok(any('沒有登記' in x for x in run()[1]), '沒核准的原照放進 repo 會被擋')
    d, b, _ = run(licensed); r = next(r for r in d['items'] if r['id'] == 'S2')
    ok(not b and r.get('photoKey') == 'photo-S2' and 'photoPage' not in r and 'SECRET' not in json.dumps(d, ensure_ascii=False), '核准＋授權＋檔案才顯示，授權內容不外流', b[:2])
finally:
    shot.unlink(); fresh and shot.parent.rmdir()
blocked('不認得的狀態', lambda b: key(b, 'S2', 'publish_status', 'OK'), '不認得的狀態')
d, b, _ = run(lambda x: key(x, 'S2', 'lut_status', '已完成'))
ok(not b and d['images'] == db['images'], 'LUT 只標已完成、還沒核准：不換圖', b[:2])

# 每一個不匯出的儲存格都塞記號，匯出後一個都不能出現
def poison(book):
    public = {k: {f[0] for f in s[2] if f[1][0] != '_'} for k, s in c.MASTER.items()}
    check = {k: {f[0] for f in s[2]} for k, s in c.MASTER.items()}
    for sheet, rows in book.items():
        t = next((k for k, s in c.MASTER.items() if sheet.startswith(s[0])), None)
        head, body = c.read_sheet(book, *c.MASTER[t][:2]) if t else ({}, rows)
        skip = {v for k, v in head.items() if t and k in check[t]}
        for _, r in body:
            for col in list(r):
                if col not in skip: r[col] = f'SECRET-{r[col]}'
            if t == 'items' and r.get(head['原圖網址']): r[head['原圖網址']] = 'https://SECRET/' + str(r[head['ID']])
d, b, _ = run(poison)
ok(not b and d == db and 'SECRET' not in json.dumps(d), '不匯出的欄位和工作表完全不外流', b[:2])
text = json.dumps(db, ensure_ascii=False)
ok(all(set(r) <= {f[1] for f in c.TABLES[t][1]} for t, rows in db.items() for r in rows), '只有對照表裡的欄位')
head, rows = c.read_sheet(BOOK, '規格總表', 'ID')
shots = {r[head['原圖網址']] for _, r in rows if r.get(head['原圖網址'])}
ok(len(shots) > 200 and not any(json.dumps(u, ensure_ascii=False) in text for u in shots), '原圖檔網址沒有外流')
ok(not re.search(r'CH4-\d|docs\.google\.com|drive\.google\.com|僅供本人研究|可供本人研究', text), '沒有田野照片編號、私有文件連結、內部狀態')
z = zipfile.ZipFile(path)
media = {hashlib.sha256(z.read(n)).hexdigest() for n in z.namelist() if '/media/' in n}
files = subprocess.run(['git', '-C', str(c.ROOT), 'ls-files', '-zco', '--exclude-standard'], capture_output=True, text=True).stdout.split('\0')
ok(media and not [f for f in files if f and (c.ROOT / f).is_file() and hashlib.sha256((c.ROOT / f).read_bytes()).hexdigest() in media], f'母表內嵌的 {len(media)} 張圖都不在 repo')
print(f'{done - fails}/{done} 通過'); sys.exit(bool(fails))
