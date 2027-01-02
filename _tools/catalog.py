#!/usr/bin/env python3
"""五金製品與攤位材料的資料工具。Excel 是底稿，網站只讀 shop/data/ 裡校驗過的公開 JSON。

  python3 _tools/catalog.py export 底稿.xlsx    校驗後匯出 JSON；有錯就列出來，一個檔都不寫
  python3 _tools/catalog.py template 底稿.xlsx  用目前的 JSON 產生 Excel 底稿
  python3 _tools/catalog.py check               只檢查目前的 JSON
  python3 _tools/catalog.py fields              列出每張工作表的欄位對照（Markdown）

只用 Python 內建功能，不必安裝套件。Excel 底稿本身不要放進這個公開 repo。
Excel 裡多出來的欄位（私有備註、原始檔名等）不會匯出，只會提示欄名。
"""
import datetime, json, pathlib, re, sys, zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

ROOT = pathlib.Path(__file__).resolve().parent.parent
SHOP, DATA = ROOT / 'shop', ROOT / 'shop' / 'data'
UNKNOWN = '待查'   # 規格欄填「待查」＝有這個欄位但還沒查到；留白＝這一筆沒有這個欄位

# 欄位對照：(Excel 欄名, JSON 鍵, 型別, 說明)。Excel 欄名改了只要改這裡。
TABLES = {
 'categories': ('品類', [
  ('品類編號', 'id', 'text', '固定不改，例 cat-01'), ('大類', 'group', 'text', '列的先後就是網站順序'), ('品類', 'name', 'text', '不可重複'),
  ('實物圖鍵', 'photoKey', 'text', '對到「圖片」表；留白＝待補'), ('LUT圖鍵', 'lutKey', 'text', '對到「圖片」表；留白＝待補')]),
 'items': ('品項', [
  ('編號', 'id', 'text', '固定不改、不重用、不刪除'), ('資料類型', 'kind', 'text', 'original／historical／supplement／hardware'),
  ('品類', 'category', 'text', '對到「品類」表'), ('品名', 'title', 'text', ''), ('別名', 'aliases', 'list', '用；分開'), ('優先搜尋詞', 'topFor', 'list', '搜這個詞時排最前'),
  ('供應商', 'supplier', 'text', ''), ('材料', 'material', 'text', ''), ('尺寸', 'dimension', 'json', '文字，或 { } 開頭的 JSON'),
  ('原尺寸文字', 'originalDimensions', 'text', ''), ('尺寸性質', 'dimensionNature', 'text', ''), ('用途', 'usage', 'text', ''),
  ('來源網址', 'source', 'text', 'https 開頭'), ('來源日期', 'sourceDate', 'date', ''), ('核對狀態', 'verification', 'text', ''), ('其他來源', 'sourceList', 'json', '[{id,label,url}]'),
  ('參考價', 'price', 'num', '新台幣；不知道就留白'), ('價格日期', 'priceDate', 'date', ''), ('價格性質', 'priceScope', 'text', ''), ('包裝價', 'priceOptions', 'json', '[{count,totalTwd,unitTwd}]'),
  ('另筆紀錄', 'latestObservation', 'json', ''), ('型錄實例', 'purchaseNotes', 'json', ''), ('供貨說明', 'availability', 'text', ''), ('限制', 'limits', 'text', ''), ('代表款', 'representative', 'bool', '是／否'),
  ('實物圖鍵', 'photoKey', 'text', '對到「圖片」表；留白＝待補，不借用別張'), ('LUT圖鍵', 'lutKey', 'text', '這一筆自己的圖；留白就借用品類的圖並標「同類」'),
  ('LUT待補原因', 'lutPending', 'text', '填了就不借用品類的圖，改標待補')]),
 'specs': ('規格', [
  ('編號', 'itemId', 'text', '對到「品項」表，一種尺寸一列'), ('序', 'no', 'num', '同一品項內的順序'), ('公稱牙徑', 'size', 'text', ''), ('型號', 'product', 'text', ''), ('原廠料號', 'partNo', 'text', ''),
  ('牙距mm', 'pitchMm', 'num', ''), ('對邊mm', 'wrenchMm', 'num', ''), ('長度例mm', 'lengthExamplesMm', 'numlist', '用、分開'), ('優先長度mm', 'preferredLengthMm', 'num', '規格表會標「本研究優先」'),
  ('頭徑mm', 'headDiameterMm', 'num', ''), ('頭高mm', 'headHeightMm', 'num', ''), ('頭徑上限mm', 'headDiameterMaxMm', 'num', ''), ('頭高上限mm', 'headHeightMaxMm', 'num', ''),
  ('內徑mm', 'innerDiameterMm', 'num', ''), ('外徑mm', 'outerDiameterMm', 'num', ''), ('厚度mm', 'thicknessMm', 'num', ''), ('長臂mm', 'lengthExampleMm', 'num', ''), ('短臂mm', 'shortArmMm', 'num', ''),
  ('寬mm', 'widthMm', 'num', ''), ('深mm', 'depthMm', 'num', ''), ('最低高mm', 'heightMinMm', 'num', ''), ('最高高mm', 'heightMaxMm', 'num', ''), ('工作高mm', 'workingHeightMm', 'num', ''), ('輪徑mm', 'wheelDiameterMm', 'num', ''),
  ('原廠整體尺寸mm', 'catalogDimensionMm', 'json', ''), ('展示寬in', 'displayWidthIn', 'num', ''), ('展示高in', 'displayHeightIn', 'num', ''),
  ('外寬in', 'outsideWidthIn', 'num', ''), ('外高in', 'outsideHeightIn', 'num', ''), ('外深in', 'outsideDepthIn', 'num', ''), ('構件', 'components', 'json', ''), ('接頭', 'joint', 'text', ''), ('原始單位', 'sourceUnit', 'text', ''),
  ('來源代號', 'sourceIds', 'list', '只列「其他來源」中適用這個尺寸的 id；留白＝全部')]),
 'images': ('圖片', [
  ('圖鍵', 'key', 'text', '例 photo-S2、lut-S2、lut-cat-01'), ('圖別', 'set', 'text', 'photo 實物圖／lut 自有 LUT 圖'), ('檔案', 'src', 'text', 'photos/… 或 images/…，從 shop/ 算起'),
  ('來源網址', 'from', 'text', '實物圖必填來源網址或來源說明'), ('來源說明', 'credit', 'text', ''), ('依據', 'evidence', 'text', ''), ('不確定處', 'unknown', 'text', ''), ('圖片說明', 'scope', 'text', ''), ('外形參考', 'refs', 'list', '用；分開'),
  ('可公開', 'publish', 'bool', '只有「是」會匯出；調查原照、未授權商品圖填否')]),
 'stall-materials': ('攤位材料', [
  ('列編號', 'id', 'text', '固定不改，例 atlas-007-m01'), ('攤位編號', 'stall', 'text', 'atlas-001 起'), ('分類', 'group', 'text', '支承、容器、遮蔽…'), ('名稱', 'name', 'text', ''), ('材質', 'material', 'text', '只寫看得出來的'),
  ('照片可見數量', 'qty', 'num', ''), ('同類品類', 'category', 'text', '對到「品類」表；沒有同類就留白'), ('指定品項', 'itemId', 'text', '已確認是哪一筆才填品項編號'),
  ('待確認', 'pending', 'text', '例：型號、材質'), ('構件編號', 'ref', 'text', ''), ('清單名稱', 'quoteName', 'text', '填了就進這一攤的示範詢價清單')]),
}
KEY = {'categories': 'id', 'items': 'id', 'images': 'key', 'stall-materials': 'id'}
NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


# ---- 讀寫 JSON：一筆一行，改了哪筆一看就知道 ----
def load():
    return {t: json.loads((DATA / f'{t}.json').read_text('utf-8')) for t in TABLES}

def save(db):
    DATA.mkdir(parents=True, exist_ok=True)
    for t, rows in db.items():
        text = '[\n' + ',\n'.join(json.dumps(r, ensure_ascii=False, separators=(',', ':')) for r in rows) + '\n]\n'
        (DATA / f'{t}.json').write_text(text, 'utf-8')


# ---- 儲存格 ↔ 值 ----
def number(x):
    try:
        f = float(x)
    except ValueError:
        raise ValueError(f'要填數字：{x}') from None
    return int(f) if f == int(f) else round(f, 10)

def parse(kind, raw, spec):
    if raw is None or str(raw).strip() == '':
        return None
    text = raw.strip() if isinstance(raw, str) else str(number(raw)) if not isinstance(raw, bool) else ('是' if raw else '否')
    if spec and text == UNKNOWN:
        return [] if kind == 'numlist' else UNKNOWN
    if kind == 'num':
        return number(text.replace(',', ''))
    if kind == 'bool':
        if text not in ('是', '否', '1', '0', 'TRUE', 'FALSE', 'true', 'false'):
            raise ValueError('要填是或否')
        return text in ('是', '1', 'TRUE', 'true')
    if kind == 'list':
        return [a.strip() for a in re.split(r'[；;\n]', text) if a.strip()]
    if kind == 'numlist':
        return [number(a) for a in re.split(r'[、,，;；\s]+', text) if a]
    if kind == 'json':
        return json.loads(text) if text[0] in '{[' else number(raw) if spec and not isinstance(raw, (str, bool)) else text
    if kind == 'date' and not isinstance(raw, str):
        return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(raw))).isoformat()
    return text

def show(kind, v):
    if v is None:
        return None
    if v == []:
        return UNKNOWN
    if kind == 'bool':
        return '是' if v else '否'
    if kind == 'list':
        return '；'.join(v)
    if kind == 'numlist':
        return '、'.join(str(a) for a in v)
    if kind == 'json' and not isinstance(v, (str, int, float)):
        return json.dumps(v, ensure_ascii=False)
    return v


# ---- xlsx ----
def read_xlsx(path):
    z = zipfile.ZipFile(path)
    shared = []
    if 'xl/sharedStrings.xml' in z.namelist():
        shared = [''.join(t.text or '' for t in si.iterfind('.//m:t', NS)) for si in ET.fromstring(z.read('xl/sharedStrings.xml'))]
    rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    book = {}
    for s in ET.fromstring(z.read('xl/workbook.xml')).iterfind('.//m:sheet', NS):
        target = rels[s.get(RID)].lstrip('/')
        rows = []
        for r in ET.fromstring(z.read(target if target.startswith('xl/') else 'xl/' + target)).iterfind('.//m:row', NS):
            row = {}
            for c in r.iterfind('m:c', NS):
                col = re.match(r'[A-Z]+', c.get('r'))[0]
                t, v = c.get('t'), c.find('m:v', NS)
                if t == 'inlineStr':
                    row[col] = ''.join(x.text or '' for x in c.iterfind('.//m:t', NS))
                elif v is not None and v.text is not None:
                    row[col] = shared[int(v.text)] if t == 's' else v.text == '1' if t == 'b' else v.text if t in ('str', 'e') else float(v.text)
            rows.append((int(r.get('r')), row))
        book[s.get('name')] = rows
    return book

def letters(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26); s = chr(65 + r) + s
    return s

def write_xlsx(path, sheets):
    main, rel = NS['m'], 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    pkg = 'http://schemas.openxmlformats.org/package/2006'
    def cell(ref, v, style):
        if v is None:
            return ''
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return f'<c r="{ref}" s="{style}"><v>{v}</v></c>'
        return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>'
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        n = range(1, len(sheets) + 1)
        z.writestr('[Content_Types].xml', f'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="{pkg}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + ''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in n) + '</Types>')
        z.writestr('_rels/.rels', f'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml', f'<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="{main}" xmlns:r="{rel}"><sheets>' + ''.join(f'<sheet name="{name}" sheetId="{i}" r:id="rId{i}"/>' for i, name in zip(n, sheets)) + '</sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels', f'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{pkg}/relationships">' + ''.join(f'<Relationship Id="rId{i}" Type="{rel}/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in n) + f'<Relationship Id="rId99" Type="{rel}/styles" Target="styles.xml"/></Relationships>')
        z.writestr('xl/styles.xml', f'<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="{main}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf fontId="0"/><xf fontId="1" applyFont="1"/></cellXfs></styleSheet>')
        for i, rows in zip(n, sheets.values()):
            body = ''.join(f'<row r="{y}">' + ''.join(cell(letters(x) + str(y), v, int(y == 1)) for x, v in enumerate(row, 1)) + '</row>' for y, row in enumerate(rows, 1))
            z.writestr(f'xl/worksheets/sheet{i}.xml', f'<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="{main}"><sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="{len(rows[0])}" width="18" customWidth="1"/></cols><sheetData>{body}</sheetData><autoFilter ref="A1:{letters(len(rows[0]))}{len(rows)}"/></worksheet>')


# ---- 校驗 ----
def check(db, old=None):
    bad = []
    say = lambda t, key, msg: bad.append(f'{TABLES[t][0]}｜{key}｜{msg}')
    for t, k in KEY.items():
        seen = set()
        for i, r in enumerate(db[t], 1):
            key = r.get(k)
            if not key: say(t, f'第 {i} 筆', '沒有編號')
            elif key in seen: say(t, key, '編號重複')
            seen.add(key)
        if old and t in ('items', 'categories'):
            for gone in sorted({r[k] for r in old[t]} - seen):
                say(t, gone, '原有編號不見了；編號不可刪除或改掉')
    names = {c.get('name') for c in db['categories']}
    items = {r.get('id'): r for r in db['items']}
    images = {r.get('key'): r for r in db['images']}
    stalls = set(re.findall(r'atlas-\d{3}', (ROOT / 'assets/js/atlas.js').read_text('utf-8') + (ROOT / 'index.html').read_text('utf-8')))
    need = lambda t, r, key, *cols: [say(t, key, f'{c} 沒填') for c in cols if r.get(c) in (None, '')]
    https = lambda t, key, u: u and not re.match(r'https://', u) and say(t, key, f'網址要用 https：{u[:60]}')
    def image(t, r, key):
        for col, kind in (('photoKey', 'photo'), ('lutKey', 'lut')):
            v = r.get(col)
            if v and v not in images: say(t, key, f'「圖片」表沒有 {v}')
            elif v and images[v].get('set') != kind: say(t, key, f'{v} 不是 {kind} 圖，兩套圖不能混用')
    if len(names) != len(db['categories']): bad.append('品類｜名稱重複或沒填')
    for r in db['categories']:
        need('categories', r, r.get('id'), 'group', 'name'); image('categories', r, r.get('id'))
    for r in db['items']:
        k = r.get('id'); need('items', r, k, 'kind', 'category', 'title')
        if r.get('kind') not in ('original', 'historical', 'supplement', 'hardware'): say('items', k, f"資料類型不認得：{r.get('kind')}")
        if r.get('category') not in names: say('items', k, f"沒有這個品類：{r.get('category')}")
        if r.get('price') is not None and not r['price'] >= 0: say('items', k, '參考價要大於等於 0')
        if r.get('lutKey') and r.get('lutPending'): say('items', k, 'LUT圖鍵和 LUT待補原因只能填一個')
        https('items', k, r.get('source')); image('items', r, k)
    order = set()
    for r in db['specs']:
        k = f"{r.get('itemId')}-{r.get('no')}"
        if r.get('itemId') not in items: say('specs', k, '「品項」表沒有這個編號')
        if r.get('no') is None or k in order: say('specs', k, '序沒填或重複')
        order.add(k)
        if r.get('preferredLengthMm') is not None and r['preferredLengthMm'] not in (r.get('lengthExamplesMm') or []): say('specs', k, '優先長度不在長度例裡')
        for s in set(r.get('sourceIds') or []) - {a.get('id') for a in items.get(r.get('itemId'), {}).get('sourceList') or []}: say('specs', k, f'其他來源沒有 {s}')
    for r in db['images']:
        k, src = r.get('key'), r.get('src') or ''
        folder = {'photo': 'photos/', 'lut': 'images/'}.get(r.get('set'))
        if not folder: say('images', k, '圖別要填 photo 或 lut')
        elif not re.fullmatch(folder + r'[\w./-]+\.(webp|jpg|jpeg|png)', src) or '..' in src: say('images', k, f'檔案要放在 {folder} 底下：{src}')
        elif not (SHOP / src).is_file(): say('images', k, f'找不到檔案 shop/{src}')
        if r.get('set') == 'photo' and not (r.get('from') or r.get('credit')): say('images', k, '實物圖要有來源網址或來源說明')
        https('images', k, r.get('from'))
    for r in db['stall-materials']:
        k = r.get('id'); need('stall-materials', r, k, 'stall', 'group', 'name')
        if r.get('stall') not in stalls: say('stall-materials', k, f"沒有這個攤位：{r.get('stall')}")
        if r.get('category') and r['category'] not in names: say('stall-materials', k, f"沒有這個品類：{r['category']}")
        if r.get('itemId') and r['itemId'] not in items: say('stall-materials', k, f"沒有這個品項：{r['itemId']}")
        if r.get('quoteName') and not r.get('qty'): say('stall-materials', k, '有清單名稱就要有照片可見數量')
    return bad


def from_xlsx(path):
    book, db, bad, notes = read_xlsx(path), {}, [], []
    for t, (sheet, fields) in TABLES.items():
        rows = book.get(sheet)
        if rows is None:
            bad.append(f'找不到工作表「{sheet}」'); continue
        first = fields[0][0]   # 表頭可以不在第一列，用第一個欄名找
        at = next((i for i, (_, r) in enumerate(rows[:15]) if first in [str(v).strip() for v in r.values()]), None)
        if at is None:
            bad.append(f'「{sheet}」找不到表頭「{first}」'); continue
        head = {str(v).strip(): c for c, v in rows[at][1].items()}
        known = {f[0] for f in fields}
        if set(head) - known: notes.append(f'「{sheet}」不匯出的欄位：' + '、'.join(sorted(set(head) - known)))
        if known - set(head): notes.append(f'「{sheet}」沒有的欄位（當作留白）：' + '、'.join(f[0] for f in fields if f[0] not in head))
        out = []
        for y, r in rows[at + 1:]:
            row = {}
            for name, key, kind, _ in fields:
                try:
                    v = parse(kind, r.get(head.get(name)), t == 'specs')
                except ValueError as e:
                    bad.append(f'{sheet}｜第 {y} 列｜{name}：{e}'); continue
                if v is not None: row[key] = None if t == 'specs' and v == UNKNOWN else v
            if row: out.append(row)
        db[t] = out
    return db, bad, notes


def main():
    cmd, arg = (sys.argv + [None, None])[1:3]
    if cmd == 'fields':
        for t, (sheet, fields) in TABLES.items():
            print(f'\n### {sheet} → `shop/data/{t}.json`\n\n| Excel 欄名 | JSON 鍵 | 填法 |\n|---|---|---|')
            for name, key, kind, note in fields: print(f'| {name} | `{key}` | {note} |')
    elif cmd == 'template' and arg:
        sheets = {}
        for t, rows in load().items():
            sheet, fields = TABLES[t]
            line = lambda r: [UNKNOWN if t == 'specs' and k in r and r[k] is None else '是' if k == 'publish' else show(kind, r.get(k)) for _, k, kind, _ in fields]
            sheets[sheet] = [[f[0] for f in fields]] + [line(r) for r in rows]
        write_xlsx(arg, sheets); print('已產生', arg)
    elif cmd == 'check':
        db = load(); bad = check(db); print('\n'.join(bad) or '通過：' + '、'.join(f'{TABLES[t][0]} {len(r)}' for t, r in db.items())); sys.exit(bool(bad))
    elif cmd == 'export' and arg:
        db, bad, notes = from_xlsx(arg)
        if not bad:
            hidden = {r.get('key') for r in db['images'] if not r.pop('publish', False)}
            db['images'] = [r for r in db['images'] if r.get('key') not in hidden]
            waiting = 0
            for t in ('categories', 'items'):
                for r in db[t]:
                    for col in ('photoKey', 'lutKey'):
                        if r.get(col) in hidden: del r[col]; waiting += 1
            if hidden: notes.append(f'不公開的圖 {len(hidden)} 張，沒有匯出；對應的 {waiting} 格顯示待補')
            bad = check(db, load() if (DATA / 'items.json').exists() else None)
        print('\n'.join(notes))
        if bad: sys.exit('沒有匯出，請先修正：\n' + '\n'.join(bad[:80]) + (f'\n…共 {len(bad)} 項' if len(bad) > 80 else ''))
        save(db); print('已匯出：' + '、'.join(f'{TABLES[t][0]} {len(r)}' for t, r in db.items()))
    else:
        sys.exit(__doc__)

if __name__ == '__main__':
    main()
