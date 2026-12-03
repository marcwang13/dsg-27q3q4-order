# DESCENTE GOLF 27Q3Q4 換季款 Early Buy：從原廠 PREORDER APP 表＋樣品實拍重產 data.js、imgs.js、rp.js、big/
# 用法：python3 tools/build_data.py <PREORDER_APP.xlsx> <SAMPLE PHOTO 資料夾> [IVYG 線稿.jpg]
import sys, os, io, json, hashlib, base64, glob, re
import openpyxl
from PIL import Image, ImageOps

XLSX, PHDIR = sys.argv[1], sys.argv[2]
EXTRA = sys.argv[3] if len(sys.argv) > 3 else None
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BIG = os.path.join(ROOT, 'big')
os.makedirs(BIG, exist_ok=True)

COLOR = {'BEGG': '米色', 'BLKG': '黑色', 'GRNG': '綠色', 'BROG': '咖啡色', 'DGRG': '深灰色', 'MNTG': '薄荷綠',
         'NAVG': '海軍藍', 'BWTG': '白色', 'LBLG': '淺藍色', 'LGYG': '淺灰色', 'IVYG': '象牙白', 'BRWG': '咖啡色',
         'LPKG': '淺粉色', 'LBEG': '淺米色'}
SIZES = {('M', 'top'): ['95(M)', '100(L)', '105(XL)', '110(2XL)'],
         ('W', 'top'): ['80(XS)', '85(S)', '90(M)', '95(L)'],
         ('M', 'bottom'): ['76(S)', '79(M)', '82(L)', '85(XL)', '88(2XL)', '92(3XL)', '96(4XL)'],
         ('W', 'bottom'): ['61(XS)', '64(S)', '67(M)', '70(L)', '73(XL)']}
# 款號 → 中文品名、品類、概述、布料、成分（原廠主表；成分代碼照原廠寫，括號內為中文）
INFO = {
 'DS32MFKP71': ('男款 換季條紋針織短袖 POLO', '針織POLO', '換季穿的針織短袖 POLO，胸前寬版橫條紋配色，下襬羅紋收邊。', 'CASPER 1/37', 'R 嫘縈 83%／E 聚酯纖維 17%'),
 'DS32MFKP72': ('男款 換季細條紋針織短袖 POLO', '針織POLO', '同系列的全身細橫條紋版本，棉混紡紗線，針織手感比 KP71 紮實。', '아이시스 2/110', 'C 棉 55%／P 聚酯纖維 45%'),
 'DS32MFKP73': ('男款 換季拼接圖紋針織短袖 POLO', '針織POLO', '胸前圖紋拼接配色的針織短袖 POLO，背面素面。', 'VICTORY 1/47', 'R 嫘縈 70%／E 聚酯纖維 30%'),
 'DS32MFTS74': ('男款 丹寧感條紋短袖 POLO', 'POLO衫', '泡泡紗布料做出丹寧質感的條紋短袖 POLO，彈性布料好活動。', '泡泡紗（써커）', 'P 聚酯纖維 86%／PU 彈性纖維 14%（BWTG 白色：94%／6%）'),
 'DS32MFTS75': ('男款 丹寧感異材質拼接短袖 POLO', 'POLO衫', '丹寧感麻花紋布料的短袖 POLO，彈性比例高。', 'OGPS9117', 'PE 聚酯纖維 82%／PU 彈性纖維 18%'),
 'DS32MFTS76': ('男款 亞麻感短袖 POLO', 'POLO衫', '亞麻質感織紋的短袖 POLO，對比色領片與袖口。', 'OGPE 2669', 'PE 聚酯纖維 100%'),
 'DS32MFNS71': ('男款 丹寧感圓領短袖 T 恤', 'T恤', '丹寧感布料的圓領短袖 T 恤，可單穿也可當內搭。', '1065301', 'P 聚酯纖維 94%／PU 彈性纖維 6%'),
 'DS32MFPT71': ('男款 換季修身長褲', '長褲', '換季用的修身長褲，尼龍混紡加少量彈性纖維。', 'KGTY-PNS26990', 'N 尼龍 50%／P 聚酯纖維 47%／SP 彈性纖維 3%'),
 'DS32MFSP72': ('男款 丹寧感短褲', '短褲', '丹寧感泡泡紗布料的短褲。', '泡泡紗（써커）', '尼龍／聚酯纖維／彈性纖維（原廠只寫 78%，比例待確認）'),
 'DS32WFBL71': ('女款 丹寧感高領短袖外套', '外套', '高領短袖的輕外套，下襬抽繩可調整，背面有 Descente 字樣。', '02100010402', 'P 聚酯纖維 100%'),
 'DS32WFKV71': ('女款 條紋針織罩衫背心', '針織背心', '翻領套頭的針織背心，胸前條紋配色，可疊穿在 POLO 或長袖外面。', 'KONDO', 'P 聚酯纖維 100%'),
 'DS32WFKP72': ('女款 細條紋針織短袖翻領上衣', '針織上衣', '短袖翻領的針織套頭衫，全身細條紋，下襬開衩。', 'ALFRED', 'VIS 嫘縈 83%／E 聚酯纖維 17%'),
 'DS32WFKP73': ('女款 網眼條紋針織短袖上衣', '針織上衣', '網眼直條紋的針織套頭衫，開襟小翻領，下襬羅紋。', 'IRIS', 'VIS 嫘縈 83%／PBT 17%'),
 'DS32WFKP74': ('女款 條紋披肩領針織短袖上衣', '針織上衣', '半拉鍊披肩領的橫條紋針織衫，下襬鈕扣裝飾。', '아이시스', 'C 棉 55%／P 聚酯纖維 45%'),
 'DS32WFNS71': ('女款 涼感針織拼接短袖 T 恤', 'T恤', '涼感針織拼接的圓領短袖 T 恤，袖口條紋、下襬撞色。', 'ALFRED', 'VIS 嫘縈 83%／E 聚酯纖維 17%'),
 'DS32WFSL73': ('女款 泡泡紗領巾領無袖罩衫', '無袖上衣', '領巾綁帶領口的泡泡紗無袖罩衫，半拉鍊，下襬鬆緊收口。', '369-2 DTP', 'N 尼龍／PU 彈性纖維（原廠寫 95/15，比例待確認）'),
 'DS32WFSP71': ('女款 泡泡紗短褲', '短褲', '泡泡紗布料的短褲，褶襉設計。', '369-2', 'N 尼龍／PU 彈性纖維（原廠寫 95/15，比例待確認）'),
 'DS32WFSP72': ('女款 丹寧感百慕達短褲', '短褲', '丹寧感布料的百慕達長度短褲，後口袋滾邊。', 'NJ-258', 'N 尼龍 80%／P 聚酯纖維 11%／PU 彈性纖維 9%'),
}
CODE_ZH = {'KP': '針織', 'TS': 'POLO', 'NS': '圓領短袖', 'PT': '長褲', 'SP': '短褲', 'BL': '外套', 'KV': '針織背心', 'SL': '無袖'}

# 樣品實拍：檔名 → (款號清單, 這張照片對得上的訂購色, 說明)
PHOTOS = [
 ('DS32MFKP71 (2).jpg', ['DS32MFKP71'], {'BLKG', 'BEGG'}, '樣品實拍：黑色、米色同框'),
 ('DS32MFKP72.jpg', ['DS32MFKP72'], {'GRNG'}, '樣品實拍：綠色 正面'),
 ('DS32MFKP72 (2).jpg', ['DS32MFKP72'], {'GRNG'}, '樣品實拍：綠色 背面'),
 ('DS32MFKP72 (3).jpg', ['DS32MFKP72'], {'GRNG'}, '樣品實拍：白色樣品（未開訂）、綠色同框'),
 ('DS32MFKP72 (4).jpg', ['DS32MFKP72'], {'GRNG'}, '樣品實拍：白色樣品（未開訂）、綠色同框 背面'),
 ('DS32MFKP73.jpg', ['DS32MFKP73'], set(), '樣品實拍：白色、米色樣品（皆非訂購色）同框'),
 ('DS32MFKP73 (2).jpg', ['DS32MFKP73'], set(), '樣品實拍：白色、米色樣品（皆非訂購色）同框 背面'),
 ('DS32MFNS71 (1).jpg', ['DS32MFNS71'], set(), '樣品實拍：淺藍、米色樣品（皆非訂購色）同框'),
 ('DS32MFNS71 (2).jpg', ['DS32MFNS71'], set(), '樣品實拍：淺藍、米色樣品（皆非訂購色）同框'),
 ('DS32MFPT71 (5).jpg', ['DS32MFPT71'], {'NAVG'}, '樣品實拍：海軍藍 正面'),
 ('DS32MFPT71 (6).jpg', ['DS32MFPT71'], {'NAVG'}, '樣品實拍：海軍藍 背面'),
 ('DS32MFPT71 (3).jpg', ['DS32MFPT71'], set(), '樣品實拍：淺灰樣品（非訂購色）背面'),
 ('DS32MFPT71 (4).jpg', ['DS32MFPT71'], set(), '樣品實拍：淺灰樣品（非訂購色）正面'),
 ('DS32MFTS74 (3).jpg', ['DS32MFTS74'], {'BWTG'}, '樣品實拍：淺色條紋 正面'),
 ('DS32MFTS74 (4).jpg', ['DS32MFTS74'], {'BWTG'}, '樣品實拍：淺色條紋 背面'),
 ('DS32MFTS74 (1).jpg', ['DS32MFTS74'], set(), '樣品實拍：藍灰色樣品 正面'),
 ('DS32MFTS74 (5).jpg', ['DS32MFTS74'], set(), '樣品實拍：藍灰色樣品 背面'),
 ('TOP_DS32MFTS74, BOTTOM DROP.jpg', ['DS32MFTS74'], set(), '樣品實拍：藍灰色樣品（下身短褲為未開訂款）'),
 ('DS32MFTS75_NAVG (1).jpg', ['DS32MFTS75'], {'NAVG'}, '樣品實拍：海軍藍 背面'),
 ('DS32MFTS75_NAVG (2).jpg', ['DS32MFTS75'], {'NAVG'}, '樣品實拍：海軍藍 正面'),
 ('DS32MFTS76.jpg', ['DS32MFTS76'], {'LGYG'}, '樣品實拍：淺灰色 正面'),
 ('DS32MFTS76 (2).jpg', ['DS32MFTS76'], {'LGYG', 'BROG'}, '樣品實拍：淺灰、咖啡色同框'),
 ('DS32MFTS76 (3).jpg', ['DS32MFTS76'], {'LGYG', 'BROG'}, '樣品實拍：淺灰、咖啡色同框 背面'),
 ('DS32WFBL71.jpg', ['DS32WFBL71'], {'NAVG', 'IVYG'}, '樣品實拍：海軍藍、象牙白同框'),
 ('DS32WFBL71 (2).jpg', ['DS32WFBL71'], {'NAVG', 'IVYG'}, '樣品實拍：海軍藍、象牙白同框 背面'),
 ('DS32WFKP72.jpg', ['DS32WFKP72'], {'LPKG'}, '樣品實拍：淺粉、白色樣品同框'),
 ('DS32WFKP72 (2).jpg', ['DS32WFKP72'], {'LPKG'}, '樣品實拍：淺粉、白色樣品同框 背面'),
 ('DS32WFKP73.jpg', ['DS32WFKP73'], set(), '樣品實拍：咖啡色樣品（非訂購色）正面'),
 ('DS32WFKP73 (2).jpg', ['DS32WFKP73'], set(), '樣品實拍：咖啡色樣品（非訂購色）背面'),
 ('DS32WFKP74.jpg', ['DS32WFKP74'], {'IVYG'}, '樣品實拍：灰條紋樣品、白底條紋同框'),
 ('DS32WFKP74 (2).jpg', ['DS32WFKP74'], {'IVYG'}, '樣品實拍：灰條紋樣品、白底條紋同框 背面'),
 ('DS32WFKV71 (2).jpg', ['DS32WFKV71'], {'BWTG'}, '樣品實拍：白色 正面、背面'),
 ('DS32WFKV71 (1).jpg', ['DS32WFKV71'], {'BWTG'}, '樣品實拍：白色 背面、正面'),
 ('DS32WFNS71.jpg', ['DS32WFNS71'], {'BWTG'}, '樣品實拍：白色 正面'),
 ('DS32WFNS71 (2).jpg', ['DS32WFNS71'], {'BWTG'}, '樣品實拍：白色 背面'),
 ('DS32WFSL73, DS32WFSP71 (2).jpg', ['DS32WFSL73', 'DS32WFSP71'], {'NAVG'}, '樣品實拍：上排無袖罩衫、下排短褲（白色樣品、海軍藍）'),
 ('DS32WFSL73, DS32WFSP71 (1).jpg', ['DS32WFSL73', 'DS32WFSP71'], {'NAVG'}, '樣品實拍：上排無袖罩衫、下排短褲（白色樣品、海軍藍）背面'),
 ('DS32WFSP72 (2).jpg', ['DS32WFSP72'], {'NAVG'}, '樣品實拍：海軍藍短褲（上衣為別款）'),
 ('DS32WFSP72.jpg', ['DS32WFSP72'], {'NAVG'}, '樣品實拍：海軍藍短褲（上衣為別款）背面'),
 ('TOP_DROP BOTTOM_DS32MFSP72 (1).jpg', ['DS32MFSP72'], {'BLKG'}, '樣品實拍：黑色短褲（上衣為未開訂款）'),
 ('TOP_DROP BOTTOM_DS32MFSP72 (2).jpg', ['DS32MFSP72'], {'BLKG'}, '樣品實拍：黑色短褲（上衣為未開訂款）背面'),
]

def key(b): return hashlib.md5(b).hexdigest()[:12]
def to_jpg(im, maxside=None, q=92):
    if im.mode in ('RGBA', 'LA', 'P'):
        im = im.convert('RGBA'); bg = Image.new('RGB', im.size, 'white'); bg.paste(im, mask=im.split()[-1]); im = bg
    else: im = im.convert('RGB')
    if maxside and max(im.size) > maxside: im.thumbnail((maxside, maxside), Image.LANCZOS)
    buf = io.BytesIO(); im.save(buf, 'JPEG', quality=q, optimize=True); return im, buf.getvalue()

wb = openpyxl.load_workbook(XLSX)
ws = wb['APP']
rowkey = {r: ws.cell(r, 1).value for r in range(6, ws.max_row + 1)}
cad = {}
for im in ws._images:
    k = rowkey.get(im.anchor._from.row + 1)
    if k: cad[k] = Image.open(io.BytesIO(im._data()))
if EXTRA: cad['DS32WFBL71IVYG'] = Image.open(EXTRA)

IMG, items, no = {}, [], 0
def put_doll(img):
    im, b = to_jpg(img); k = key(b)
    open(os.path.join(BIG, k + '.jpg'), 'wb').write(b)
    t = im.copy(); t.thumbnail((220, 220)); buf = io.BytesIO(); t.save(buf, 'JPEG', quality=80)
    IMG[k] = 'data:image/jpeg;base64,' + base64.b64encode(buf.getvalue()).decode(); return k

dkeys = {k: put_doll(v) for k, v in cad.items()}
for r in ws.iter_rows(min_row=6, values_only=True):
    if not r[0]: continue
    sku, gen, item, style, cc, mon, en, srp = r[0], r[2], r[3], r[7], r[8], r[9], (r[12] or '').strip(), r[13]
    en = re.sub(r'\s+', ' ', en)
    zh, cat, ov, fabname, comp = INFO[style]
    part = 'bottom' if item in ('PT', 'SP') else 'top'
    no += 1
    d = {'id': f'{style}-{cc}', 'sheet': 'MENS' if gen == 'M' else 'WOMENS', 'no': no, 'style': style, 'en': en, 'zh': zh,
         'color': COLOR.get(cc, cc), 'cc': cc, 'sku': sku, 'cat': cat, 'gen': '男' if gen == 'M' else '女',
         'mon': f'{mon}月', 'drop': f'{mon}月', 'theme': '', 'act': '', 'season': '', 'price': int(srp),
         'sizes': SIZES[(gen, part)], 'run': gen + part[0].upper(), 'part': part, 'div': 'APP',
         'fab': f'布料：{fabname}\n成分：{comp}', 'series': 'DESCENTE GOLF 27Q3Q4 換季款（간절기）',
         'ov': ov, 'dt': f'・{ov}\n・布料：{fabname}\n・成分：{comp}\n・尺寸：' + '／'.join(SIZES[(gen, part)])}
    if sku in dkeys:
        d['doll'] = dkeys[sku]
        if sku == 'DS32WFBL71IVYG':
            d['dollBorrow'] = '款式圖取自原廠線稿 LBEG（淺米色），原廠訂單表此色為 IVYG（象牙白），顏色以實品為準'
    items.append(d)
# 沒附款式圖的色：借同款
for d in items:
    if 'doll' not in d:
        src = next(x for x in items if x['style'] == d['style'] and 'doll' in x and 'dollBorrow' not in x)
        d['doll'] = src['doll']; d['dollBorrow'] = f'款式圖為同款 {src["color"]}({src["cc"]}) 供參考，顏色不同（原廠線稿沒有 {d["cc"]}）'

# 實拍
RP, RPI = {}, {}
bystyle = {}
for fn, styles, cols, cap in PHOTOS:
    p = os.path.join(PHDIR, fn)
    im = ImageOps.exif_transpose(Image.open(p))
    im, b = to_jpg(im, 2000, 88)
    k = 'sp_' + key(b)
    open(os.path.join(BIG, k + '.jpg'), 'wb').write(b)
    RP[k] = list(im.size)
    for s in styles: bystyle.setdefault(s, []).append((k, cols, cap))
notes = {}
for d in items:
    ph = bystyle.get(d['style'], [])
    mine = [(k, c) for k, cols, c in ph if d['cc'] in cols]
    other = [(k, c) for k, cols, c in ph if d['cc'] not in cols]
    if not ph: continue
    RPI[d['id']] = [[k, c] for k, c in mine + other]
    if not mine:
        d['rpNote'] = f'實體圖是樣品照，樣品顏色跟這個訂購色 {d["color"]}({d["cc"]}) 不同，只供款式參考'
used = set(fn for fn, *_ in PHOTOS)
allf = [os.path.relpath(f, PHDIR) for f in glob.glob(os.path.join(PHDIR, '**', '*.jpg'), recursive=True)]
skipped = sorted(f for f in allf if f not in used)

open(os.path.join(ROOT, 'data.js'), 'w').write(
    f'// DESCENTE GOLF 27Q3Q4 換季款 Early Buy 商品資料（{len(items)} 款色／{len(set(i["style"] for i in items))} 款），tools/build_data.py 產生。價格＝台灣建議售價（TW-SRP 最終）。\n'
    'window.SDR_ITEMS=' + json.dumps(items, ensure_ascii=False) + ';\n')
open(os.path.join(ROOT, 'imgs.js'), 'w').write('window.SDR_IMG=' + json.dumps(IMG) + ';\n')
open(os.path.join(ROOT, 'rp.js'), 'w').write(
    '// 樣品實拍：X2_RP 圖檔鍵→[寬,高]；X2_RPI 款色 id→[[圖檔鍵, 說明]]（訂購色對得上的照片排前面）。tools/build_data.py 產生。\n'
    'window.X2_RP=' + json.dumps(RP) + ';\nwindow.X2_RPI=' + json.dumps(RPI, ensure_ascii=False) + ';\nwindow.X2_RPB={};\n')
print('items', len(items), 'photos', len(RP), 'colors with own photo', sum(1 for d in items if d['id'] in RPI and 'rpNote' not in d),
      'sample-only', sum(1 for d in items if 'rpNote' in d), 'no photo', sum(1 for d in items if d['id'] not in RPI))
print('沒用的照片：', skipped)
print('款式圖借同款：', [d['id'] for d in items if d.get('dollBorrow')])
