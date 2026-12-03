# 把 2XU H2-27 版 index.html／Code.gs 改成 DESCENTE GOLF 27Q3Q4 換季款 Early Buy。重跑安全（只換還沒換過的字串）。
import re, os, sys
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
p = os.path.join(ROOT, 'index.html'); s = open(p, encoding='utf-8').read()

def rep(a, b, n=None):
    global s
    if a not in s:
        if b in s: return
        sys.exit('找不到：' + a[:80])
    s = s.replace(a, b) if n is None else s.replace(a, b, n)

rep('<title>2XU H2-27 正式訂貨</title>', '<title>DESCENTE GOLF 27Q3Q4 換季款 Early Buy</title>')
rep('<b>2XU</b><span>H2-27 正式訂貨</span>', '<b>DESCENTE GOLF</b><span>27Q3Q4 換季款 Early Buy</span>')
# 主題色：深海軍藍
s = re.sub(r'--brand:#[0-9a-f]{6}; --brand-ink:#ffffff; --brand-2:#[0-9a-f]{6};', '--brand:#13284d; --brand-ink:#ffffff; --brand-2:#0a1730;', s)
rep('2XU_H2-27', 'DSG_27Q3Q4_EarlyBuy')
rep('2XU 業務', 'DESCENTE GOLF 業務')
rep("'2xu-admin','2xu-admin'", "'2xu-admin','dsg-admin'")
s = s.replace("'2xu-dev'", "'dsg-dev'").replace("2xu-refreg", "dsg-refreg").replace("'2xu-h227-draft-v1'", "'dsg-27q3q4eb-draft-v1'")
s = re.sub(r"HKEY='[^']*'", "HKEY='dsg-27q3q4eb-sent-v1'", s, count=1)
s = re.sub(r"AKEY='[^']*'", "AKEY='dsg-auth'", s, 1)
rep('`2XU27-${', '`DSGEB27-${')
rep("const HO_BRAND='2XU H2-27', HO_FILE='DSG_27Q3Q4_EarlyBuy', HO_KEY='2xu-ho';",
    "const HO_BRAND='DESCENTE GOLF 27Q3Q4 EARLY BUY', HO_FILE='DSG_27Q3Q4_EarlyBuy', HO_KEY='dsg-ho';")
rep('（2XU 折數未確認，暫沿用 5 折）', '')
rep("const SHEETS = ['Aero','Light Speed','Aero Trail','X Core','Form','Force','Ignition','Signature','Recovery','Vectr','Fluid','Basics','Propel'];",
    "const SHEETS = ['MENS','WOMENS'];")
rep("const MONTH_ORDER = ['Drop 1','Drop 2','Drop 3'];", "const MONTH_ORDER = ['5月','6月','7月','8月','9月'];")
rep("const whenOf=it=>it.drop||'';  // 只顯示 Drop 1／2／3，不換算月份", "const whenOf=it=>it.drop?it.drop+'上市':'';")
# 樣品顏色跟訂購色不同的說明（data.js rpNote）沿用借圖的黃字欄位
rep("const lbList=(it,k)=>", "ITEMS.forEach(i=>{ if(i.rpNote&&!i.rpBorrow) i.rpBorrow=i.rpNote; });\nconst lbList=(it,k)=>")
rep("it.rpBorrow?'【同款實體圖】'+it.rpBorrow:''", "it.rpBorrow?'【實體圖】'+it.rpBorrow:''")
# 卡片標籤：拿掉新款／延續款
rep("${it.season==='新款'?'<span class=\"tag eb\">新款</span>':'<span class=\"tag\">延續款</span>'}", "")
rep("<h4>產地</h4><p>${esc(String(it.fab).replace(/^產地：/,''))}</p>", "<h4>布料與成分</h4><p>${esc(String(it.fab))}</p>")
rep("<h4>商品特色與機能</h4>", "<h4>商品說明</h4>")
# Excel 訂單本欄位
rep("const FIXED=['KEY','No.','款式圖','實體圖','Story','Drop','品類','性別','款號','中文品名','英文品名','顏色','色號','色碼 SKU','新款／延續','Activity','產地','商品概述','商品細節','備註','建議售價(NT$)'];",
    "const FIXED=['KEY','No.','款式圖','實體圖','系列','上市月份','品類','性別','款號','中文品名','英文品名','顏色','色號','色碼 SKU','材質','商品概述','商品細節','備註','建議售價(NT$)'];")
rep("it.sku||'',it.season||'',it.act||'',String(it.fab||'').replace(/^產地：/,''),", "it.sku||'',String(it.fab||''),")
s = s.replace("系列寫成「Story｜Activity」，例如 Aero｜跑步、X Core｜團體運動。", "")
# 資料說明
i0 = s.index('function dataNotes(web){'); i1 = s.index('\n}\n', i0) + 3
s = s[:i0] + r'''function dataNotes(web){
  const nRP=ITEMS.filter(i=>i.hasRP&&!i.rpNote).length, nSm=ITEMS.filter(i=>i.rpNote).length, nDB=ITEMS.filter(i=>i.dollBorrow).length, nSt=new Set(ITEMS.map(i=>i.style)).size;
  return ['價格：顯示台灣建議售價（NT$），金額＝建議售價 × 件數',
    `本次 Early Buy：27Q3Q4 換季款（간절기）${nSt} 款、${ITEMS.length} 款色，7 月上市`,
    `款式圖：原廠訂單表附圖${nDB?`；${nDB} 款色原廠沒附自己顏色的圖，借同款／線稿其他顏色（備註有寫）`:''}`,
    `實體圖：全部款式都有樣品實拍；${nRP} 款色的照片有拍到訂購色，另 ${nSm} 款色只有其他顏色的樣品照（黃字標示，僅供款式參考）`,
    '尺寸：依 DESCENTE GOLF 尺寸，括號內為對應字母尺寸；各色開放尺寸以原廠確認為準',
    '布料與成分：取自原廠主表，標「待確認」的比例以原廠吊牌為準'];
}
''' + s[i1:]
# 系列介紹
i0 = s.index('const SHEET_INTRO={'); i1 = s.index('};', i0) + 2
s = s[:i0] + '''const SHEET_INTRO={
 'MENS':{t:'27Q3Q4 換季款（간절기）男款，7 月上市，接在夏季商品之後、秋冬外套之前。主力是針織短袖 POLO 與丹寧感、亞麻感的短袖 POLO，下身有修身長褲與短褲，顏色以米、黑、海軍藍、咖啡、綠為主。',k:'換季條紋針織短袖 POLO（KP71／KP72）、丹寧感條紋 POLO（TS74）、換季修身長褲（PT71）'},
 'WOMENS':{t:'27Q3Q4 換季款（간절기）女款，7 月上市。以短袖針織上衣、針織背心、無袖罩衫搭配短褲為主，另有一件高領短袖輕外套；條紋與泡泡紗是這一季的重點。',k:'條紋針織短袖上衣（KP72／KP73／KP74）、泡泡紗無袖罩衫＋短褲（SL73＋SP71）、丹寧感高領短袖外套（BL71）'}
};'''+ s[i1:]
rep('系列介紹（2XU H2-27 Story，中文說明由艾盟仕整理）', '系列介紹（中文說明由艾盟仕整理）')
rep("const SZ_ORDER=['XXS','XS','S','M','M1','M2','L','L1','L2','XL','XXL','XXXL','XST','ST','MT','LT','XLT','XXLT','OSFA'];",
    "const SZ_ORDER=['95(M)','100(L)','105(XL)','110(2XL)','80(XS)','85(S)','90(M)','95(L)','76(S)','79(M)','82(L)','85(XL)','88(2XL)','92(3XL)','96(4XL)','61(XS)','64(S)','67(M)','70(L)','73(XL)'];")
s = s.replace('<script src="of.js?v=20261123h"></script>\n', '')
s = re.sub(r'(src="(?:config|data|imgs|rp)\.js)\?v=\w+', r'\1?v=20261203a', s)
s = s.replace("${esc(it.sheet)}・${esc(it.act||'')}", "${esc(it.sheet)}${it.act?'・'+esc(it.act):''}")
s = s.replace("S = {sheet:'Aero'", "S = {sheet:'MENS'")
open(p, 'w', encoding='utf-8').write(s)
left = sorted(set(re.findall(r'.{0,30}(?:2XU|2xu|H2-27|Drop \d|Story).{0,30}', s)))
print('剩下：'); [print(' ', x) for x in left]
