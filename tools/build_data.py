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

# 商品介紹（卡片「商品介紹」框）：intro 一段＋pts 重點。依原廠線稿、品名與主表布料整理（2026-12-03）
INTRO = {
 'DS32MFKP71': ('夏末換季用的針織短袖 POLO。胸前到袖口是一整片寬版橫條紋，配色從領口延伸到袖子，下半身留白、下襬羅紋收邊，版型落在合身與寬鬆之間，單穿就很有份量。嫘縈混紡紗線摸起來滑順，比一般 POLO 更有垂墜感。',
                ['寬版配色橫條紋＋素面下身，上半身視覺集中', '嫘縈混紡針織，觸感滑順、有垂墜感', '羅紋下襬與袖口，穿起來不會鬆垮', '搭 PT71 修身長褲是最順的一套']),
 'DS32MFKP72': ('跟 KP71 同一個系列，改成全身細橫條紋。棉混紡紗線，織目比 KP71 紮實，看起來更有休閒針織衫的感覺，前短門襟三顆扣。',
                ['全身細條紋，綠、咖啡兩色都偏秋天色調', '棉 55％混紡，紮實好照顧', '前短門襟、羅紋下襬', '想要條紋但不要太跳，選這款']),
 'DS32MFKP73': ('胸前斜紋圖紋拼接的針織短袖 POLO，背面素面，身側有分割線。顏色比 KP71／72 淺、偏夏天，適合 7、8 月還熱的時候穿。',
                ['胸前斜紋圖紋拼接，背面素面', '嫘縈混紡針織，透氣不悶', '線稿只有薄荷綠與白色，深灰色（DGRG）沒有線稿', '7、8 月上市後就能穿']),
 'DS32MFTS74': ('看起來像丹寧的泡泡紗短袖 POLO，布面有細條紋。泡泡紗不貼身、有彈性，揮桿不卡；領片與門襟做出對比細節，白色款是條紋泡泡紗。',
                ['泡泡紗布料，不貼身、透氣', '彈性纖維 14％（白色 6％），活動方便', '丹寧感外觀，比素面 POLO 有層次', '可跟 SP72 短褲同材質成套']),
 'DS32MFTS75': ('丹寧感麻花紋布料的短袖 POLO，彈性纖維比例高（18％），穿起來很服貼也很好動。前身有細線條分割，背面素面。',
                ['丹寧感麻花紋布料', '彈性纖維 18％，系列裡彈性最好', '海軍藍、淺藍兩色', '適合想要合身、好活動的客人']),
 'DS32MFTS76': ('亞麻質感織紋的短袖 POLO，淺灰款配深色領片與袖口滾邊，咖啡款是同色系細條紋。100％聚酯纖維，好整理、不易皺。',
                ['亞麻感織紋，看起來清爽', '對比色領片與袖口滾邊', '100％聚酯纖維，不易皺好整理', '換季期間單穿或內搭都可以']),
 'DS32MFNS71': ('丹寧感布料的圓領短袖 T 恤，袖子與前身做異材質拼接，版型略寬。可以單穿，也可以穿在外套裡面。',
                ['圓領、略寬版型', '袖子拼接，白色款是條紋拼接', '聚酯纖維加 6％彈性纖維', '想要非 POLO 領的客人可推這款']),
 'DS32MFPT71': ('換季用的修身長褲，尼龍混紡加少量彈性纖維，腰頭兩側有配色細節。米色、海軍藍兩色，都好搭這一季的上衣。',
                ['修身版型（Slim-Fit）', '尼龍 50％／聚酯 47％／彈性纖維 3％', '腰頭兩側有配色細節', '跟 KP71／KP72／TS74 都能配成一套']),
 'DS32MFSP72': ('丹寧感泡泡紗短褲，跟 TS74 同材質，可以成套穿。前後都有口袋，腰頭有配色細節。',
                ['丹寧感泡泡紗', '跟 TS74 POLO 同材質可成套', '前後口袋', '成分比例原廠還沒寫清楚，以吊牌為準']),
 'DS32WFBL71': ('高領短袖的輕外套，前面全開拉鍊，袖子是寬鬆的落肩袖，下襬抽繩可以收。背面有 Descente 字樣。換季時罩在短袖外面，擋風也擋太陽。',
                ['高領＋全開拉鍊', '下襬抽繩可調整寬鬆度', '100％聚酯纖維，輕薄', '象牙白款原廠線稿是淺米色（LBEG），顏色以實品為準']),
 'DS32WFKV71': ('翻領套頭的針織背心，胸前橫條紋配色，背面有 Descente 字樣。可以疊在短袖 POLO 或長袖外面，一件就把整套的層次做出來。',
                ['翻領套頭針織背心', '胸前條紋配色、背面字樣', '可疊穿在 POLO 或長袖外面', '100％聚酯纖維']),
 'DS32WFKP72': ('短袖翻領的針織套頭衫，全身細條紋，對比色領片，下襬開衩。嫘縈混紡紗線，穿起來柔軟有垂墜感。',
                ['短袖翻領、對比色領片', '全身細條紋，下襬開衩', '嫘縈 83％混紡，柔軟有垂墜感', '咖啡、淺粉兩色']),
 'DS32WFKP73': ('網眼直條紋的針織短袖上衣，小翻領開襟，袖口與下襬羅紋。網眼織法透氣，夏末穿不悶。',
                ['網眼直條紋，透氣', '開襟小翻領', '嫘縈＋PBT 混紡，有彈性', '薄荷綠、海軍藍兩色']),
 'DS32WFKP74': ('半拉鍊披肩領的橫條紋針織衫，下襬兩側有鈕扣裝飾。棉混紡紗線，條紋配色清爽。',
                ['半拉鍊＋披肩領', '橫條紋配色，下襬鈕扣裝飾', '棉 55％／聚酯 45％', '象牙白、薄荷綠兩色']),
 'DS32WFNS71': ('涼感針織拼接的圓領短袖 T 恤，袖口條紋、下襬撞色，前身有細線條裝飾。布料偏涼，7、8 月穿剛好。',
                ['涼感針織拼接', '袖口條紋、下襬撞色', '嫘縈 83％混紡', '白色、淺粉兩色']),
 'DS32WFSL73': ('領巾綁帶領口的泡泡紗無袖罩衫，半拉鍊開口，下襬鬆緊收口。可以罩在短袖外面，也可以單穿。',
                ['領巾綁帶領口', '泡泡紗、半拉鍊', '下襬鬆緊收口', '跟 SP71 短褲成套最好賣（樣品照就是這樣搭）']),
 'DS32WFSP71': ('泡泡紗短褲，前面有褶襉，穿起來有裙子的輪廓。薄荷綠款有大口袋，咖啡、海軍藍款是素面。',
                ['泡泡紗、前褶襉', '輪廓接近褲裙', '三色：薄荷綠、咖啡、海軍藍', '跟 SL73 無袖罩衫成套']),
 'DS32WFSP72': ('丹寧感布料的百慕達長度短褲，長度到膝上，後口袋有滾邊。尼龍混紡加彈性纖維，好活動。',
                ['百慕達長度（膝上）', '丹寧感布料', '彈性纖維 9％', '後口袋滾邊細節']),
}
# 26 年類似款（價差對比 Excel 挑的對照款）：(款號, 季, 中文品名, 26 年台灣建議售價, WHL 圖檔, 是否同品號前代)
R26 = {
 'DS32MFKP71': [('DR32MFKP71','26FW','條紋Y領短袖針織衫',9200,None,1),('DR32MFKP72','26FW','條紋Y領短袖針織衫',8400,'DR32MFKP72-BRWG',0)],
 'DS32MFKP72': [('DR32MFKP72','26FW','條紋Y領短袖針織衫',8400,'DR32MFKP72-BRWG',1)],
 'DS32MFKP73': [('DR32MFKP72','26FW','條紋Y領短袖針織衫',8400,'DR32MFKP72-CHAG',0),('DR32MFKP71','26FW','條紋Y領短袖針織衫',9200,None,0)],
 'DS32MFTS74': [('DR31MFTS74','26FW','One-Point Y領短袖T恤',7000,'DR31MFTS74-GRNG',0)],
 'DS32MFTS75': [('DR32MFTS81','26FW','梭織拼接Y領短袖T恤',7200,'DR32MFTS81-NAVG',0)],
 'DS32MFTS76': [('DR22MFTS4T','26SS','亞麻感Y領短袖T恤',8200,'DR22MFTS4T-MLGG',0)],
 'DS32MFNS71': [('DR12MFNS31','26SS','Premium Woven 圓領短袖T恤',6800,None,0)],
 'DS32MFPT71': [('DR32MFPT84','26FW','換季修身長褲',7800,'DR32MFPT84-LGYG',0),('DR32MFPT71','26FW','織紋錐形長褲',8400,'DR32MFPT71-CHAG',1)],
 'DS32MFSP72': [('DR32MFSP71','26FW','泡泡紗短褲',6000,'DR32MFSP71-BLKG',0)],
 'DS32WFBL71': [('DR31WFBL71','26FW','高領短袖外套',10800,'DR31WFBL71-LBEG',0)],
 'DS32WFKV71': [('DR32WFKV71','26FW','網眼罩衫針織背心',7800,'DR32WFKV71-BWTG',1)],
 'DS32WFKP72': [('DR32WFKP72','26FW','條紋翻領套頭衫',9200,'DR32WFKP72-BWTG',1)],
 'DS32WFKP73': [('DR32WFKP73','26FW','格紋翻領套頭衫',8800,'DR32WFKP73-LGYG',1)],
 'DS32WFKP74': [('DR32WFKP72','26FW','條紋翻領套頭衫',9200,'DR32WFKP72-NAVG',0),('DR12WFKP38','26SS','翻領短袖針織衫',9500,None,0)],
 'DS32WFNS71': [('DR22WFTL43','26SS','涼感針織拼接翻領T恤',8500,'DR22WFTL43-LPKG',0)],
 'DS32WFSL73': [('DR12WFSL39','26SS','點點拼接無袖罩衫',6500,'DR12WFSL39-BLKG',0)],
 'DS32WFSP71': [('DR32WFSP71','26FW','織紋短褲',7000,'DR32WFSP71-NAVG',1),('DR22WFSP52','26SS','泡泡紗大口袋短褲',6500,'DR22WFSP52-NAVG',0)],
 'DS32WFSP72': [('DR22WFSP41','26SS','ACMT 短褲',7800,'DR22WFSP41-BLKG',0)],
}
# 26 年款官方商品圖：DESCENTE 韓國官網 CDN img.dk-on.com（款號＋色號完全一致才收），原圖放 tools/r26_src/<款號>-<色號>.jpg
R26_SRC = os.path.join(ROOT, 'tools', 'r26_src')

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
RPD = {}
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
    d['intro'], d['pts'] = INTRO[style]
    r26 = []
    for st, se, zh2, pr, ph, pre in R26.get(style, []):
        fs = sorted(glob.glob(os.path.join(R26_SRC, st + '-*.jpg')))
        if ph: fs.sort(key=lambda f: 0 if os.path.basename(f)[:-4] == ph else 1)
        keys, cols = [], []
        for f in fs:
            cc2 = os.path.basename(f)[:-4].split('-')[1]; k = 'r26_' + st + '_' + cc2
            if k not in RPD:
                im, b = to_jpg(Image.open(f), 900, 88); open(os.path.join(BIG, k + '.jpg'), 'wb').write(b); RPD[k] = list(im.size)
            keys.append(k); cols.append(cc2)
        r26.append({'style': st, 'season': se, 'zh': zh2, 'price': pr, 'imgs': keys, 'cols': cols, 'pre': pre})
    d['r26'] = r26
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
RP, RPI = dict(RPD), {}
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
