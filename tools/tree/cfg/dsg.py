REPO='/home/claude/dsg-27q3q4-order'; KEY='dsg-27q3q4'
TITLE='DESCENTE GOLF 27Q3Q4 Early Buy 系列樹狀圖'; WM='DESCENTE GOLF'; H1='27Q3Q4 Early Buy 系列樹狀圖'
LINK='https://marcwang13.github.io/dsg-27q3q4-order/'; PDF='DSG_27Q3Q4_EarlyBuy_系列樹狀圖.pdf'
ROOT='DESCENTE GOLF 27Q3Q4'; ROOTSUB='Early Buy 換季款'; COLS=2
SALES_BRAND='DESCENTE GOLF'; SALES_CHAINS=('直營','動力','雷根'); TOP_SALES=[('APP','服裝','#0a3f94')]
FOOT='資料來源：DESCENTE GOLF 27Q3Q4 Early Buy 訂貨系統，2026/12 版。品類銷售佔比＝WHL 系統直營門市＋經銷（動力、雷根）2025/12–2026/11。建議售價＝台灣建議售價（NTD）。角色標籤為艾盟仕內部判斷，供選貨參考。'
G={'男':'男款','女':'女款'}
def series(x):
    c=x['cat']; g=G[x['gen']]
    k='POLO' if 'POLO' in c else '針織上衣' if '針織' in c else 'T恤／上衣' if c in ('T恤','無袖上衣') else '外套' if '外套' in c else '下身'
    return f'{g} {k}'
def intro(name,v):
    return v[0].get('intro','')
SH=lambda s:(lambda x:x['sheet']==s)
BOOKS=[dict(k='m',t='MENS 男款',sub='換季款',season='27Q3Q4',col='#0a3f94',lines=[dict(name='男款',match=SH('MENS'),t='夏末到秋天的換季款：針織 POLO、泡泡紗 POLO、T 恤與長褲。')]),
       dict(k='w',t='WOMENS 女款',sub='換季款',season='27Q3Q4',col='#b0476b',lines=[dict(name='女款',match=SH('WOMENS'),t='女款換季：針織上衣與背心、短褲、外套。')])]
P={
'男款 POLO':dict(role='主力',pos='POLO 佔去年服裝銷售 23%（第一名），針織與泡泡紗 POLO 是這檔主力。'),
'男款 針織上衣':dict(role='補充款',pos='換季針織上衣。'),
'男款 T恤／上衣':dict(role='長銷基本',pos='T 恤佔去年服裝 16%，丹寧感短袖 T。'),
'男款 下身':dict(role='主力',pos='長褲佔去年服裝 23%，跟 POLO 並列第一。'),
'男款 外套':dict(role='補充款',pos='換季外套。'),
'女款 POLO':dict(role='主力',pos='女款 POLO，換季主力。'),
'女款 針織上衣':dict(role='主力',pos='女款針織上衣與背心款最多，換季主力。'),
'女款 T恤／上衣':dict(role='長銷基本',pos='女款短袖 T 與無袖上衣。'),
'女款 下身':dict(role='主力',pos='泡泡紗短褲與裙褲，去年短裙佔服裝 6%。'),
'女款 外套':dict(role='補充款',pos='換季外套。'),
}
