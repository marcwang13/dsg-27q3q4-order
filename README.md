# DESCENTE GOLF 27Q3Q4 換季款 Early Buy（經銷線上訂貨＋Excel 訂單本）

照 2XU H2-27（DSTC 架構）複製：一張卡片＝一款（同款多色），性別／大類／系列篩選，尺寸格填數量，下單總覽，Excel 訂單本（含款式圖、實體圖）匯出／匯入，Apps Script 收單。交接規則看 `marcwang13/dst-27fw-main-order` 的 `ORDER_SYSTEMS_HANDOFF.md`（唯一正本）。

- 範圍：27Q3Q4 換季款（간절기）APP 18 款、38 款色，7 月上市
- 價格：只顯示台灣建議售價（原廠表「TW-SRP 最終 (NTD)」），不顯示韓國價
- 尺寸：男上身 95–110、女上身 80–95、男下身 76–96、女下身 61–73，括號為台灣系統的字母尺寸
- 分頁：MENS、WOMENS

## 檔案
| 檔案 | 說明 |
|---|---|
| `index.html` | 前台。由 2XU 版經 `tools/adapt_from_2xu.py` 改成 DSG 版（之後的小調整直接改在檔案上） |
| `config.js` | `SUBMIT_URL` 留空＝傳單模式 |
| `data.js`／`imgs.js`／`rp.js`／`big/` | `tools/build_data.py` 產生 |
| `apps-script/Code.gs` | 收單程式（品牌字串、尺寸順序、上市月份欄已改 DSG） |

## 重產資料
```
python3 tools/build_data.py <DSG_27Q3Q4_PREORDER_APP.xlsx> "<SAMPLE PHOTO 資料夾>" tools/ivyg_from_linesheet.jpg
```
- 款式圖＝原廠 APP 分頁內嵌圖。DS32MFKP73 DGRG 原廠沒附圖，借 MNTG；DS32WFBL71 IVYG 用原廠線稿 PDF 的 LBEG 圖（`tools/ivyg_from_linesheet.jpg`），備註都有寫。
- 實體圖＝Marc 給的 SAMPLE PHOTO（樣品實拍），長邊 2000px q88。照片對應寫在 `build_data.py` 的 `PHOTOS`：照片有拍到訂購色的排前面；只有別色樣品的款色加黃字「樣品顏色跟這個訂購色不同」。`DROP/` 資料夾是沒開訂的樣品，不用。
- 商品說明、布料、成分：原廠「메인리스트」分頁（원단명、혼용률），中文由艾盟仕整理；比例有疑問的標「待確認」。

## 變更紀錄
- 2026-12-03（Claude）：初版建置。
- 2026-12-03（Claude）：接上收單後台（Apps Script 部署 v1）；卡片加「商品介紹」與「26 年類似款對照」（`build_data.py` 的 INTRO／R26，圖取自 WHL `site/images/photo`）；放大檢視右下角加放大／縮小／下載（滾輪、拖曳、雙擊）。
- 2026-12-03（Claude）：下單教學影片 2 分 08 秒（小E DSG 海軍藍 #3d64b0），製作腳本在 `tools/video/`（cap.py 拍畫面→tts.py 旁白→render.py 出片），影片檔不進 repo。
- 2026-12-10（Claude）：收單後台修好上線（Apps Script 部署 v3，網址不變，config.js 填回 SUBMIT_URL）。雷根（大巨蛋、新崛江）、動力（新竹巨城、台中LaLaport）用 Excel 訂單本下單，業務代轉：在編輯器跑一次性函式 `importOffline1210` 寫成兩張連鎖分店單 DSGEB27-X-LG（47 件 361,360）、DSGEB27-X-DL（24 件 174,720），不寄信。這個函式留在線上 Code.gs 內，repo 版沒放訂單資料。

