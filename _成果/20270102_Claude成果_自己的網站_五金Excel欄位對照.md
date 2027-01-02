# 五金製品與攤位材料：Excel 母表對照

底稿是雲端硬碟的「20270102_材料與五金製品總表.xlsx」，網站只讀 `shop/data/` 的五個公開 JSON。

1. 在母表新增或修改，下載 xlsx。
2. `python3 _tools/catalog.py check 母表.xlsx`：只校驗，列出會改哪幾筆。
3. `python3 _tools/catalog.py export 母表.xlsx`：全部通過才寫入 JSON；有錯會列出工作表、編號和原因，一個檔都不寫。
4. `python3 _tools/test_catalog.py 母表.xlsx`：確認不該公開的圖和欄位沒有跑出來。母表筆數變了，要一起改測試裡的筆數。
5. 看過再上線。列表、單品和詢價清單會一起更新，不必改網頁。

不必安裝套件。母表、原照都不要放進這個公開 repo；放了，第 2、3 步會停下。

## 固定規則

- **編號**：原有編號不改、不重用、不刪除。少一個就停。
- **分類**：母表分類碼加名稱一起認，網站用自己的固定編號，對照在 `_tools/site-map.json`。新分類要先加一列，用沒用過的 cat 編號。
- **價格**：一個數字才是參考價。`35–1160` 這種匯成 `priceRange`，留原文字、上下限、幣別和計價範圍，不進小計；沒寫計價範圍就停。
- **規格**：以「規格明細（原值）」為準，和「螺絲五金規格」逐列核對，不一致就停。在「螺絲五金規格」加一列新長度、原規格明細留空，會自動補進去。
- **實物原圖**：三項都有才顯示：`publish_status`＝可發布、`授權依據`有填、檔案在 `shop/photos/`。否則只連到來源頁。授權依據的內容不匯出。
- **LUT 圖**：`lut_status`＝已完成、`publish_status`＝可發布、檔案在 `shop/images/`，才換成新圖。
- **攤位關聯**：`publish_status`＝可發布、`relation_status` 不是待核對、有證據，才連到指定品項。`component_id` 填攤位材料的列編號，例 atlas-007-m01。
- **其他**：對照表以外的欄位和工作表都不匯出，執行時只列出名稱。欄名改了會停，改 `_tools/catalog.py` 的 `MASTER`。

## 分類對照中要注意的

| 母表 | 網站 | 說明 |
|---|---|---|
| CAT-06-06 歷史五金刊登 | cat-25 | 沿用原編號 |
| CAT-06-06 木螺絲 | cat-26 | 母表和上一列共用同一碼 |
| CAT-06-07 不鏽鋼角鐵 | cat-27 | 新 |
| CAT-06-08 凸緣帽 | cat-28 | 新 |
| （母表還沒有）腳輪與輪架 | cat-29 | 放 X4；母表目前在 CAT-06-05 不鏽鋼圓管與接頭 |

## 母表還沒有、暫存在 repo 的資料

| 資料 | 位置 | 移進母表的方法 |
|---|---|---|
| 攤位材料 74 列（`source` 都標「舊來源」） | `shop/data/stall-materials.json` | 加「攤位材料」工作表，逐列核對後改填新來源 |
| 現有 LUT 圖登記 30 張 | `shop/data/images.json` | 加「圖片」工作表 |
| 品類縮圖、優先搜尋詞、LUT 待補原因、優先長度、來源代號 | `_tools/site-map.json` | 先留在這裡 |
| 授權依據 | 沒有 | 「網站母表鍵值」加一欄 |

`python3 _tools/catalog.py template 五張表.xlsx` 會產生「攤位材料」和「圖片」兩張工作表，欄名可以直接用。

### 品類 → `shop/data/categories.json`

| Excel 欄名 | JSON 鍵 | 填法 |
|---|---|---|
| 品類編號 | `id` | 固定不改，例 cat-01 |
| 大類 | `group` | 列的先後就是網站順序 |
| 品類 | `name` | 不可重複 |
| 實物圖鍵 | `photoKey` | 對到「圖片」表；留白＝待補 |
| LUT圖鍵 | `lutKey` | 對到「圖片」表；留白＝待補 |

### 品項 → `shop/data/items.json`

| Excel 欄名 | JSON 鍵 | 填法 |
|---|---|---|
| 編號 | `id` | 固定不改、不重用、不刪除 |
| 資料類型 | `kind` | original／historical／supplement／hardware |
| 品類 | `category` | 對到「品類」表 |
| 品名 | `title` |  |
| 別名 | `aliases` | 用；分開 |
| 優先搜尋詞 | `topFor` | 搜這個詞時排最前 |
| 供應商 | `supplier` |  |
| 材料 | `material` |  |
| 尺寸 | `dimension` | 文字，或 { } 開頭的 JSON |
| 原尺寸文字 | `originalDimensions` |  |
| 尺寸性質 | `dimensionNature` |  |
| 用途 | `usage` |  |
| 來源網址 | `source` | https 開頭 |
| 來源日期 | `sourceDate` |  |
| 核對狀態 | `verification` |  |
| 其他來源 | `sourceList` | [{id,label,url}] |
| 參考價 | `price` | 新台幣，單一數字；不知道就留白 |
| 價格範圍 | `priceRange` | {text,min,max,currency,unit}；包裝總價的區間，不能當單價 |
| 價格日期 | `priceDate` |  |
| 價格性質 | `priceScope` |  |
| 包裝價 | `priceOptions` | [{count,totalTwd,unitTwd}] |
| 另筆紀錄 | `latestObservation` |  |
| 型錄實例 | `purchaseNotes` |  |
| 供貨說明 | `availability` |  |
| 限制 | `limits` |  |
| 代表款 | `representative` | 是／否 |
| 原圖來源頁 | `photoPage` | 圖還不能公開時，連到看得到原圖的商品頁；留白＝沒找到原圖 |
| 實物圖鍵 | `photoKey` | 對到「圖片」表；留白＝待補，不借用別張 |
| LUT圖鍵 | `lutKey` | 這一筆自己的圖；留白就借用品類的圖並標「同類」 |
| LUT待補原因 | `lutPending` | 填了就不借用品類的圖，改標待補 |

### 規格 → `shop/data/specs.json`

| Excel 欄名 | JSON 鍵 | 填法 |
|---|---|---|
| 編號 | `itemId` | 對到「品項」表，一種尺寸一列 |
| 序 | `no` | 同一品項內的順序 |
| 公稱牙徑 | `size` |  |
| 型號 | `product` |  |
| 原廠料號 | `partNo` |  |
| 牙距mm | `pitchMm` |  |
| 對邊mm | `wrenchMm` |  |
| 長度例mm | `lengthExamplesMm` | 用、分開 |
| 優先長度mm | `preferredLengthMm` | 規格表會標「本研究優先」 |
| 頭徑mm | `headDiameterMm` |  |
| 頭高mm | `headHeightMm` |  |
| 頭徑上限mm | `headDiameterMaxMm` |  |
| 頭高上限mm | `headHeightMaxMm` |  |
| 內徑mm | `innerDiameterMm` |  |
| 外徑mm | `outerDiameterMm` |  |
| 厚度mm | `thicknessMm` |  |
| 長臂mm | `lengthExampleMm` |  |
| 短臂mm | `shortArmMm` |  |
| 寬mm | `widthMm` |  |
| 深mm | `depthMm` |  |
| 最低高mm | `heightMinMm` |  |
| 最高高mm | `heightMaxMm` |  |
| 工作高mm | `workingHeightMm` |  |
| 輪徑mm | `wheelDiameterMm` |  |
| 原廠整體尺寸mm | `catalogDimensionMm` |  |
| 展示寬in | `displayWidthIn` |  |
| 展示高in | `displayHeightIn` |  |
| 外寬in | `outsideWidthIn` |  |
| 外高in | `outsideHeightIn` |  |
| 外深in | `outsideDepthIn` |  |
| 構件 | `components` |  |
| 接頭 | `joint` |  |
| 原始單位 | `sourceUnit` |  |
| 來源代號 | `sourceIds` | 只列「其他來源」中適用這個尺寸的 id；留白＝全部 |

### 圖片 → `shop/data/images.json`

| Excel 欄名 | JSON 鍵 | 填法 |
|---|---|---|
| 圖鍵 | `key` | 例 photo-S2、lut-S2、lut-cat-01 |
| 圖別 | `set` | photo 實物圖／lut 自有 LUT 圖 |
| 檔案 | `src` | photos/… 或 images/…，從 shop/ 算起 |
| 來源網址 | `from` | 實物圖必填來源網址或來源說明 |
| 來源說明 | `credit` |  |
| 依據 | `evidence` |  |
| 不確定處 | `unknown` |  |
| 圖片說明 | `scope` |  |
| 外形參考 | `refs` | 用；分開 |
| 可公開 | `publish` | 只有「是」會匯出；調查原照、未授權商品圖填否 |

### 攤位材料 → `shop/data/stall-materials.json`

| Excel 欄名 | JSON 鍵 | 填法 |
|---|---|---|
| 列編號 | `id` | 固定不改，例 atlas-007-m01 |
| 攤位編號 | `stall` | atlas-001 起 |
| 分類 | `group` | 支承、容器、遮蔽… |
| 名稱 | `name` |  |
| 材質 | `material` | 只寫看得出來的 |
| 照片可見數量 | `qty` |  |
| 同類品類 | `category` | 對到「品類」表；沒有同類就留白 |
| 指定品項 | `itemId` | 已確認是哪一筆才填品項編號 |
| 待確認 | `pending` | 例：型號、材質 |
| 構件編號 | `ref` |  |
| 清單名稱 | `quoteName` | 填了就進這一攤的示範詢價清單 |
| 資料來源 | `source` | 舊來源｜…＝母表建立前的判讀；併入母表後改填新來源 |

### 母表「材料與五金製品總表」

| 工作表 | 欄名 | 到哪裡 |
|---|---|---|
| 規格總表 | ID | `id` |
| 規格總表 | 來源類型 | `kind` |
| 規格總表 | 產品類型 | `category` |
| 規格總表 | 製品名稱 | `title` |
| 規格總表 | 別名 | `aliases` |
| 規格總表 | 供應商 | `supplier` |
| 規格總表 | 材料 | `material` |
| 規格總表 | 規格／尺寸 | `dimension` |
| 規格總表 | 原規格 | `originalDimensions` |
| 規格總表 | 尺寸性質 | `dimensionNature` |
| 規格總表 | 用途 | `usage` |
| 規格總表 | 原始來源 | `source` |
| 規格總表 | 原查核日期 | `sourceDate` |
| 規格總表 | 原查核狀態 | `verification` |
| 規格總表 | 補充來源（原值） | `sourceList` |
| 規格總表 | 原價 NT$ | `price` |
| 規格總表 | 價格日期 | `priceDate` |
| 規格總表 | 計價範圍 | `priceScope` |
| 規格總表 | 價格選項（原值） | `priceOptions` |
| 規格總表 | 最新觀察（原值） | `latestObservation` |
| 規格總表 | 採購說明 | `purchaseNotes` |
| 規格總表 | 供應狀態 | `availability` |
| 規格總表 | 界線 | `limits` |
| 規格總表 | 規格優先 | `representative` |
| 規格總表 | 分類 | 只核對大類 |
| 規格總表 | 規格明細（原值） | 規格表 |
| 規格總表 | 本次網頁 | `photoPage` |
| 規格總表 | 原圖網址 | 只看有沒有原圖，網址不匯出 |
| 網站母表鍵值 | material_id | 核對、核准用，不匯出 |
| 網站母表鍵值 | category_id | 核對、核准用，不匯出 |
| 網站母表鍵值 | category | 核對、核准用，不匯出 |
| 網站母表鍵值 | title | 核對、核准用，不匯出 |
| 網站母表鍵值 | original_image_key | 核對、核准用，不匯出 |
| 網站母表鍵值 | original_image_status | 核對、核准用，不匯出 |
| 網站母表鍵值 | lut_image_key | 核對、核准用，不匯出 |
| 網站母表鍵值 | lut_status | 核對、核准用，不匯出 |
| 網站母表鍵值 | publish_status | 核對、核准用，不匯出 |
| 螺絲五金規格 | ID | `id` |
| 螺絲五金規格 | 長度 mm | `lengthExamplesMm` |
| 螺絲五金規格 | 螺紋 | `size` |
| 螺絲五金規格 | 產品 | `product` |
| 螺絲五金規格 | 料號 | `partNo` |
| 螺絲五金規格 | 螺距 mm | `pitchMm` |
| 螺絲五金規格 | 扳手 mm | `wrenchMm` |
| 螺絲五金規格 | 頭徑 mm | `headDiameterMm` |
| 螺絲五金規格 | 頭高 mm | `headHeightMm` |
| 螺絲五金規格 | 內徑 mm | `innerDiameterMm` |
| 螺絲五金規格 | 外徑 mm | `outerDiameterMm` |
| 螺絲五金規格 | 厚 mm | `thicknessMm` |
| 螺絲五金規格 | 短臂 mm | `shortArmMm` |
| 螺絲五金規格 | 原規格明細 | 核對規格明細 |
| 攤位材料關聯 | relation_id | 核對、核准用，不匯出 |
| 攤位材料關聯 | stall_id | 核對、核准用，不匯出 |
| 攤位材料關聯 | material_id | 核對、核准用，不匯出 |
| 攤位材料關聯 | component_id | 核對、核准用，不匯出 |
| 攤位材料關聯 | photo_or_evidence | 核對、核准用，不匯出 |
| 攤位材料關聯 | relation_status | 核對、核准用，不匯出 |
| 攤位材料關聯 | publish_status | 核對、核准用，不匯出 |
