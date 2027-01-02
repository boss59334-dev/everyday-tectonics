# 五金製品與攤位材料：Excel 欄位對照

Excel 是底稿，網站只讀 `shop/data/` 的五個公開 JSON。加資料的順序：

1. 在 Excel 新增或修改。
2. `python3 _tools/catalog.py export 底稿.xlsx`：校驗通過才寫入 JSON；有錯會列出工作表、編號和原因，一個檔都不寫。
3. 開 PR 看過再上線。列表、單品、攤位圖下的材料和詢價清單會一起更新，不必改網頁。

`python3 _tools/catalog.py template 底稿.xlsx` 可以用目前的 493 筆產生一份同欄位的底稿。不必安裝套件。

## 固定規則

- 493 筆的編號（S2、F01、X1…）固定不改、不重用、不刪除。缺了任何一個，匯出會停下。
- 實物圖和 LUT 圖分兩個鍵。實物圖只放這一筆自己的圖；LUT 圖可以借用品類的圖，網站標「同類」。
- 材質或形式不合就填「LUT待補原因」，網站顯示「LUT 圖待補」。
- 圖片的「可公開」填「是」才會匯出。調查原照、未授權商品圖填「否」，JSON 裡不會出現檔名。
- 對照表以外的欄位不會匯出。Excel 底稿不要放進這個公開 repo。
- 規格表填「待查」＝有這個欄位但還沒查到；留白＝這一筆沒有這個欄位。
- 攤位材料先連到同類；確認是哪一筆後，在「指定品項」填編號，就會直接連到那一筆。

## 更新版 Excel 到了之後要做的對照

- 工作表名或欄名不同：只改 `_tools/catalog.py` 最上面的 `TABLES`。
- 33 張網站原照、74 張既有商品圖：逐張登記到「圖片」表，填來源和可公開；可公開的檔案放 `shop/photos/`，再把圖鍵填進「品項」的「實物圖鍵」。
- 新的 LUT 圖：放 `shop/images/`，登記後填「LUT圖鍵」，同時清掉那一筆的「LUT待補原因」。

## 欄位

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
| 參考價 | `price` | 新台幣；不知道就留白 |
| 價格日期 | `priceDate` |  |
| 價格性質 | `priceScope` |  |
| 包裝價 | `priceOptions` | [{count,totalTwd,unitTwd}] |
| 另筆紀錄 | `latestObservation` |  |
| 型錄實例 | `purchaseNotes` |  |
| 供貨說明 | `availability` |  |
| 限制 | `limits` |  |
| 代表款 | `representative` | 是／否 |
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
