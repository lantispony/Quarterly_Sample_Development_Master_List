專案類型：公司

# CLAUDE.md — 季度開發樣品總表自動填表

> **【必做】每次改完程式、跳完版號、commit＋push 之後，立刻把這一版寫進「專案詳細紀錄」，不用等使用者開口：**
> `python D:\AI\shared_tools\add_tool_log.py --tool "每季開發銷樣樣品總表" --version X.Y.Z --type 新增功能|錯誤修改|其他 --item "第一條說明" --item "第二條說明"`
> 一次 commit 一筆，不要累積到最後批次補。找不到工具名稱時先回報使用者，不要自己建立。細節見 `D:\AI\personal_engineering_standards.md` 的「每次改完的專案詳細紀錄寫入規則」。
> **跨專案提醒**：如果使用者在這個專案裡提出的工作或修改其實屬於別的專案，開工前先停下來提醒（說明屬於哪個專案、目前在哪個專案，請使用者選在哪裡處理），並照那個專案記版本與紀錄；規則見 `D:\AI\personal_engineering_standards.md` 的「跨專案工作的提醒」。
> **回答語言**：回答使用者的問題、說明與回報一律使用繁體中文（程式碼、指令、檔名可保留英文）；規則見 `D:\AI\personal_engineering_standards.md` 的「回答語言」。
> **工具畫面規範**：畫面上不放說明文（標題副標、上傳區小字、選項解釋都不要）；最上面的 top 一律照 `D:\AI\參考素材\工具頂部列_圖1.webp`（只有右上角「線上版徽章＋下載離線版」，左邊空白）；規則見 `D:\AI\personal_engineering_standards.md` 的「工具畫面不放說明文」「工具頂部列（top）定案」。 圖示（icon）只能用線框式（SVG outline），不用 emoji；見「圖示（icon）只用線框式」。 整合／轉換按鈕按下後不自動下載，下載只由獨立下載鈕負責，且下載要讓使用者自選儲存位置；見「整合／轉換按鈕不自動下載」。 另外：工具會被入口頁用跨網域 iframe 嵌入，所有下載／儲存／選檔功能都要在 iframe 裡也能用（showSaveFilePicker 等在跨網域 iframe 會被擋，iframe 內直接走傳統下載，不跳英文錯誤）；見「所有工具都要能在入口頁的跨網域 iframe 裡正常使用」。 提醒：工具名稱下方的專案英文名稱（.title-en）不是說明文，移除說明文時不可刪掉它。 位置：英文名稱放在工具名稱與標題下方分隔線之間（線的上方），不是線的下方。
> **工具名稱下方放專案英文名稱**：本專案的英文名稱是 `Quarterly_Sample_Development_Master_List`（專案總表 CT-26007）；在工具標題（`h1`）正下方用小字逐字顯示，既有畫面下次開啟本專案時加上；規格見 `D:\AI\personal_engineering_standards.md` 的「工具名稱下方放專案英文名稱」。


> 版本號規則、命名規則、CSS Design Token、版本標籤格式、線上+離線雙軌部署等跨專案通用規範，
> 見 `D:\AI\personal_engineering_standards.md`，本文件只寫這個專案特有的東西。

**目前狀態：`1.3.0` 已實作完成，34 份真實 PDF＋3 份真實 ANNI Excel＋5 份新批 VANESSA/VERA PDF
＋4 份新批 Nordstrom Rack 顏色配色規格 Excel（CAMPBELL/GLENN/HOLLEY/PEMBROKE 8.21.26）
都端到端驗證通過（2026-08-26）。**
**`1.2.0` 起不分公司統一用同一份模板**（業務提供、取代原本 PDF／Excel 各自專用的兩份），
**`1.2.1` 修正鞋圖裁切誤切腳踝帶的 bug**，**`1.2.2` 是「清空已選/開始處理」按鈕列跟下方
「處理結果」卡片之間加 20px 間距的 UI 微調**，**`1.3.0` 讓 Excel 路線支援一個頁籤多個色號
分列＋CAD ONLY 色號排除**，細節見第 4 節「統一模板」跟第 7 節版本歷史。
規格見 `樣品總表自動填表_規格書.md`。第 2 節的函式名稱已對照實際程式碼校正過。

**驗證方式（要重跑時照這個做）**：開發機沒有 Python/Node，`file://` 也沒辦法把檔案送進上傳流程，
所以是起一個 PowerShell TcpListener 靜態伺服器把專案資料夾服務在 `127.0.0.1:8123`，
用瀏覽器 `fetch()` 那 34 份 PDF 組成 `File` 物件直接呼叫 `handlePdfFiles()`，
產出的 xlsx 再 `POST` 回伺服器寫到硬碟、用 Excel COM 開起來核對。
腳本就是專案裡的 `verify_local_server.ps1`（PowerShell 5.1 要用 UTF-8 BOM 存檔，否則中文路徑會亂碼）。

**手動呼叫 `buildXlsxBlob()` 測試時，`images` 陣列一定要先算好 `im.row`**：正常流程裡
`im.row`（圖片錨定的列號）是 `doDownload()` 在呼叫 `buildXlsxBlob()` 之前才算的
（`im.rowStart+Math.floor((im.rowEnd-im.rowStart)/2)`），`handlePdfFiles()` 回傳的
`images` 陣列裡 `row` 一律是初始值 `0`。如果測試腳本繞過 `doDownload()` 直接把
`result.images` 塞給 `buildXlsxBlob()`，會产生 `<xdr:row>-1</xdr:row>` 這種負數列號，
Excel 開檔時直接報 `COMException`／`無法取得類別 Workbooks 的 Open 屬性`，
而且錯誤訊息完全看不出是列號的問題——`1.0.11` 開發時就在這裡繞了一大圈，
一路懷疑到合併儲存格的 XML 邏輯，最後才發現是測試腳本自己沒算 `im.row`。
之後手動測試務必比照 `doDownload()` 先算好 `row` 再傳進去。

---

## 1. 專案速覽（30 秒版）

單檔 HTML 離線工具，給彰帝制鞋內部使用。支援兩條輸入路線，**同一個上傳區依副檔名自動判斷、
共用畫面，不支援同批混搭**（業務確認不會混）：

1. **PDF 路線**（Caleres / Naturalizer）：一批 **Tech Pack BOM PDF**（`ProductSpec_*.pdf`），
   用 pdf.js 座標式解析抓出款號、客人號碼、楦頭號、鞋面材料、顏色、鞋圖，**同型体多份 PDF 會
   合併成一組**（多配色分列、共用序號）
2. **Excel 路線**（Nordstrom ANNI，`1.1.0` 新增）：一批 **Tech Pack Excel**（label:value 逐列
   表單，一個檔案可能含多個可見頁籤，每個頁籤獨立一列、**不分組**），從 `BRAND:`／`SEASON:`／
   `CONSTRUCTION NAME:`／`PROTO/PATTERN REF:`／`UPPER SECTION`／`BRAND COLORWAY DESC:` 這些
   label 抓資料，鞋圖是頁籤裡的內嵌圖片（OPC 關聯鏈解出來，不是像 PDF 那樣抓 bounding box）

兩條路線都是**以使用者現有的空白 xlsx 模板為底、用 JSZip 注入資料列與圖片**。`1.1.0` 時
PDF／Excel 各自一份專用模板（欄位配置不同）；**`1.2.0` 起業務統一提供一份模板給兩條路線共用**
（`開發销样樣品總表模板.xlsx`），欄位配置變成 A~X 24 欄（比 PDF 舊模板多一欄「楦底型體名」、
比兩份舊模板都多一欄「实际完成日」，拿掉了 PDF 舊模板的「客人」欄）。舊的兩份模板業務要求
先保留（`TEMPLATE_B64`／`TEMPLATE_B64_XLSX` 常數＋對應的空白表單檔案都還在，只是不再被
`xlsxBuildOpts()` 呼叫到），之後如果要切回分開的模板，改 `xlsxBuildOpts()` 就好。
`buildXlsxBlob()`／`injectRows()` 一律吃 `opts`（`template`／`firstRow`／`templateDataRows`／
`anchor`／`cols`／`qtyCol`／`title`）動態決定要用哪一套、輸出到哪個欄位——見第 4 節。

**表頭標題自動填入**（`1.2.0` 新增）：模板 A1 那格「（各品牌/季節全稱） 開發销样樣品總表」的
變數部分，PDF 用 `sn.customer+' '+sn.season+' '+sn.year`（不含品牌線，例：
`Naturalizer Spring2 2027`）；Excel 用 `BRAND:` + 現拆 `SEASON:` 的季節/年份（例：
`NORDSTROM FALL1 2027`）。兩邊都靠 `SEASON_WORD_MAP` 把常見縮寫（`SP`/`FA`/`WI`...）展開成
全名——**業務定案標題一律用全名，不管來源是不是縮寫**，這條跟 B 欄／檔名各自的縮寫慣例
互不影響。見第 4 節 `sheetTitleVar()`。

**PDF 輸出檔名**：`{客戶名}_{季度}_{年份}_开发_销样樣品總表.xlsx`。
**Excel 輸出檔名**（`outputFileNameXlsx()`，還沒跟業務討論過命名規則，先用合理預設）：
第一列 B 欄（品牌/季節組字串）+ `_新開發樣品總表.xlsx`。

**這個工具只填 PDF 裡真的有的欄位**（`1.2.0` 統一模板欄位字母，PDF 路線）：自動 6 欄
（A 序號 / B 品牌季節 / D 客人型体 / F 鞋圖 / I 鞋面材料 / J 顏色）＋半自動 2 欄
（G 楦頭號 / H 大底号，號碼自動、新楦旧楦前綴人工，業務確認工具不判定）。
**C 楦底型體名、E 工厂型体這兩欄 PDF 完全沒有對應資料，一律留空**（`1.1.0` 之前 PDF 沒有
「客人」以外的留空欄，`1.2.0` 換成統一模板後多了 C 這個新留空欄、少了「客人」這欄——PDF
的客人號碼現在沒地方放，業務確認直接不寫、交給人工）。其餘 K~X 進度追蹤欄（試版情况／
纸板扫描情况／面料情况／內里情况／辅料／底料／总数量／接單日／要求完成日／实际完成日／
负责师傅／備注）PDF 裡沒有，一律留空給人工補。這條界線是刻意的，不是功能不全——見規格書
第 10 節「不要做的事」第一條。

不需要伺服器、不需要安裝，檔案全程只在使用者瀏覽器本機處理。外部函式庫（pdf.js、JSZip）
走 CDN，跟 `Material_Consolidation` 一致。

**跟 `D:\AI\Material_Consolidation` 的關係**：那個專案是本專案的技術來源，
PDF 座標文字擷取（`extractPdfItems()`/`groupRows()`）、換行判斷（`extractRowBands()`，本專案再往上加了
更可靠的 `extractRowCells()`，見第 6 節）、
封面圖片擷取（`extractPdfCoverPhoto()`）三段邏輯直接沿用，不要重新發明。差異是輸出端：
那邊手刻 docx OOXML，這邊改成「以現成 xlsx 模板為底注入」（見第 4 節）。

---

## 2. 改什麼功能開哪個檔案／哪個函式

本專案只有一個 HTML 檔，「開哪個檔案」等於「改哪個函式」。改東西前先查表，不用整份重讀。

| 想改的東西 | 對應的函式／區塊 |
|---|---|
| PDF 文字座標擷取（沿用 Material_Consolidation） | `extractPdfItems()`、`groupRows()` |
| 第一頁表頭欄位（Product Id／Product Description／Last No／Brand Family，label-value 座標分欄） | `parseSpecHeader()` |
| Season Name 拆解（客戶名／季度／年份／品牌線，token 順序會變，靠扣除已知 token 不靠位置） | `parseSeasonName()` |
| 輸出檔名（`{客戶名}_{季度}_{年份}_开发_销样樣品總表.xlsx`） | `outputFileName()` |
| colorway 欄邊界偵測（一份 PDF 有幾個配色、各自的 X 區間） | `detectColorwayColumns()` |
| 鞋面材料／顏色擷取（`upper*` 部位，逐 colorway） | `parseUpperMaterials()` |
| **換行判定（主）**：隔行灰/白條紋，只有中性灰階（R≈G≈B）算訊號，彩色標示一律忽略 | `extractRowBands()`、`bandColorAt()`、`isStripeColor()` |
| **換行判定（輔）**：部位欄的儲存格描邊矩形，條紋判不出來時用它 | `extractRowCells()`、`cellBoxAt()`、`sameCell()` |
| 換行判定（墊底）：Y 座標容差 | `parseUpperMaterials()` 裡 `cont` 那段 |
| **列骨架推導**（一份 PDF 幾列、C 欄款號填哪列、A 欄序號、B 欄只填第一列、I 欄同上留空） | `buildRows()` |
| **多面材料/顏色併寫**（連續面號統一寫 `面A~B：`，不連續維持 `面2/4/6/8：`） | `formatFaceGroups()` |
| 型体排序（字母序，但基底名排在變體前：`SUNNY` → `SUNNY2` → `SUNNY-JELLY`，**不是 ASCII 序**）、組內款號升序 | `sortStyles()` |
| 預覽表格裡調整型体順序（上下移動） | `moveStyle()` |
| 中英對照表（純資料，不含邏輯） | `DICT` 常數 |
| 對照表查表（忽略空白比對、用對照表寫法當正規答案）、顏色 key 正規化（去色號、去括號補述） | `dictFind()`、`dictLookup()`、`normalizeColorKey()` |
| 查不到時用 `Material Type`（cow/kid + Suede）推測皮料中文，布料/PU 不推測 | `guessMaterialZh()` |
| 材質／顏色對照表分成兩張卡片各自獨立（各自的清單、修改、匯出匯入還原） | `DICT_META` 陣列（`renderDictEditor()` 用它跑兩輪，材質/顏色互不影響） |
| 對照表清單編號、鎖定/解鎖修改（**草稿模式**：預設鎖定唯讀＋刪除鈕隱藏；按「修改清單」進草稿，草稿編輯不動 `DICT`；按「完成修改」才寫回＋存檔；按「取消修改」丟棄草稿，草稿跟原值不同才跳確認視窗） | `dictUnlocked`、`dictDraft`、`enterDictEdit()`、`finishDictEdit()`、`cancelDictEdit()`、`renderDictEditor()` |
| 解鎖時清單最後一列冒出的 `[+]` 新增列（可連按加好幾筆），完成修改時自動丟棄沒填英文名稱的 | `NEW_KEY_PREFIX`、`dictNewSeq`、`renderDictEditor()` 裡 `dict-add-row` 那段、`finishDictEdit()` 的過濾 |
| 材質／顏色各自的匯出匯入還原預設值（單一 kind 的 JSON，不是兩個一起） | `exportDictKind()`、`importDictKind()`、`resetDictKind()`、`DICT_LABEL` |
| 鞋圖擷取（第一頁面積最大的圖） | `extractSketch()` |
| 鞋圖裁切（去白邊、切掉左上角客人號碼，`1.2.1` 起改用內容偵測，不是固定切一個百分比） | `cropSketch()`、`findSketchContentTop()`、`SKETCH_EDGE_IGNORE`／`SKETCH_NUMBER_MAX_HEIGHT`／`SKETCH_NUMBER_GAP_MIN`／`SKETCH_ROW_CONTENT_MIN` 常數 |
| **輸出 xlsx（模板注入，PDF／Excel 兩條路線共用同一套）** | `buildXlsxBlob(rows,images,opts)` |
| ↳ 資料列寫進 `sheet1.xml`（`opts.firstRow`／`opts.cols` 決定起始列與欄位範圍） | `injectRows()`、`cellXml()` |
| ↳ **逐列樣式／列高動態讀模板**（統一模板每欄甚至每列都不同，資料超過模板原本準備的列數時循環使用同一組樣式，不是憑空套一個值） | `extractRowStyleMap()`、`extractRowHeight()` |
| ↳ **共用欄位合併儲存格**（A/B/C/F/G/H 整組共用；D／I 依儲存格是否留白細分連續段；J 顏色一律不合併，業務確認過會讓使用者誤以為顏色相同。C 是 `1.3.0` 才加進 `MERGE_GROUP_COLS`——PDF 永遠沒資料所以無影響，Excel 現在一個頁籤可能多列分色號，C 楦底型體名要跟著整組合併） | `computeMerges()`、`MERGE_GROUP_COLS`／`MERGE_RUN_COLS` 常數，`injectRows()` 裡插入 `<mergeCells>` 那段 |
| ↳ **模板原本綁在「總計列」固定列號的合併**（統一模板的 `A21:B21`／`C21:R21`／`T21:X21`）跟著總計列新位置平移，不然資料列數一多、總計列往下移，這幾個合併會套錯到資料列上 | `injectRows()` 裡 `shift`／`keptRefs` 那段 |
| ↳ **總計量欄的 SUM 公式**（統一模板是 S 欄，不是舊模板的 R 欄，`opts.qtyCol` 決定）；資料筆數是 0（理論上不會發生，UI 會擋，但防呆）時公式範圍會頭尾顛倒（`SUM(S5:S4)`），要跳過不寫公式 | `injectRows()` 裡 `qtyCol`／`if(c===qtyCol&&rows.length)` 那段 |
| ↳ **表頭標題自動填入**（A1「（各品牌/季節全稱）...」的變數部分整格改寫成純文字） | `injectRows()` 裡 `opts.title` 那段、`sheetTitleVar()`、`parseSeasonForTitle()`、`SEASON_WORD_MAP`／`normalizeSeasonWord()` |
| ↳ 圖片寫進 `xl/media` + `drawing1.xml` 錨定（`opts.anchor` 決定錨定欄／列高／圖片上限尺寸） | `injectDrawings(images,anchor)`、`ANCHOR_V2`（統一模板，F 欄）；`ANCHOR`／`ANCHOR_XLSX` 是舊兩份模板的，保留但不再使用 |
| ↳ **移除 `xl/calcChain.xml`**（連同 `[Content_Types].xml`／`workbook.xml.rels` 裡的引用）——這個檔案記著模板原本的公式儲存格位置，資料列數一變、公式被搬到新的總計列位置後，calcChain 沒跟著更新就會跟實際內容兜不起來，**Excel 開檔時直接拒開、錯誤訊息完全看不出原因**，詳見第 6 節技術債紀錄 | `buildXlsxBlob()` 裡 `zip.remove('xl/calcChain.xml')` 那段 |
| ↳ 列印範圍的具名範圍要跟著資料列數更新，欄位到哪個字母不同模板不一樣，正則要用 `[A-Z]+` 通用比對，不要寫死某個字母 | `buildXlsxBlob()` 裡 `wb.replace(...)` 那段 |
| ↳ 送出前擋下不合法的 XML（漏收尾標籤那類） | `assertXml()` |
| 內嵌的模板（base64）：目前實際使用的統一模板＋兩份保留但不使用的舊模板 | `TEMPLATE_B64_V2`（統一模板，`1.2.0` 起唯一在用的）、`TEMPLATE_B64`（Naturalizer 舊模板）、`TEMPLATE_B64_XLSX`（ANNI 舊模板），對應 `COLS`／`COLS_V2` 兩組欄位陣列 |
| **Excel BOM 解析**（label:value 逐列表單，label 在 A 欄，一份 Excel 可能含多個可見頁籤，靠「是否隱藏」跳過 `DROP DOWNS`／`MERCH HIERARCHY` 參考頁籤，不是靠名稱比對） | `handleXlsxFiles()`（對應 `handlePdfFiles()`，回傳同形狀的 `{kind:'xlsx',groups,rows,images,unknown,warns,fileCount}`） |
| ↳ 讀 workbook／頁籤清單／共用字串表 | `loadXlsxWorkbook()`、`parseXlsxSharedStrings()` |
| ↳ 頁籤內容攤平成 `grid[列號][欄字母]=文字` | `parseSheetGrid()`、`cellRefCol()` |
| ↳ 用 label 找值（label 列號會因為部位行數不同而位移，不能用固定列號，跟 PDF 的 `parseSpecHeader()` 精神一致） | `findLabelRow()`、`findLabelValue()` |
| ↳ **色號欄偵測＋CAD ONLY 排除**（`1.3.0` 新增，Nordstrom Rack 顏色配色規格表：色號是欄、材料是列，一個頁籤可能有 2~7 個色號並列——`BRAND COLORWAY DESC:` 那一列哪些欄有值就是有開發的色號，`COLORWAYS` 表頭列的 `COLOR 1~7` 是固定佔位標籤、每欄一律有值，不能拿來判斷有沒有用到；`NY PAIRS:` 那一列填 `CAD ONLY` 的欄要整欄排除，欄位不固定、要動態掃描，業務 2026-08-25 確認規則，見 `匯入用BOM表資料/260826/cad_only_rule.md`） | `detectColorwayCols()`、`colToNum()` |
| ↳ 只抓 `UPPER SECTION` 底下 `UPPER N:` 開頭的行（拉鍊五金等其他部位不算，業務定案只看 upper），值尾端 `_顏色` 補述會被去掉（顏色改從 `COLORWAY SHORT NAME:` 取，見下一條）；`1.3.0` 起吃 `col` 參數指定讀哪個色號欄，且逐行分別去尾（有些值換行帶 `SUB WITH:` 替代料註記，每行各自黏著自己的 `_顏色`，只切最後一行會漏切前面幾行） | `extractUpperFaces(grid,col)` |
| ↳ 逐頁籤組出一組資料（B 欄＝`BRAND:` + `SEASON:` 括號內容；一組可能含多個色號分列，每個色號各自的材料／顏色收進 `colorways[]`；順帶存 `_brand`／`_seasonRaw` 兩個不寫進任何欄位、只給表頭標題用的隱藏屬性）。顏色來源 `1.3.0` 起改成 `COLORWAY SHORT NAME:`（可讀名稱如 `BROWN CAFFE`），不是 `BRAND COLORWAY DESC:`（無空格代碼如 `BRNCAFFE`）——ANNI 舊樣本兩欄剛好長得一樣才沒發現這個落差，對照表查表要用可讀名稱才查得到 | `parseXlsxSheetData()` |
| ↳ 一個頁籤（組）內多個色號分列，比照 PDF 多配色分列、共用序號＋合併儲存格：只有顏色（J）跟隨色號不同而異、材料（I）同色不同材料才各自寫、同材料合併。**CONSTRUCTION NAME 在同一份 Excel 檔案裡可能重複**（例如 GERMAIN／GERMAIN TOO 都是 GLENN，同一楦底型体拆成好幾個頁籤），圖片跟組的對應改用 `groupIdx` 整數計數器，不能再用 style 名稱當 key（會撞名互相覆蓋） | `handleXlsxFiles()` 主迴圈、`renderPreview()` 的 `imgByGroup` |
| ↳ 頁籤右上角鞋圖擷取（頁籤→頁籤 `_rels`→`drawingN.xml`→`blip` 的 `r:embed`→drawing 的 `_rels`→`xl/media`，OPC 關聯鏈逐層解開） | `extractXlsxSketchForSheet()` |
| ↳ 鞋圖裁切（只去白邊/透明邊，**不套用** PDF 那邊「切掉最上面 20%」的客人號碼裁切規則——這批 ANNI 樣本圖片沒有號碼疊在圖上，客人換版型時要重新確認） | `cropXlsxSketch()`、`blobToCanvas()` |
| 上傳區依副檔名判斷這批要走 PDF 還是 Excel（業務確認不會同批混搭，看佇列第一個檔案的副檔名就夠） | `fileQueue`（原 `pdfQueue`）、`queueKind()` |
| PDF／Excel 兩條路線的輸出 opts（模板／起始列／模板原本列數／圖片錨定規格／欄位陣列／總計量欄／表頭標題）統一在這裡決定，`buildXlsxBlob()`／`doDownload()` 都靠它、不要各自判斷 `RESULT.kind`。`1.2.0` 起兩條路線回傳的 opts 完全一樣（都指向統一模板） | `xlsxBuildOpts()` |
| Excel 路線的輸出檔名（還沒跟業務討論過命名規則，先用合理預設） | `outputFileNameXlsx()` |
| **季節縮寫展開成全名**（`SP`→`Spring`、`FA`/`FL`/`AU`→`Fall` 等，大小寫跟著來源字串風格套） | `SEASON_WORD_MAP` 常數、`normalizeSeasonWord()`、`matchSeasonCase()`——`parseSeasonName()`（PDF）跟 `parseSeasonForTitle()`（Excel）共用這組 |
| Excel 的 `SEASON:` 原始值（空白分隔 token，跟 PDF 已經黏成一個 token 的 `Spring2` 不一樣）拆出季節字／季次數字／年份，年份 2 碼展開成 20xx | `parseSeasonForTitle()` |
| 畫面預覽表格 | `renderPreview()` |
| 上傳/佇列/開始處理/清空已選 | `pdfQueue`、`updateQueueUI()`、`runBtn`/`clearBtn` |
| 卡片1按鈕列（清空已選貼左、開始處理貼右，整排橫跨三張卡片的寬度、在卡片外面） | `.btnrow-split`、`.card1-actions`（跟 `.cards-row` 同一層的 sibling，不是塞進卡片1裡面，見第 6 節「滿版上傳區」教訓） |
| 卡片標題已拿掉數字徽章、只剩標題文字（`.card-num` 已移除，不要再加回來） | `.card-head` |
| 卡片1／材質／顏色 三張卡片左右並排、同寬同高對齊 | `.cards-row`（`flex:1 1 280px`＋`align-items:stretch`），三張都是平等的 `.card`，沒有特殊包裝；`.dict-box` 固定 `max-height:410px`＝完整 10 列（**410 不是 400，400 會把第 10 列切掉一截，見第 6 節**），`.dict-col-actions{margin-top:auto}` 讓匯出/匯入/還原貼齊卡片底部 |
| 拖拉上傳區的圖示/文字規格（逐項照 `D:\AI\cost-aggregate-offline` 的 `#agg-drop-zone` 校準，數值直接搬過來、不是套用自己的 token；**不用 `flex:1` 撐滿卡片高度**，尺寸就是內容自然高度，見第 6 節） | `.drop`／`.drop-title`／`.drop-sub`／`.drop-choose-btn`／`.drop-caption`／`#dropIcon`（icon 是上傳箭頭+托盤，`ICONS.upload`） |
| 對照表清單編號水平置中 | `.dict-row .idx{text-align:center}` |
| 工具標題（畫面 H1 與 `<title>`） | `每季開發銷樣樣品總表`（分頭寫死在兩個地方，改名兩處都要動） |
| 「尚未選擇檔案」貼在上傳框下方靠左、材質/顏色筆數貼在清單下方靠右 | `.queue-sub`／`.dict-sub`（各自 `text-align:left`／`text-align:right`），DOM 位置從卡頭移到 `.drop`／`.dict-box` 後面 |
| 對照表新增/改名英文詞條時擋掉跟既有清單重複的名稱（忽略大小寫與空白，用跟 `dictFind()` 一樣的比對規則） | `renderDictEditor()` 裡 `.k` 欄位 `change` 事件的 `squash`/`dupKey` 那段，擋下時 `alert()`＋還原輸入值＋不寫回 `src` |
| 修改清單／完成修改／匯出/匯入/還原 五顆按鈕統一小尺寸、上下兩排按鈕間留出明顯間距 | `.dict-edit-row`／`.dict-col-actions{padding-top:var(--sp-7)}`，按鈕都是 `.btn-sm` |
| 清空已選／開始處理**永遠可點、永遠純黑**（沒檔案時點下去在 `runNote` 顯示提示，不再用 disabled+變灰擋） | `updateQueueUI()` 不再碰 `runBtn.disabled`；`runBtn` click handler 開頭判斷 `pdfQueue.length` |
| 清空已選／開始處理兩顆鈕尺寸一樣（以天然較寬的那顆為準，JS 量出來後兩邊都設同一個 `width`，不是猜一個 px 數字寫死） | `runIcon` 綁定那段後面的 IIFE（量 `clearBtn`/`runBtn` 兩者 `getBoundingClientRect().width` 取較大值） |
| icon 跟文字垂直置中 | `.btn svg{display:block}`、`.btn>span{display:inline-flex;align-items:center}` |
| 工具標題下方的說明文字（已依使用者要求拿掉） | `.page-title-block` 現在只剩 `<h1>` |
| 結果頁彙總統計磚、未收錄詞條清單 | `renderAll()`、`statTile()` |
| 「輸出檔案」下載卡片 | `renderAll()` 裡組 `output-card` 那段 |
| 線條 icon（純資料） | `ICONS` 常數 |
| 線上/離線模式徽章、下載離線版按鈕 | `.topbar` 區塊 HTML、判斷 `location.protocol` 的 IIFE |
| 版本號、版本標籤文字 | `.version-badge` 區塊 + `<script>` 開頭 build 註解 + `VERSION` 檔 + `index.html`，四處同步（見第 7 節） |
| 入口頁 iframe dirty 回報 | `reportDirtyState()` |

---

## 3. 檔案地圖

```
CLAUDE.md                        本文件
樣品總表自動填表_規格書.md         規格書（已定案，實作的唯一依據）
對照表_v1_預設值.json             中英對照表預設值（26 材質 / 31 顏色），也是匯出匯入格式
匯入用BOM表資料/NAT BOM表資料/     34 份客人 Tech Pack PDF（回歸驗證樣本，Naturalizer）
匯入用BOM表資料/ANNI/              3 份客人 Tech Pack Excel（回歸驗證樣本，Nordstrom ANNI，
                                  `GLENN 6.6.26.xlsx` 一個檔案含 2 個可見頁籤）
匯入用BOM表資料/260826/            4 份 Nordstrom Rack 顏色配色規格 Excel（回歸驗證樣本，
                                  CAMPBELL/GLENN/HOLLEY/PEMBROKE 8.21.26，色號是欄、材料是列、
                                  一個頁籤可能 2~7 個色號）＋ `cad_only_rule.md`（CAD ONLY
                                  色號排除規則說明，業務 2026-08-25 確認，`1.3.0` 依此實作）
參考用完成表單/                    人工填好的當期總表（工作表 7.4），I/J 欄比對基準（PDF 路線）；
                                  ANNI 那份參考表單裡有些欄位（工厂型体／楦頭號等）是業務手動填的，
                                  原始 Excel 裡沒有對應資料，不能當工具自動抓取的比對基準
輸出用空白表單/                    三份空白模板 xlsx，都 base64 內嵌進工具，但只有第一份實際在用：
                                  `開發销样樣品總表模板.xlsx`（11,497 bytes，`1.2.0` 起業務提供、
                                  不分公司統一用這份，PDF／Excel 兩條路線都輸出到這裡，抽取時
                                  清掉了 WPS 編輯軟體殘留 metadata）；
                                  Naturalizer 那份（14,950 bytes，`1.1.0` 之前 PDF 路線專用，
                                  業務要求保留但已不再使用）；
                                  `Nordstrom_ANNI_2027_新開發樣品總表模板.xlsx`（10,206 bytes，
                                  `1.1.0` 時 Excel 路線專用，同樣保留但已不再使用）
NAT BOM表資料.rar                  PDF 原始壓縮檔（客人提供的原件）

Quarterly_Sample_Master_List_ver_1_2_0.html  單一交付檔案（HTML/CSS/JS + 三份 base64 模板全部在裡面）
verify_local_server.ps1                       驗收用的本機靜態伺服器（見上方「驗證方式」）
index.html                                    跟上面逐位元組相同，線上版入口
VERSION                                       單一版本來源（純文字）
```

參考來源（不在本專案內、不要改動）：
```
D:\AI\personal_engineering_standards.md                        跨專案通用規範
D:\AI\Material_Consolidation\Material_Consolidation_ver_3_0_0.html   PDF 解析引擎來源
D:\AI\Material_Consolidation\CLAUDE.md                          已知技術債清單（座標解析的坑都在這）
```

---

## 4. 擴充規則

**資料流是單向的**，新增功能前先想清楚要動的是哪一段，不要跨段互改：

```
handlePdfFiles()  讀檔
  → parseSpecHeader() / detectColorwayColumns() / parseUpperMaterials()  逐份 PDF 解析
  → buildRows()      跨檔案組出總表列骨架（型体分組、序號、C 欄款號、面N 併寫）
  → extractSketch() / cropSketch()   逐型体抓鞋圖
  → buildXlsxBlob()  模板注入輸出
```

**新增功能的標準步驟**：
1. 先查第 2 節對照表，確認要改的邏輯落在哪個函式
2. 確認落在資料流的哪一段
3. 照第 5 節驗證
4. 依「使用者感受到的變動範圍」升版號，四處同步（第 7 節）

**不要做的事**（規格書第 10 節有完整版，這裡只列最容易犯的）：
- **不要塞假資料**：PDF 裡沒有的欄位留空，不要填 TBD、不要填預設值
- **不要寫死 R 欄數量 2.5**：那是這一季的巧合，使用者確認是人工輸入
- **不要改用 SheetJS 產生 xlsx**：一定走模板注入，否則格式會跟使用者的模板分岔
- **不要把 `DICT`／`ICONS` 的資料混進邏輯函式**：這兩個是顯示設定層，維持純資料
- **不要自己決定或改動輸出檔名規則**（使用者要另外討論）、**不要自己改主檔案檔名**
- 不要為了架構漂亮先拆檔案（照個人工程標準的判斷原則，單檔到撐不住為止）

---

## 5. 驗證方式

規格書第 11 節是完整版，重點：

1. **列骨架**：34 份 PDF 全丟進去，應得 11 組 / 48 個資料列，A 欄序號 1~11，C 欄款號對得上檔名
2. **I/J 欄**：跟 `參考用完成表單` 工作表 `7.4` 逐列比對，落差要能一條條講清楚原因
3. **最複雜的三個多面案例一定要跑**：R17/R18、R30/R31（面1~8 材料 + 三組顏色）、R48-R51
4. **圖片**：11 個型体都要抓到、裁切後不含左上角客人號碼、比例沒壓扁、在 Excel 裡落在正確列範圍
5. **輸出檔完整性**：解壓輸出的 xlsx，確認 png 有註冊進 `[Content_Types].xml`、`rId` 沒衝突、
   模板未被改動的部分逐位元組相同
6. `匯入用BOM表資料/`、`參考用完成表單/`、`輸出用空白表單/` 就是固定回歸樣本集

**2026-08-18 實測結果**：34 份全丟進去 → 11 組 / 48 列 / 11 張鞋圖 / **零警告 / 零未收錄詞條**，
輸出的 xlsx 用 Excel 開起來 `A1:Z52`、11 張圖各自落在該組列範圍中間（92pt 寬）、
`=SUM(R4:R51)`、模板格式（欄寬/列高/合併/框線/wrapText）全部保留、人工欄位全空。

**2026-08-19（`1.0.11` 合併儲存格功能）實測結果**：同一批 34 份 PDF 重跑，11 組 / 48 列 /
11 張鞋圖不變，輸出的 xlsx 用 Excel COM 開啟＋逐格核對合併範圍，A/B/E/F/G/H 六欄整組合併、
C／I 依連續段合併、J 不合併，範圍跟業務提供的人工參考表單（_B 版）逐格一致，Shapes 仍是 11 個、
`<mergeCells>` XML 良好無重疊。**驗證過程中踩到一個測試方法論的坑**：手動呼叫
`buildXlsxBlob()` 繞過 `doDownload()` 時忘記先算 `im.row`，产生 `<xdr:row>-1</xdr:row>`
讓 Excel 直接拒開、錯誤訊息完全看不出真正原因，詳見第 6 節的技術債紀錄。

**2026-08-19（`1.1.0` Excel 匯入路線）實測結果**：`匯入用BOM表資料/ANNI/` 的 3 份真實 Excel
（`GAVIN`／`GLENN`／`HOLLEY`，`GLENN` 含 2 個可見頁籤）全跑 → **4 列 / 4 張鞋圖 / 零警告**，
`handleXlsxFiles()` 抓到的 B/C/D/I/J 欄內容跟原始 Excel 逐欄核對一致（`unknown[]` 正確列出
8 筆材質/顏色查不到對照表的詞條，因為對照表目前只有 Naturalizer 那批材質，這是預期行為，
不是 bug）。輸出的 xlsx 用 Excel COM 開啟核對：`UsedRange $A$1:$W$9`、Shapes 4 個、圖片落在
正確列（top 值隨列遞增）、`<mergeCells>` 保留模板原本 26 個（含總計列的 `A9:B9`／`C9:Q9`／
`S9:W9`，因為資料剛好 4 列填滿模板原本準備的範圍、`shift=0`，沒有移位的情況還沒被這批樣本
實測到）、總計列 A9/R9 樣式正確沿用模板原本的 `s="36"`/`s="26"`（不是套 PDF 那邊寫死的
`s="11"`）。**驗證過程中卡過一次跟本次功能無關的環境問題**：業務自己的 Excel 開著這三份
檔案（獨佔鎖定），本機驗證伺服器讀不到檔案，等業務關掉視窗後才能繼續——這不是工具的 bug，
只是本機驗證方式的已知限制，記錄下來提醒之後重跑驗證前先確認樣本檔案沒有被其他程式開著。

**2026-08-19（`1.2.0` 統一模板）實測結果**：同一批 34 份 PDF＋3 份 ANNI Excel 都在切到
`開發销样樣品總表模板.xlsx` 後重跑一次。PDF：11 組 / 48 列 / 11 張鞋圖 / 零警告，輸出的 xlsx
`UsedRange $A$1:$X$53`、Shapes 11 個、A1 標題正確顯示 `Naturalizer Spring2 2027 開發销样樣品總表`、
D 欄（原本的客人型体，欄位挪位後）內容正確、总数量公式正確落在 `S53` 欄
（`=SUM(S5:S52)`，不是舊模板的 R 欄）。Excel：4 列 / 4 張鞋圖 / 零警告，`UsedRange $A$1:$X$9`、
Shapes 4 個、A1 標題正確顯示 `NORDSTROM FALL1 2027 開發销样樣品總表`（`SEASON:` 原始值
`FALL 1 27 (NORD ANNI)` 正確拆出季節字/季次/年份並展開 20xx）、`<mergeCells>` 保留模板原本
27 個（22 個表頭合併＋2 個標題合併＋3 個總計列合併，因為資料剛好 4 列、總計列從模板原始的
21 移到 9，`shift=-12` 負值平移也驗證過沒問題）。**這輪測試中途踩到 calcChain.xml 那個嚴重
潛在 bug（見第 6 節），排查花了不少來回**，修掉後兩條路線都能正常用 Excel COM 開啟。

**2026-08-26（`1.3.0` Excel 多色號分列＋CAD ONLY 排除）實測結果**：3 份舊 ANNI Excel
（GAVIN/GLENN/HOLLEY 6.6.26）＋4 份新 Nordstrom Rack Excel（CAMPBELL/GLENN/HOLLEY/PEMBROKE
8.21.26）合併回歸，共 14 個可見頁籤 → **11 組 / 28 列 / 11 張鞋圖 / 3 個頁籤因所有色號都是
CAD ONLY 被整組跳過**（`CALISTA TOO`／`GERMAIN TOO`／`GRANT TOO`，各自只有 1 個色號且該色號
就是 CAD ONLY，跳過時有清楚警告列出頁籤名稱）。列數逐頁籤核對跟手動比對原始 Excel 的結果一致
（例如 `GLENN 8.21.26.xlsx` 的 `GRANT` 頁籤 6 個色號排除 1 個 CAD ONLY 剩 5 列、`GERMAIN`
5 個色號排除 1 個剩 4 列）。輸出的 xlsx 用 Excel COM 開啟核對：`UsedRange $A$1:$X$33`、
Shapes 11 個、`总数量` 公式正確落在 `S33`（`=SUM(S5:S32)`）、`<mergeCells>` 逐格核對 A/B/C/D
四欄跟色號列數精準對齊（例如 `GRANT` 那組 `$A$17:$A$21`／`$C$17:$C$21` 對到 5 列）、I 欄
同材質相鄰列正確合併（例如 `PEMBROKE` 的 `TAN LIGHT`／`BLUE MIDNIGHT` 兩色用同一個替代料，
`I` 合併成一格）、J 顏色逐列都不同、都沒合併。**開發過程中連續踩到兩個資料型態的坑**：
(1) 一開始用 `COLORWAYS` 表頭列（`COLOR 1~7`）判斷有幾個色號，結果每個頁籤都判斷成 7 欄——
後來發現這個表頭列是模板固定佔位標籤，不管有沒有真的開發那個色號都會印出來，改用
`BRAND COLORWAY DESC:` 那一列（只有真的有色號才填值）才對；(2) `PEMBROKE` 的材料值換行帶
`SUB WITH:` 替代料註記、每行各自黏著自己的 `_顏色` 尾巴，原本「只切字串最後一段」的去尾邏輯
只切到最後一行、前面幾行的顏色沒被切掉混進材質裡，改成逐行分別去尾才修正。

**跟參考表單對不上的地方，全部確認過原因，工具這邊都是對的**：
1. **四組對照表衝突**（Beige Multi、Poppy Punch、Navy Knot、Alabaster Dove）——刻意的裁決，見規格書 8.2
2. **BARBRA 組的款號位置**：`618902` 這份 PDF 有兩個 colorway，所以工具把第二列的 C 欄留空、
   `618935` 排到第三列；參考表單則是一列一個款號往下填，還多填了一個 `619312`（KELBY 的款號）。
   工具照 PDF 實際的 colorway 數，是對的——**拿參考表單當驗收基準時要扣掉 BARBRA 這組**
3. **KELSEY 的多面寫法（已確認，工具行為正確）**：這份 PDF 有 3 個 upper 部位，工具寫成
   `面1~3：` 並列出三個面的顏色（跟 CASSIA 同寫法）；參考表單只寫了面1，是**人工填表時的
   省略**，不是工厂定義的面數跟客人 BOM 不同。**使用者定案：一律按規則補上完整面數**，
   不跟隨參考表單的省略習慣——參考表單的面數標記是現場經驗判斷、不是嚴謹規則，只能拿來
   核對材料/顏色的值，不能當面數判斷的權威來源

---

## 6. 已知技術債／風險

實作前就知道的部分（實作後要補上真正踩到的）：

- **`xl/calcChain.xml` 記著模板原始的公式儲存格位置，模板注入類工具搬動公式位置後沒清掉會讓
  Excel 直接拒開、錯誤訊息完全看不出原因**（`1.2.0` 開發時踩到的重大坑，花了很長時間排查）：
  統一模板的「总数量」欄公式原本在 `S21`，`calcChain.xml` 記著 `<c r="S21".../>`；工具依實際
  資料筆數把公式搬到新的總計列位置（例如 4 筆資料時搬到 `S9`）後，`calcChain.xml` 還是指著
  舊的 `S21`——這個不一致 Excel COM 開檔時直接報 `COMException`／
  `無法取得類別 Workbooks 的 Open 屬性`，**現象排查時完全看不出跟 calcChain 有關**：
  JSZip／`DOMParser` 對每個 XML 檔案分別做語法檢查全部過關（`assertXml()` 抓不到，因為
  calcChain 本身語法是對的，只是內容跟別的檔案對不上）、merge 範圍/欄位/樣式逐項核對也全部
  正確，最後是「拿掉 images 測試仍然打不開」→「拿掉全部資料列也打不開」→「跟 JSZip 原封不動
  複製模板可以打開」這樣一路二分排除，才找到差異在 calcChain。**這是「舊兩份模板一直潛在的
  bug，只是 34 份 PDF 固定測資每次都剛好填滿到原本模板準備的列數、總計列位置沒變過」才沒被
  抓到**——只要資料筆數跟模板原本準備的不一樣，任何模板都會踩到。修法是 `buildXlsxBlob()`
  裡直接把 `xl/calcChain.xml` 整個移除（連同 `[Content_Types].xml`／`workbook.xml.rels` 的
  引用），這個檔案只是效能用的計算順序快取、不是必要檔案，Excel 存檔時自己會重新生成。
  **之後任何動到公式儲存格位置的改動，都要記得 calcChain 可能跟著失效，不要假設只改
  `sheet1.xml` 就夠**
- **依欄位字母做字串比對／正則的地方，欄位配置一換模板就可能悄悄失效、而且不會有任何錯誤
  訊息**：`1.2.0` 統一模板欄位比舊模板多一欄（到 X 不是到 W），`buildXlsxBlob()` 裡更新
  「列印範圍」具名範圍的正則原本寫死 `\$W\$`，換了新模板後這個正則完全比對不到、印表範圍
  悄悄維持模板原始值（沒報錯，肉眼也看不出來，只有真的去印表或看具名範圍才會發現）。
  已經改成 `[A-Z]+` 通用比對。同一批還有「总数量欄」的 SUM 公式，原本寫死欄位字母 `R`，
  新模板這欄挪到 `S`，已經改成 `opts.qtyCol` 參數化。**任何欄位相關的硬編碼字母，只要模板
  可能換，都要問一次「這個字母是不是應該從 opts 或模板本身讀出來」**
- **disabled 按鈕「是不是黑色」不能只靠 `getComputedStyle()` 量 enabled 狀態，要實際截圖看 disabled 狀態**：
  `1.0.5`～`1.0.8` 期間使用者反覆反映「開始處理鈕沒有變黑色」，每次我都用 JS 把按鈕強制
  `disabled=false` 再量 `backgroundColor`，量出來確實是 `rgb(17,17,17)`（純黑），於是回報「已確認是黑色」——
  但使用者平常看到的是**預設的 disabled 狀態**（還沒選檔案），`opacity:.55` 疊在黑底上實際渲染
  出來是清楚可辨的灰色，跟純黑觀感完全不同。這個落差因為量測方法本身就跳過了問題所在的狀態，
  導致我一直「證明」了一個沒人在爭的事實。**判斷「看起來是什麼顏色」一定要截圖看使用者實際會
  看到的那個狀態，不能只挑一個方便量測的狀態去驗證。** 最後的修法也不是調整 disabled 的透明度，
  是根本不再讓這顆按鈕 disabled——沒有檔案時按下去用 `runNote` 顯示提示，按鈕本身永遠保持
  `enabled` 的純黑樣式（跟 `清空已選`「永遠可點」是同一個判斷：只有真的會失敗/沒意義的操作才用
  disabled 擋，見個人工程標準「按鈕平時要不要顯示成 disabled」那條）
- **卡片內的可伸縮內容（如上傳區）預設不要 `flex:1` 撐滿卡片高度，除非使用者明確要滿版**：
  `1.0.7`／`1.0.8` 為了讓卡片1／材質／顏色三張卡片等高，把 `.drop` 設成 `flex:1` 撐滿卡片剩餘
  高度，做出一個目測合理但使用者不要的「滿版上傳區」。使用者要的是跟 `cost-aggregate-offline`
  一樣「內容自然高度」的上傳區，「三卡等高」改成靠**卡片本身**（`align-items:stretch`）處理，
  不需要犧牲卡片內部某個元素的自然尺寸去填滿——這兩件事是可以分開達成的，不用綁在一起解
- **「N 列該用多高」不要用數學算，直接在瀏覽器量單列實際高度再乘**：`.dict-box` 一開始算
  `10 列 × 40px = 400px`（28px 輸入框 + 12px 上下 padding），結果第 10 列被切掉一截。
  實測單列真實高度是 40.8px（不是整數，還有 border-bottom），10 列共 408.8px，
  400px 差了 8.8px——**這種算式估的數字，css 的 border/line-height 細節很容易讓實際值
  跟算出來的不一樣，寧可用 `getBoundingClientRect()` 量真實渲染結果、抓進位後的整數
  （目前 410px），不要用理論值**
- **NUL byte（`\x00`）混進原始碼會被瀏覽器悄悄吃掉、變成看不見的亂碼**：`1.0.7` 開發時，
  `NEW_KEY_PREFIX` 常數原本想寫成不會跟真實英文詞條撞名的前綴，中途決定用字元時不小心留了一個
  literal NUL byte 進檔案（`grep` 因此把整個檔案誤判成 binary、瀏覽器把它解析成
  `U+FFFD`／`charCodeAt()===65533`，導致用這個前綴比對的邏輯全部失效）。
  **這個坑不會在存檔或開啟網頁時報錯**，只有實際跑 JS 邏輯比對字串時才會發現值不對；
  用 `file` 指令或 `perl -ne 'print if /\x00/'` 可以直接抓出檔案裡的 NUL byte。
  之後常數字串裡如果要塞「不會撞名的特殊前綴」，一律用純 ASCII 可見字元（例如
  `__NEWROW__`），不要塞不可見/控制字元
- **座標式 PDF 解析是版面校準出來的經驗值**：客人換樣板（欄寬、字型、換行方式）就可能悄悄抓錯欄，
  畫面上不會報錯。`Material_Consolidation` 的 CLAUDE.md 第 6 節列了完整的坑（數字靠右對齊飄移、
  隔行底色訊號消失、Section 命名變動…），這些全部同樣適用本專案，動解析邏輯前先讀那份
- **`Season Name:` 的 token 順序不固定**：實測有 `27EDIT Naturalizer Spring2 2027`（品牌線在前）
  跟 `Naturalizer Premium Spring2 2027`（品牌線在後）兩種，所以 `parseSeasonName()` 是靠
  「扣掉客戶名/季度/年份後剩下的就是品牌線」，**不是靠位置切**。之後如果出現新的品牌線或
  新的季度寫法（Fall/Summer…），要確認扣除規則還成立，扣不乾淨時要警告而不是硬填
- **ATLAS 的楦頭號跟參考表單對不上（已釐清，不是 bug）**：34 份全部比對過，11 組裡 10 組的
  `Last No:` 跟參考表單完全一致，只有 ATLAS 那 6 份全部寫 `L- 27320`、參考表單填 `L- 27155`。
  **業務回覆：後來有改過的資料沒有反映在 PDF 上，一切以 PDF 資料為準，最終由人工確認**——
  所以工具照 PDF 填，比對參考表單時這組差異是預期的，不要「修正」成參考表單的值
- **「新楦／旧楦」「新底／旧底」前綴工具一律不判定**（業務回覆：判斷依據是最終審核時人工填入）。
  G/H 只填 `L- xxxxx` 號碼本身。曾經做過的「這批預設當新楦」勾選項已經移除，不要再加回來
- **手拼 OOXML 漏掉收尾標籤 Excel 會直接拒開、而且不講原因**：`1.0.0` 開發時
  `drawing1.xml` 少了 `</xdr:pic>`，在瀏覽器裡用 JSZip 重新解開檢查「零件齊不齊」完全看不出來
  （zip 結構是好的），要真的用 Excel 開才會發現。已加 `assertXml()` 在寫進 zip 前先 parse 一次擋掉。
  **改任何 XML 拼字串之後，一定要真的用 Excel 開一次產出的檔案，不能只驗 zip 內容**
- **`[Content_Types].xml` 必須留在 zip 的第一個 entry**：JSZip 的 `zip.file(路徑,內容)` 是原地取代、
  會保留原本的順序，所以現在的寫法是安全的；但如果改成「先刪再加」就會被移到最後面，
  某些 OPC 讀取器會拒開
- **`Material Type` 推測只對皮料有效**：`cow`／`kid` 能推出牛皮/羊皮（材料名含 Suede 再加「反毛」），
  但 `woven` 推不出東西（`SSTLuxeSatinFab` 是「沙丁布」、`JadeMetalPu14002` 沒中文，兩者
  Material Type 都是 `woven`）。布料/PU 一律不推測，只填英文
- **（`1.2.1` 已修正）鞋圖裁切曾經是「切掉最上面 20%」的經驗值，換一批 PDF 版面就真的裁到鞋子**：
  `匯入用BOM表資料\圖片測試用pdf\01`（VANESSA/VERA 系列）這批 PDF 沒有疊在鞋圖上的客人號碼，
  盲目切掉最上面 20% 直接把腳踝帶（ankle strap）切斷——使用者一開始用純文字加一張不清楚的對照圖
  反映「還是裁到了」，我看不出裁切位置差在哪，照專案既有教訓（見上面同一條「不要靠純文字描述去猜」
  的精神）請使用者補一張帶紅框標註的截圖，才準確定位到問題在腳踝帶上緣。修法是 `findSketchContentTop()`：
  逐列掃描非白色像素數，找出「第一段內容」的高度與跟下一段內容的間距——如果第一段很矮
  （`SKETCH_NUMBER_MAX_HEIGHT=40px` 內）且後面接一段夠大的空白（`SKETCH_NUMBER_GAP_MIN=30px` 以上）
  才判定第一段是客人號碼疊字、跳過裁掉；否則第一段就是鞋子本體，從那裡開始裁，不再無條件砍 20%。
  舊批（ATLAS/CASSIA/SUNNY 等 11 組）逐一驗證過仍正確裁掉號碼、新批（VANESSA/VERA）驗證過腳踝帶
  完整保留，34 份 PDF 全量回歸也沒有 regression（11 組/48 列/11 張圖/零警告不變）。
  **這個教訓延續上面同一條的精神**：肉眼判斷「裁得對不對」不能只看一批固定樣本就直接寫死一個
  百分比常數，樣本之間版面差異（有沒有疊號碼、疊在哪裡）比想像中大，看得到訊號（像素內容分布）
  就該用訊號判斷，不要用經驗值頂著
- **`SKETCH_EDGE_IGNORE=4` 不能拿掉**：`extractSketch()` 抓圖範圍會多帶 2px，把頁面表格的框線
  一起框進來（實測最底下兩列 465 個像素全是深色），不忽略外圈的話 bounding box 會被那條線撐滿、
  等於完全沒裁到——**症狀不是報錯，是圖片下方多一大塊白**，很容易被當成「本來就這樣」
- **對照表查表要忽略空白，而且要用對照表的寫法當正規答案**：材料名換行時兩行會被接成一串
  （`Moulded TPU` → `MouldedTPU`），但斷在字中間的又本來就不該有空白
  （`CitySportSuede`+`Lea` → `CitySportSuedeLea`），**座標分不出這兩種**。所以接字時一律不補
  空白，查表時忽略空白比對，查到就用對照表的 key 當輸出（`dictFind()`）——空白對不對交給
  對照表決定，不要自己猜
- **換行判定：灰/白條紋為主、儲存格線條為輔、Y 容差墊底**（完整說明與實測數據收在
  `personal_engineering_standards.md` 的「PDF 座標式解析的共通判斷」第 4~5 條）。
  **關鍵是「只有中性灰階（R≈G≈B）算條紋訊號」**——業務確認客人 BOM 上那些彩色標示
  （綠 `164,215,107`、橘黃 `243,192,49`…）是作業上醒目用的、**誰做的檔案就填什麼顏色、
  沒有固定意義**，所以帶彩度的一律當「這裡沒有訊號」，改用儲存格描邊矩形判斷。
  不濾掉的話兩個方向都會錯：換行那一行常整行壓在橘黃標示上（同一列卻不同色 → 字被截斷）、
  「本次變更」的綠色又會橫跨好幾列（`hookLoopTape` 跟後面的 `dRing` 同綠 → 誤併）
- **統計「條紋是不是一列一色」時要排除 `Instructions` 這種跨欄說明列**：它是自己一個邏輯列，
  但矩形是整個表格寬（`x[16~596]`），部位列只有部位欄寬（`x[16~113]`）。把它算進去會得到
  「相鄰不同部位共用底色」的假警訊——`1.0.1` 開發時就是這樣誤判成「條紋不能用」，繞了一圈
- **「面積最大的圖 = 鞋圖」是經驗判斷不是保證**：這批 PDF 是 621×480 對 304×224 的 logo（差 4.4 倍），
  如果客人放了兩張差不多大的圖就會抓錯
- **同型体多鞋型只放一張圖**：SUNNY 那組實際上有兩種鞋型（參考表單放了兩張），v1 不處理
- **函式庫走 CDN，離線版斷網不能用**：檔案處理是本機的，但 pdf.js / JSZip 載不到就整個不能動。
  這是已定案的取捨（主要用線上版），如果之後需要真正的離線能力，要把兩個庫 base64 內嵌，
  單檔會膨脹到約 1.5~2MB
- **沒有自動化測試**：完全依賴第 5 節的人工比對
- **ANNI Excel 路線的格式不是最終定案**：業務回覆實際上有三條產品線會走不同的 Excel 格式，
  之後會統一成一份格式再給。目前 `handleXlsxFiles()`／`ANNI` 模板都是照**目前唯一拿到的
  一份格式**（`HOLLEY`/`GAVIN`/`GLENN` 三份樣本）做的，格式統一後，label 名稱、欄位配置、
  甚至 `UPPER SECTION` 之外要不要抓其他部位，都可能要跟著改——**不要假設現在這套 label
  比對規則是永久答案，改的時候先跟業務確認新格式範例**。**這個預言在 `1.3.0` 應驗了一半**：
  `260826` 那批 Nordstrom Rack 顏色配色規格表確實是不同格式（色號是欄、材料是列，一個頁籤
  可能有 2~7 個色號），但 label 名稱／`UPPER SECTION` 抓取規則本身沒變，只是多了「一個頁籤
  多色號分列」跟「CAD ONLY 排除」兩個新維度——代表格式差異不一定是全面重寫，也可能是既有
  假設（例如「一個頁籤只有一個色號」）被新樣本推翻，這種局部性的假設鬆動更難靠肉眼一眼看出，
  拿到新樣本時要實際打開比對版面，不能只看 label 名稱有沒有變
- **`ANCHOR_XLSX` 的圖片尺寸／欄位（`maxWpt:110,maxHpt:78,col:5`）是憑欄寬/列高估的起始值，
  沒有經過使用者目視確認**：跟 PDF 那邊 `ANCHOR`（`maxWpt:92,maxHpt:42`）是逐步調出來的
  不一樣，ANNI 這組數字只驗證過「不會超出儲存格範圍、Excel 開得起來」，沒有驗證過「業務
  看了覺得大小合適」。第一次正式交付前應該请业务看一次實際輸出效果
- **`outputFileNameXlsx()` 的檔名規則沒有跟業務討論過**：先用「B 欄品牌季節組字串 + 
  `_新開發樣品總表.xlsx`」這個合理預設頂著，PDF 那邊的檔名規則當初是特地跟使用者另外
  討論定案的（見專案速覽），Excel 這條線還沒有走過這個流程
- **Excel 材質字串「去掉尾端 `_顏色` 補述」是只驗證過 2 個資料點的假設**（`extractUpperFaces()`
  裡 `.replace(/\s*_[^_]*$/,'')`）：`PL-SajoSoftLeather_BROWN CAFFE`→`PL-SajoSoftLeather`、
  `YIYIDA EMBOSS LEATHER OPTION 1_ BLACK`→`YIYIDA EMBOSS LEATHER OPTION 1` 這兩個實測案例
  都成立，但如果材質名稱本身就含底線（不是拿來分隔顏色的），這條規則會誤刪——之後拿到更多
  真實資料要重新確認這個假設還站不站得住
- **`injectRows()` 的合併儲存格「落在資料列範圍內的模板合併」目前直接丟棄**：兩份模板現在
  都沒有這種情況（模板原生合併只出現在表頭區跟總計列），如果之後客人的模板資料列本身就帶
  合併儲存格，這段邏輯要補上「跟著資料筆數平移／複製」的處理，現在寫死丟棄只是先求不出錯
- **`git init` 之前發生過一次差點遺失整份工具的事故（已補救、已建立版本控制安全網）**：
  `1.0.10` 開發時因為版號誤判（`rm` 掉重新命名後唯一僅存的檔案）差點整份工具遺失。當下靠
  一個還開著、還沒重新整理的瀏覽器分頁，用 `document.documentElement.outerHTML` 把記憶體裡
  的 DOM 撈出來、`POST` 回 `verify_local_server.ps1` 的 `/__save/` 端點寫回硬碟才救回來——
  **這個方法能成立純粹是運氣好剛好有分頁還開著，不能當成正常的救援手段依賴**。撈回來的
  檔案裡混了 runtime 才會有的狀態（對照表清單已經展開的 55 筆 `dict-row`、icon 容器裡已經
  塞好的 SVG、線上/離線徽章文字、`offlineDl` 的 `style="display:inline-flex"` 內嵌樣式），
  事後要靠比對「JS 綁定區塊會在載入時把哪些空容器填什麼」把這些烘進去的執行期狀態一一清掉、
  還原成乾淨的原始碼骨架。**事後已於同一天（2026-08-18）補上 `git init`＋首個 commit＋push**
  （見第 9 節），這個事故是促成補 git 的直接原因。但在 `git init` 之前的救援過程本身沒有
  任何安全網，之後任何專案要是還沒 `git init`，`rm`／改檔名操作前都要先確認「是不是唯一一份」

---

## 7. 版本號規則

沿用 `personal_engineering_standards.md`，沒有本專案的特殊覆蓋。單一版本來源：`VERSION` 檔。

**每次改版號，四個地方要同步**：
1. `VERSION` 檔內容
2. 畫面右下角 `.version-badge` 的文字（固定格式 `Version  X.Y.Z   (YYYY.MM.DD)` + 換行
   `CHANTY Industrial Co., Ltd.`）
3. `<script>` 開頭的 build 註解
4. 複製一份覆蓋 `index.html`（要跟版本化檔名逐位元組相同）——忘記同步的話線上版會
   **悄悄顯示舊內容、沒有任何錯誤訊息**

線上版有「下載離線版」按鈕時，那顆按鈕的 `download` 檔名屬性是**第五個**要同步的地方。

**UI 來回調整期間**：版號徽章用 `X.Y.Z-draft.N`，每改一輪就跳 `N`，正式 semver 版號等
整輪改版確認完才定案。

目前版本：`1.2.0`（2026-08-19）。`1.0.0` 是首個可交付版本（PDF 解析、列骨架、多面併寫、鞋圖裁切嵌入、
模板注入輸出、對照表編輯／匯出匯入、線上離線雙軌、dirty 回報）；`1.0.1` 換掉換行判定的主訊號並修正對照表比對；`1.0.2` 依業務回饋把訊號順序定成「灰/白條紋為主、儲存格線條為輔」，並加上「只有中性灰階算訊號」的過濾；`1.0.3` 依使用者定案把多面併寫的連續寫法統一成 `面A~B：`（原本混用 `面1/2/3：`／`面1-8：`），不連續維持斜線；`1.0.4` 是 UI 微調：卡片1的「清空已選」改貼左、「開始處理」改貼右（`.btnrow-split`），不動業務邏輯；`1.0.5` 是另一輪 UI 微調：卡片標題數字改成圓圈徽章、卡片1/2 改左右並排、開始處理鈕的圖示/文字對齊與 disabled 狀態顏色修正、清空已選改成跟匯出 JSON 一樣永遠可點、對照表新增編號與鎖定/解鎖修改機制；`1.0.6` 是第三輪 UI 微調：拿掉工具標題下方的說明文字、拖拉上傳區icon/文字規格對齊 cost-aggregate-offline、材質/顏色對照表拆成兩張獨立卡片（各自的清單/修改/匯出匯入還原）、對照表的鎖定/解鎖機制改成正式的「草稿模式」（修改清單→取消修改+完成修改兩顆按鈕、取消時內容有變動要跳確認視窗）、卡片1/材質/顏色三張卡片改成同寬同高並排對齊；`1.0.7` 是第四輪 UI 微調：對照表清單改成固定顯示約 10 列（不用撐滿卡片高度）、拿掉「新增材質/顏色」獨立按鈕改成解鎖後清單最後一列的 `[+]`（可連按新增多筆，未填的在完成修改時自動丟棄）、修改清單鈕跟匯出/匯入/還原鈕互換尺寸（修改清單變一般大小、其餘三顆變小）；`1.0.8` 是第五輪 UI 微調：對照表清單改成完整看到第 10 列（`max-height 400→410px`）、五顆按鈕統一小尺寸、兩排按鈕拉開間距、清單編號改水平置中、卡片1的上傳區規格逐項對齊 cost-aggregate-offline；`1.0.9` 是第六輪 UI 微調：**修正 `開始處理` disabled 時淡成灰色看不出是黑色的問題**（改成永遠可點、永遠純黑，沒檔案時按下去用提示文字擋，不再用 disabled+變灰）、拿掉卡片標題的圓圈數字徽章只留標題、上傳區改回「內容自然高度」不撐滿卡片（配合清空已選/開始處理兩顆鈕搬到卡片外面、橫跨三張卡片寬度）、上傳區的 icon 換成跟 cost-aggregate-offline 完全一樣的上傳箭頭+托盤圖案、清空已選跟開始處理兩顆鈕改成量測後同寬；`1.0.10` 是第七輪調整：工具標題改為「每季開發銷樣樣品總表」、
卡片1的「尚未選擇檔案」移到上傳框下方靠左對齊、卡片2/3的筆數移到清單下方靠右對齊、對照表新增/改名
英文詞條時加上重複檢查（忽略大小寫與空白，擋下並提示、不做靜默覆蓋）；`1.0.11` 把 A/B/E/F/G/H
（品牌季節、鞋圖、客人、楦頭號、大底号）跟 C／I（客人型体、鞋面材料）從「值只填第一列、其餘留白」
改成真的合併儲存格＋垂直置中，J 顏色維持不合併——業務提供人工參考表單（_A 現況／_B 期望）逐格比對
定案的合併範圍，不是自己設計的規則，全部不動 PDF 解析與換行判定邏輯，依 semver 升一次 PATCH；
**`1.1.0` 新增 Excel 匯入路線**（Nordstrom ANNI）：同一個上傳區依副檔名自動判斷、分開跑
`handleXlsxFiles()`／`handlePdfFiles()` 兩套解析邏輯，共用畫面；`buildXlsxBlob()`／
`injectRows()`／`injectDrawings()` 全部改吃 `opts` 動態決定模板／起始列／欄位範圍／圖片錨定
規格，讓兩份完全不同版面的模板（ANNI 多一欄「楦底型體名」、少一欄「客人」、逐列逐欄樣式都不同、
總計列固定合併儲存格要跟著平移）能共用同一套注入邏輯；新增欄位對照：C 楦底型體名＝
`CONSTRUCTION NAME:` 原值、D 客人型体＝`PROTO/PATTERN REF:`、B 品牌季節＝`BRAND:` + `SEASON:`
括號內容、I 鞋面材料只抓 `UPPER SECTION` 底下 `UPPER N:` 開頭的行、E 工厂型体／G 楦頭號／
H 大底号／新舊楦判斷一律留空給人工（Excel 原始資料裡沒有，業務手填）。這是新功能不是修正，
依 semver 升 MINOR，不是 PATCH。**業務事後回覆：實際上有三條產品線會走不同格式，之後會統一
成一份格式再給——這份 ANNI 實作是照目前已知的單一格式做的，格式統一後可能要跟著調整**（見
第 6 節）。
**`1.2.0` 不分公司統一用同一份模板**：業務提供 `開發销样樣品總表模板.xlsx`，取代原本 PDF／
Excel 各自專用的兩份（舊兩份保留但不再使用，見第 3 節）。統一模板欄位配置變成 A~X 24 欄，
比舊 PDF 模板多一欄「楦底型體名」（C，PDF 沒有來源，留空給人工）、拿掉「客人」欄（PDF 的
客人號碼從此沒地方放，業務確認直接不寫）；`buildRows()` 的 PDF 欄位對應從 C 移到 D（客人型体）、
`MERGE_GROUP_COLS`／`MERGE_RUN_COLS` 跟著調整、`ANCHOR_V2` 統一兩條路線的鞋圖錨定規格
（都在 F 欄）、`COLS_V2`／`qtyCol:'S'` 因應欄位變多／总数量欄挪位。新增**表頭標題自動填入**
（`sheetTitleVar()`）：PDF 用客戶名/季節/年份（不含品牌線，`Naturalizer Spring2 2027`），
Excel 現拆 `BRAND:`/`SEASON:`（`NORDSTROM FALL1 2027`），兩邊都靠 `SEASON_WORD_MAP` 把
常見縮寫展開成全名——業務定案標題一律用全名。這輪也修掉一個嚴重的潛在 bug：**`xl/calcChain.xml`
沒有跟著公式儲存格搬家更新，會讓 Excel 直接拒開、錯誤訊息完全看不出原因**，詳見第 6 節；
順便把「列印範圍正則寫死欄位字母」「总数量公式欄位寫死 R」這兩處也一併參數化。全部是新功能
＋一個潛在正確性修復，依 semver 升 MINOR。
**`1.2.1` 修正鞋圖裁切誤切腳踝帶的 bug**：`SKETCH_CROP_TOP=0.20`（切掉最上面 20% 去除客人號碼）
在新一批沒有疊號碼的 PDF（`圖片測試用pdf\01`，VANESSA/VERA 系列）上直接把鞋子腳踝帶切斷，
改成 `findSketchContentTop()` 用逐列像素內容分布偵測「這是不是一段獨立的號碼疊字」，不是固定
切一個百分比，詳見第 6 節。34 份舊 PDF 全量回歸＋新的 5 份 VANESSA/VERA 都驗證過（含 Excel COM
開啟輸出檔逐張核對嵌入圖片），純 bug 修正，依 semver 升 PATCH。
**`1.2.2` 是 UI 微調**：`#runNote`（清空已選/開始處理按鈕列跟下方「處理結果」卡片之間的提示區塊）
加 `margin-top:20px`，讓兩個區塊間距更明顯，不動任何業務邏輯，依 semver 升 PATCH。
**`1.3.0` 讓 Excel 路線支援一個頁籤多個色號分列＋CAD ONLY 色號排除**：業務提供
`匯入用BOM表資料/260826/cad_only_rule.md`＋4 份 Nordstrom Rack 顏色配色規格 Excel
（CAMPBELL/GLENN/HOLLEY/PEMBROKE 8.21.26）測試檔，一開始以為只是「加一條排除規則」，
實測後發現改動範圍更大：這批新樣本一個頁籤可能有 2~7 個色號並列（色號是欄、材料是列），
但 `handleXlsxFiles()` 從 `1.1.0` 起就只讀 B 欄，等於很多款式（例如 `GLENN 8.21.26.xlsx`
的 `GRANT` 頁籤有 6 個色號）只會抓到第一個色號、其餘全部漏掉——這在 ANNI 舊樣本沒被發現，
因為舊樣本剛好都只有 1 個色號。要讓 CAD ONLY 排除有意義，必須先讓 Excel 路線支援多色號欄，
於是這次一併做了：色號欄動態偵測＋CAD ONLY 排除（`detectColorwayCols()`，用
`BRAND COLORWAY DESC:` 那一列判斷「有沒有真的開發」，不能用 `COLORWAYS` 表頭列——那一列
`COLOR 1~7` 是固定佔位標籤、不管有沒有用到都會印出來，一開始用錯訊號來源導致每個頁籤都
抓出 7 欄，多花一輪排查才改用 `BRAND COLORWAY DESC:`）；一個頁籤內多色號比照 PDF 分組
呈現（AskUserQuestion 跟使用者確認過，選「比照 PDF 分組」而非「各自獨立一列」）：共用序號、
A/B/C/D/F/G/H 合併儲存格、I 材料同色不同料才各自寫、J 顏色一律不合併；顏色欄改抓
`COLORWAY SHORT NAME:`（可讀名稱）取代 `BRAND COLORWAY DESC:`（無空格代碼），對照表才查得到；
材料尾端「_顏色」去尾邏輯改成逐行處理，修掉 `SUB WITH:` 替代料換行時只切到最後一行的 bug；
`MERGE_GROUP_COLS` 加入 `C`（楦底型體名，PDF 永遠空白不受影響）；圖片／組的對應從 style
名稱改成 `groupIdx`，因為同一份 Excel 裡 CONSTRUCTION NAME 可能重複（GERMAIN／GERMAIN TOO
都是 GLENN），style 當 key 會撞名覆蓋。用 3 份舊 ANNI＋4 份新 Nordstrom Rack 樣本合併回歸，
11 組／28 列／11 張鞋圖／3 個頁籤因色號全被排除而整組跳過（有清楚警告），Excel COM 開啟輸出檔
逐格核對合併範圍、SUM 公式、Shapes 數量全部正確。是新功能，依 semver 升 MINOR。
**`1.0.0`～`1.0.10` 的檔案都沒有保留**：那些修正是在驗收過程中就地改掉的，留著會是「標籤與內容不符」的陷阱檔。

---

## 8. 聯絡與交接資訊

- 使用單位：彰帝制鞋工廠（彰帝實業股份有限公司，英文名稱 CHANTY INDUSTRIAL CO., LTD.，
  畫面版號徽章統一使用英文名稱）
- 需求／驗收：本專案負責人（同 `Material_Consolidation`、`MRF-NL` 等內部工具）
- 規劃：透過 Claude 討論規格（2026-08-17），Claude Code 執行實作

---

## 9. 備份與部署

Vercel 部署尚未建立。GitHub 備份已完成：

- **GitHub（備份）**：https://github.com/lantispony/Quarterly_Sample_Development_Master_List
  （Private repo）。**`2026-08-18` 已 `git init`＋首個 commit（`9b53097`）＋push 到 `master`**，
  只推工具本身與文件（`.html`／`index.html`／`VERSION`／`CLAUDE.md`／
  規格書／`對照表_v1_預設值.json`／`verify_local_server.ps1`）；
  `匯入用BOM表資料/`、`參考用完成表單/`、`輸出用空白表單/`、`*.rar` 含真實客戶資料，
  已在 `.gitignore` 排除。**這台機器的 git identity 是本地（repo-only）設定的
  `lantispony`／`lantispony@gmail.com`，不是全域設定**——換一台機器或換 repo 要重設。
  之後每次改版照第 7 節升版號後，記得額外 commit＋push，不要讓本地又變回沒有安全網的狀態
- **Vercel**：根目錄 `index.html` 直接放跟離線版逐位元組相同的完整內容，不需要 `vercel.json`
- **入口頁**：上線拿到網址後，再回 `chanty-tools-portal` 加連結（國家/部門歸屬不確定就先問，
  不要自己猜）

## 1.3.1（2026-11-13）
工具名稱下方加上專案英文名稱 Quarterly_Sample_Development_Master_List（標題與分隔線之間；留白 4px、行高 1.5，依規範標準）；檔名改為 Quarterly_Sample_Master_List_ver_1_3_1.html。

## 1.3.3（2026-12-11）
Excel 路線新增 **ZANE 版面專用**處理（SE SIGNATURE，只有一份樣本，isZaneLayout() 偵測 C 欄有 PROTO/PATTERN REF:／CONSTRUCTION NAME/REF: 標籤才套用，其他版面不受影響）：標籤在 C 欄值在 D 欄（indLabelValueC()）、顏色沒有 COLORWAY SHORT NAME: 時退回 BRAND COLORWAY DESC:、材料尾巴「 - 顏色」只在跟該色號顏色名稱完全相同時才切掉。另 1.3.2：extractXlsxSketchForSheet() 一個頁籤多張圖時挑顯示面積最大的（避免抓到簽名檔）。ZANE 的 SEASON: 沒有括號補述，B 欄只有品牌（待業務確認要不要補）。檔名改為 Quarterly_Sample_Master_List_ver_1_3_3.html。

## 1.3.4（2026-12-11）
對照表預設值新增 ZANE 用詞條：材質 LEOPARD JAQUARD SATIN＝豹紋沙丁布、顏色 CAFÉ MULTI＝咖啡色（DICT、對照表_v1_預設值.json 兩處同步）。使用者瀏覽器已存過對照表（localStorage）時，loadDict() 靠 DICT_ADDED_134／DICT_ADDED_FLAG 一次性補入這兩筆（只補沒有的、不覆蓋使用者改過的值，補過不再補）；之後新增預設詞條要讓舊使用者也拿到，照這個模式加。檔名改為 Quarterly_Sample_Master_List_ver_1_3_4.html。
