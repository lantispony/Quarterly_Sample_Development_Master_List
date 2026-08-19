# CLAUDE.md — 季度開發樣品總表自動填表

> 版本號規則、命名規則、CSS Design Token、版本標籤格式、線上+離線雙軌部署等跨專案通用規範，
> 見 `D:\AI\personal_engineering_standards.md`，本文件只寫這個專案特有的東西。

**目前狀態：`1.0.11` 已實作完成並用 34 份真實 PDF 端到端驗證通過（2026-08-19）。**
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

單檔 HTML 離線工具，給彰帝制鞋內部使用：把客人（Caleres / Naturalizer）的一批
**Tech Pack BOM PDF**（`ProductSpec_*.pdf`）讀進來，用 pdf.js 座標式解析抓出款號、
客人號碼、楦頭號、鞋面材料、顏色、鞋圖，**以使用者現有的空白 xlsx 模板為底、用 JSZip
注入資料列與圖片**，輸出一份「季度開發銷樣樣品總表」，檔名
`{客戶名}_{季度}_{年份}_开发_销样樣品總表.xlsx`。

**這個工具只填 PDF 裡真的有的欄位**：自動 7 欄（A 序號 / B 品牌季節 / C 客人型体 /
E 鞋圖 / F 客人 / I 鞋面材料 / J 顏色）＋半自動 2 欄（G 楦頭號 / H 大底号，號碼自動、
新楦旧楦前綴人工，業務確認工具不判定）。其餘 14 欄（D 工厂型体、R 数量、S/T 日期、K~Q 與 U/V/W 進度追蹤欄）
PDF 裡沒有，一律留空給人工補。這條界線是刻意的，不是功能不全——見規格書第 10 節
「不要做的事」第一條。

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
| 鞋圖裁切（去白邊、切掉左上角客人號碼） | `cropSketch()`、`SKETCH_CROP_TOP` 常數 |
| **輸出 xlsx（模板注入）** | `buildXlsxBlob()` |
| ↳ 資料列寫進 `sheet1.xml` | `injectRows()`、`cellXml()` |
| ↳ **共用欄位合併儲存格**（A/B/E/F/G/H 整組共用；C／I 依儲存格是否留白細分連續段；J 顏色一律不合併，業務確認過會讓使用者誤以為顏色相同） | `computeMerges()`、`MERGE_GROUP_COLS`／`MERGE_RUN_COLS` 常數，`injectRows()` 裡插入 `<mergeCells>` 那段 |
| ↳ 圖片寫進 `xl/media` + `drawing1.xml` 錨定 | `injectDrawings()`、`ANCHOR` 常數 |
| ↳ 送出前擋下不合法的 XML（漏收尾標籤那類） | `assertXml()` |
| 內嵌的空白模板（base64） | `TEMPLATE_B64` 常數 |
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
對照表_v1_預設值.json             中英對照表預設值（25 材質 / 30 顏色），也是匯出匯入格式
匯入用BOM表資料/NAT BOM表資料/     34 份客人 Tech Pack PDF（回歸驗證樣本）
參考用完成表單/                    人工填好的當期總表（工作表 7.4），I/J 欄比對基準
輸出用空白表單/                    空白模板 xlsx（14,950 bytes），要 base64 內嵌進工具
NAT BOM表資料.rar                  PDF 原始壓縮檔（客人提供的原件）

Quarterly_Sample_Master_List_ver_1_0_11.html  單一交付檔案（HTML/CSS/JS + base64 模板全部在裡面）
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
- **鞋圖裁切的「切掉最上面 20%」是經驗值**：客人換版面、號碼位置變了就會裁錯（可能把鞋子切掉），
  改 `SKETCH_CROP_TOP` 一個常數即可，但不會有錯誤訊息，只能靠肉眼看輸出。
  實測 11 組的鞋子上緣都遠低於切線，目前有安全餘裕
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

目前版本：`1.0.11`（2026-08-19）。`1.0.0` 是首個可交付版本（PDF 解析、列骨架、多面併寫、鞋圖裁切嵌入、
模板注入輸出、對照表編輯／匯出匯入、線上離線雙軌、dirty 回報）；`1.0.1` 換掉換行判定的主訊號並修正對照表比對；`1.0.2` 依業務回饋把訊號順序定成「灰/白條紋為主、儲存格線條為輔」，並加上「只有中性灰階算訊號」的過濾；`1.0.3` 依使用者定案把多面併寫的連續寫法統一成 `面A~B：`（原本混用 `面1/2/3：`／`面1-8：`），不連續維持斜線；`1.0.4` 是 UI 微調：卡片1的「清空已選」改貼左、「開始處理」改貼右（`.btnrow-split`），不動業務邏輯；`1.0.5` 是另一輪 UI 微調：卡片標題數字改成圓圈徽章、卡片1/2 改左右並排、開始處理鈕的圖示/文字對齊與 disabled 狀態顏色修正、清空已選改成跟匯出 JSON 一樣永遠可點、對照表新增編號與鎖定/解鎖修改機制；`1.0.6` 是第三輪 UI 微調：拿掉工具標題下方的說明文字、拖拉上傳區icon/文字規格對齊 cost-aggregate-offline、材質/顏色對照表拆成兩張獨立卡片（各自的清單/修改/匯出匯入還原）、對照表的鎖定/解鎖機制改成正式的「草稿模式」（修改清單→取消修改+完成修改兩顆按鈕、取消時內容有變動要跳確認視窗）、卡片1/材質/顏色三張卡片改成同寬同高並排對齊；`1.0.7` 是第四輪 UI 微調：對照表清單改成固定顯示約 10 列（不用撐滿卡片高度）、拿掉「新增材質/顏色」獨立按鈕改成解鎖後清單最後一列的 `[+]`（可連按新增多筆，未填的在完成修改時自動丟棄）、修改清單鈕跟匯出/匯入/還原鈕互換尺寸（修改清單變一般大小、其餘三顆變小）；`1.0.8` 是第五輪 UI 微調：對照表清單改成完整看到第 10 列（`max-height 400→410px`）、五顆按鈕統一小尺寸、兩排按鈕拉開間距、清單編號改水平置中、卡片1的上傳區規格逐項對齊 cost-aggregate-offline；`1.0.9` 是第六輪 UI 微調：**修正 `開始處理` disabled 時淡成灰色看不出是黑色的問題**（改成永遠可點、永遠純黑，沒檔案時按下去用提示文字擋，不再用 disabled+變灰）、拿掉卡片標題的圓圈數字徽章只留標題、上傳區改回「內容自然高度」不撐滿卡片（配合清空已選/開始處理兩顆鈕搬到卡片外面、橫跨三張卡片寬度）、上傳區的 icon 換成跟 cost-aggregate-offline 完全一樣的上傳箭頭+托盤圖案、清空已選跟開始處理兩顆鈕改成量測後同寬；`1.0.10` 是第七輪調整：工具標題改為「每季開發銷樣樣品總表」、
卡片1的「尚未選擇檔案」移到上傳框下方靠左對齊、卡片2/3的筆數移到清單下方靠右對齊、對照表新增/改名
英文詞條時加上重複檢查（忽略大小寫與空白，擋下並提示、不做靜默覆蓋）；`1.0.11` 把 A/B/E/F/G/H
（品牌季節、鞋圖、客人、楦頭號、大底号）跟 C／I（客人型体、鞋面材料）從「值只填第一列、其餘留白」
改成真的合併儲存格＋垂直置中，J 顏色維持不合併——業務提供人工參考表單（_A 現況／_B 期望）逐格比對
定案的合併範圍，不是自己設計的規則。全部不動 PDF 解析與換行判定邏輯，依 semver 各升一次 PATCH。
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
