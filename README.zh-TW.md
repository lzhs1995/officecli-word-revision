<div align="center">

<img src="assets/logo.svg" alt="OfficeCLI Academic Word" width="720">

# OfficeCLI Academic Word

**`wordrev`命令列工具與agent技能，可重現地完成學術DOCX修訂與學位論文排版：保留來源檔、保護動態引用欄位，並明確記錄實際核驗範圍。**

[![Synthetic tests and packaging](https://github.com/lzhs1995/officecli-word-revision/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/lzhs1995/officecli-word-revision/actions/workflows/tests.yml)
[![License MIT](https://img.shields.io/badge/license-MIT-39744b)](LICENSE)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-356484)
![Native steps: macOS + Word](https://img.shields.io/badge/native_steps-macOS_%2B_Word-555)

[English](README.md) · [简体中文](README.zh-CN.md) · 繁體中文

[觀看示範](#demo) · [開始使用](#start) · [限制](#boundaries) · [更新紀錄](#更新紀錄) · [引用](#引用) · [Star 歷史](#star-歷史) · [自我檢查](#check)

<img src="assets/hero.svg" alt="示意圖：有 Word 時，wordrev 依序執行 init、audit（預設經 Word 渲染）、layout、build、verify；沒有 Word 時，make_thesis_fixture.py 產生 synthetic-thesis.docx 與 contract.json，thesis_integrity.py 寫出 check.json，檢查器遇到失敗的反例夾具以退出碼 2 結束" width="960">

<sub>文件處理流程示意圖，不含真實文稿。</sub>

</div>

`officecli-word-revision`提供`wordrev`命令與agent可讀技能。保留來源檔、另建候選稿、保護動態引用欄位，並明確記錄實際核驗範圍。目前為**開發預覽版 `0.1.0.dev5`**，並非無須設定、適用任意兩份DOCX的通用比較服務。

<a id="demo"></a>

## 示範

<a href="https://www.youtube.com/watch?v=jhrOrnbdLlM"><img src="https://i.ytimg.com/vi/jhrOrnbdLlM/maxresdefault.jpg" alt="30 秒看懂 DOCX 結構檢查" width="400"></a> <a href="https://www.youtube.com/watch?v=Y5JtJIIkwZU"><img src="https://i.ytimg.com/vi/Y5JtJIIkwZU/maxresdefault.jpg" alt="合成論文結構檢查" width="400"></a>
<br><sub>30 秒看懂 DOCX 結構檢查（0:30）· 合成論文結構檢查（3:19）· English / 繁體中文字幕 · 合成DOCX</sub>

以合成學術DOCX示範唯讀結構檢查、四個負例與Word唯讀畫面；本片未執行原生修訂、原生排版或Zotero引用更新。兩支影片皆為無聲剪輯版，附繁中／英文燒錄字幕。

## 功能

![macOS 多視窗全景：Terminal 離線五案例結構檢查、Microsoft Word 多節版面與動態 OOXML 功能變數檢視，以及 Preview 原生匯出 PDF 逐頁核驗](assets/features.png)

*圖 1. macOS Retina（`@2x`，純合成 DOCX 夾具）多視窗全景：Terminal 離線五案例結構檢查、Microsoft Word 多節版面與動態 OOXML 功能變數檢視，以及 Preview 原生匯出 PDF 逐頁核驗。*

### 1. 離線驗證結構正確的合成文件

無須開啟 Word，將產生的 DOCX 與配套契約交給 `thesis_integrity.py`。正例輸出 `status=PASS`（`rc=0`）、零錯誤，並統計 `TOC`、`REF`、`SEQ`、`PAGE`、`ZOTERO_ITEM` 與 `ZOTERO_BIBL` 功能變數數量。

### 2. 攔截失效參照與被裁切的圖片

負例夾具穩定傳回結束碼 `2`，供自動化腳本在匯出前停機：`missing-reference` 同時指出 `REFERENCE_TARGET_MISSING_OR_EMPTY` 與未被參照的標號 `figure11`；`clipped-image` 在固定行高裁切內嵌圖片時回報 `IMAGE_EXACT_LINE_HEIGHT`。

### 3. 核查多節論文版面與連續頁碼

涵蓋羅馬數字 `I–V` 前置頁（中英文摘要、主目錄、圖目錄、表目錄）、Word 標題導覽窗格，以及正文延續至附錄的阿拉伯頁碼；若附錄頁碼意外重新起算為 `1`，即觸發 `PAGE_NUMBER_RESTART`（`rc=2`，重現指令見下方「首次檢查」）。

### 4. 保護 Word 與 Zotero 動態功能變數

保留動態 `TOC` 目錄、雙向綁定的 `REF` 交互參照、`ADDIN ZOTERO_ITEM CSL_CITATION` 引文資料、依章節重編的 `SEQ` 圖表題注與結構化 `3×2` 表格，避免將動態功能變數壓平為靜態文字。

### 5. 原生 Word 匯出 PDF 與每頁重編註腳核驗

透過 Microsoft Word 匯出轉譯後的 PDF 供版面品管，結合頁面縮圖核對分頁流向，以及每頁重新自 `1` 起算的頁底註腳（第 1、2 頁均各自重編顯示註腳 `1`）。

### 6. 檢驗 `ADDIN ZOTERO_BIBL` 書目排序與段落

核對書目動態功能變數邊界、條目段落數與語種排序規則（如英文書目在前、中文書目在後），針對錯序或併段問題傳回 `BIBLIOGRAPHY_VISIBLE_ORDER_OR_CONTENT` 與 `BIBLIOGRAPHY_ENTRY_PARAGRAPHS`（`rc=2`）。

## 架構

![離線 DOCX 檢查、作業流程、外部 Word 與 Zotero、PDF 頁面轉圖，以及已儲存的功能變數快照](assets/architecture.png)

*圖 2. 實線表示呼叫，虛線表示讀取檔案或傳回結果。*

- **檢查合成文件。** `make_thesis_fixture.py` 產生 DOCX 與配套契約；`thesis_integrity.py` 讀取兩者，將結構檢查結果寫入 `check.json`。此路徑無須 Word。
- **準備並執行原生作業。** `wordrev init` 寫出作業檔供審閱。執行已審閱的作業時，流程會呼叫配接器，並以 OfficeCLI 操作文件。`audit` 預設透過 Word 轉譯來源檔案。需要更新引文功能變數的作業會呼叫 Word 增益集與 Zotero，之後再核對已儲存的文件。
- **核驗輸出。** Word 匯出 PDF，流程呼叫 Poppler 的 `pdftoppm` 將各頁轉成圖片，供逐頁檢視。另可用 `word_field_snapshot.py` 比較已儲存副本中的功能變數快照及傳入的頁數。[原生執行與限制](#boundaries)

## 為什麼用

| 沒有它 | 有了`wordrev` |
| --- | --- |
| 直接在原稿上修訂，沒有另外留下改動紀錄。 | 來源檔保持不變。`manuscript_revision`另建候選稿，產出原生追蹤修訂、接受／拒絕副本及品質檢查。 |
| 分節、頁碼、題注與書目只能靠肉眼檢查。 | `thesis_integrity.py`依與文件綁定的契約唯讀檢查這些項目，檢查失敗時退出碼為`2`。 |
| 工具說完成了，你卻不知道實際檢查了什麼。 | 結構檢查、原生排版、Zotero更新、視覺檢閱與學術有效性分開報告。 |

## 功能範圍

| 工作流程 | 支援範圍 | 必要輸入 |
|---|---|---|
| `manuscript_revision` | 原生追蹤修訂、接受／拒絕副本、版面與品質檢查 | 以原稿為格式依據、已確認內容，以及專案適配器；私人適配器不包含在本儲存庫 |
| `thesis_format` | 單章、章節批次或已合併論文的樣式、分節、頁碼、題注與書目格式 | 有版本的學校規範設定及明確樣式／分節對應；不自動合併章節 |
| 結構完整性檢查 | 唯讀核對內容區塊、分節、欄位、註腳、題注與書目 | DOCX及與該文件綁定的檢查契約 |

各階段的指紋與快取支援恢復作業。統計產物透過清單讀取；本專案不重新估計模型，也不呼叫NotebookLM。結構檢查、原生排版、Zotero更新、視覺檢閱與學術有效性，必須分開認定。

<a id="start"></a>

## 開始使用

**交給agent**

> 請讀我的officecli-word-revision工作副本中的AGENTS.md和docs/agent-quickstart.md，先用合成文件執行不需要Word的首次檢查，再告訴我：在任何原生Word步驟之前，我的論文作業需要準備哪些設定。

從[AGENTS.md](AGENTS.md)與[快速開始](docs/agent-quickstart.md)閱讀；情境規則在[技能入口](skills/officecli-word-revision/SKILL.md)。`audit`可能觸發原生操作：它會檢查工具，預設透過Word呈現。

**安裝CLI**（Python 3.10以上，CI測試3.11；POSIX shell；以下命令不會啟動Word）

```sh
git clone https://github.com/lzhs1995/officecli-word-revision.git && cd officecli-word-revision
python3 -m venv .venv && .venv/bin/python -m pip install .
.venv/bin/wordrev --version
.venv/bin/wordrev --help
```

`wordrev --version`會輸出`wordrev 0.1.0.dev5`。[pyproject.toml](pyproject.toml)定義實際`wordrev`入口。以上命令安裝目前的`main`，也就是CI測試的原始碼。若要改用固定開發執行期，請在安裝前執行`git checkout --detach 47f9d43be54f9320c14d32a39d4f0ce073bb4320`；該提交不含#11的原生收尾變更（見[原生執行與限制](#boundaries)）。正式作業應固定到已審閱的commit或版本；既有安裝與執行中作業沿原版本繼續，明確交接後才切換。

原生產製另需安裝Microsoft Word、OfficeCLI及Poppler（`pdfinfo`、`pdftoppm`、`pdftotext`、`pdfimages`）。建立或更新引用還需要Zotero桌面程式及Word外掛。本套件不會靜默安裝應用程式、授予權限或設定文獻庫。

## 首次檢查：不需要Word

在儲存庫根目錄執行，使用尚不存在的輸出目錄：

```sh
.venv/bin/python skills/officecli-word-revision/scripts/make_thesis_fixture.py   --out-dir ./example-run
.venv/bin/python skills/officecli-word-revision/scripts/thesis_integrity.py   --docx ./example-run/synthetic-thesis.docx   --contract ./example-run/contract.json   --output ./example-run/check.json
```

產生器寫入合成範例；檢查器讀取DOCX並寫出JSON報告，不改動文件。通過只代表契約涵蓋的結構項目。真實文件必須使用與其綁定的契約，不能直接套用合成範例契約。

反例包含`missing-reference`、`appendix-restart`、`bibliography-order`及`clipped-image`，以`--case`選擇，例如`--case appendix-restart --out-dir ./bad-restart`。產生器會核對預期結果；對失敗反例單獨執行檢查器，退出碼為`2`。詳見[結構檢查契約](skills/officecli-word-revision/references/thesis-integrity.md)。

## 處理真實文件

先讀[情境規則](skills/officecli-word-revision/SKILL.md)及`wordrev init --help`，明確設定來源、適配器／規範、輸出與對應關係。`manuscript-revision`初始化需要已確認內容來源及專案適配器；論文排版初始化需要指定範圍。內建人大規範是依使用者提供快照建立的示例profile，不保證符合學校目前全部要求。其他學校須自建適用profile，逐項核實規範來源，不自動套用人大預設值。

作業設定已審閱、原生環境與協調已準備好後：

```sh
.venv/bin/wordrev audit --job /absolute/path/job.json --resume
.venv/bin/wordrev layout --job /absolute/path/job.json --resume
.venv/bin/wordrev build --job /absolute/path/job.json --resume
.venv/bin/wordrev verify --job /absolute/path/job.json   --run-dir /absolute/path/run --resume
```

**`audit`不是純離線命令。** 它會檢查工具鏈，預設會透過Word呈現來源稿；`layout`也會先呼叫稽核。執行前須完成原生資源協調，並先檢視稽核結果再進行寫入。保持`notebooklm`停用、`statistics.allow_execution=false`，輸出與來源及既有終稿分開。

<a id="boundaries"></a>

## 原生執行與限制

- **同一Word／Zotero整合實例只能有一個原生寫入者。** 不同agent必須共用協調機制與OS鎖；不同輸出目錄或工具名稱不構成平行寫入授權。已固定文件的獨立閱讀與離線檢查可以並行。
- 逾時或關閉結果不明時保留恢復證據，先讀回原操作；不得僅為取得乾淨狀態而清除pending、終止他人的程式或重送作業。
- **macOS＋Microsoft Word**已有原生路徑實測，驗收範圍仍依各實際作業記錄。有界的Windows Word-only PDF worker另完成過一次合成原生匯出／關閉／退出週期及獨立PDF檢查。**Windows完整產製流程、雙worker效能及Windows Zotero外掛路徑尚未驗收**；Linux適合靜態與合成檢查，不提供原生Word排版。
- 動態Zotero引用與書目欄位須走Word外掛路徑。OfficeCLI、文獻庫API或截圖不能代替原生欄位建立／更新；巨集返回也不代表更新完成；Refresh也不能從無到有建立書目。
- 已知原生AutoFit路徑曾遇Word `-10006`錯誤；此次文件更新不代表已修復，須核對實際版本與環境的原生證據。
- CI在Ubuntu與macOS執行合成測試與套件檢查，另在Windows執行一項已準備匯出檔的身分測試；不執行需授權的Word／Zotero，也不認證研究結論。人大規範設定並非校方背書。

PDF服務將原生收尾與離線檢查分開。`--native-only`保留凍結PDF並回報`NATIVE_CLOSED_AWAITING_QA`，不宣稱完整驗收，也不代表外部資源已歸還。已登記的worker別名共用既有原生鎖與pending標記。Windows透過`Window.Hwnd`綁定所屬文件、要求正常Quit，並在PowerShell宿主結束後另做一次唯讀退出觀察。詳見[macOS原生階段](skills/officecli-word-revision/references/mac-word-pdf.md)及[Windows worker證據](skills/officecli-word-revision/references/windows-word-pdf.md)。這些功能隨[#11](https://github.com/lzhs1995/officecli-word-revision/pull/11)加入；固定開發執行期`47f9d43`不包含它們。

## 版本範圍

以下依GitHub儲存庫記錄於**2026-12-05**：

| 渠道 | 身分 | 意義 |
|---|---|---|
| `main` | `0.1.0.dev5`／`a627a71`（2026-11-30） | 安裝命令使用、CI測試的原始碼；在固定執行期之後加入#10–#14，包括#11的原生收尾變更；尚未發布 |
| 固定開發執行期 | `0.1.0.dev5`／`47f9d43be54f9320c14d32a39d4f0ce073bb4320` | 上述可選的固定版本；屬開發預覽，不承諾穩定產製 |
| 最新release | [`v0.1.0.dev5`](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev5)／`9ef3f11`（2026-10-24） | 比上面兩列都舊，雖然套件版本相同 |

套件版本與Git提交不是同一身分；不能假設同套件版本的舊tag就指向此提交。

## 三個專案的分工

| 專案 | 責任 | 邊界 |
|---|---|---|
| [Multi-Agent Collaboration（MAC）](https://github.com/lzhs1995/multi-agent-collaboration) | 協作、交接、所有權與恢復協議 | 不會讓共用Word實例變成可安全平行寫入 |
| [thesis-refiner](https://github.com/lzhs1995/thesis-refiner) | 論文審閱、證據判斷與作者決策 | 科學驗收與文件品質檢查分開 |
| **OfficeCLI Academic Word** | DOCX產製、欄位、格式及原生Word／PDF核驗 | 消費已確認內容／結果，不估計模型、不呼叫NotebookLM |

這是互補責任，不是自動安裝相依關係或權限授予。統計工具位於上游；詳見[RStudio銜接](docs/rstudio-integration.md)。

## 供agent使用

從[AGENTS.md](AGENTS.md)與[快速開始](docs/agent-quickstart.md)閱讀。Claude及Gemini入口指向同一份規則。各客戶端對檔名探索、技能安裝及引用方式的支援不同，**不能因檔案存在就宣稱自動載入或普遍相容**；不會自動探索時，明確要求agent先讀指定檔案。

CLI與技能應來自同一提交。只沿客戶端文件所述方式註冊或複製`skills/officecli-word-revision`，先檢查既有目標；不自動重設MCP，也不自動遷移執行中作業。

## 文件與開發

- [稿件修訂](skills/officecli-word-revision/references/manuscript-revision.md)、[學位論文排版](skills/officecli-word-revision/references/thesis-format.md)
- [全書整合指南](skills/officecli-word-revision/references/full-thesis-formatting.md)、[規範來源](skills/officecli-word-revision/references/ruc-rule-sources.json)、[電子附錄](skills/officecli-word-revision/references/electronic-appendices.md)
- [原生收尾](skills/officecli-word-revision/references/native-closeout-evidence.md)、[呈現與交付證據](skills/officecli-word-revision/references/rendering-and-handoff-evidence.md)
- [舊維護說明](docs/MAINTENANCE-NOTES.md)、[變更紀錄](CHANGELOG.md)、[發布檢查表](docs/release.md)；有日期的報告保留其歷史範圍。舊維護說明完整保留先前的簡體中文指南，包括已知限制清單與RStudio一節。

<a id="check"></a>

## 自我檢查

```sh
.venv/bin/python -m unittest discover   -s skills/officecli-word-revision/scripts -p 'test_*.py' -v
.venv/bin/python -m pip wheel . --no-deps --wheel-dir dist
```

這是`Synthetic tests and packaging` workflow的最後兩步，在Ubuntu與macOS以Python 3.11執行。在此之前，CI會安裝套件、執行`wordrev --version`，並對有效範例與四個反例執行檢查器，預期退出碼分別為`0`與`2`。`a627a71`的CI執行中，Ubuntu job的單元測試結尾如下：

```text
Ran 228 tests in 25.474s

OK (skipped=1)
```

安全通報方式見[SECURITY.md](SECURITY.md)。公開內容限通用程式、規則與合成範例。真實論文、資料集、私人適配器、憑證與執行日誌不應進入公開變更。程式採MIT授權；外部軟體與字型沿各自授權。本專案不是Microsoft、OfficeCLI、Zotero或中國人民大學的官方產品。

## 更新紀錄

| 版本 | 改動 | 發布日期 |
| --- | --- | --- |
| [0.1.0.dev5](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev5) | 源綁定稿件角色會比較完整執行屬性和限定屬性，並採用保守的參考文獻與格式檢查。 | 2026-10-24 |
| [0.1.0.dev4](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev4)（預發布） | 支援源綁定的摘要、關鍵字和參考文獻格式，並加入角色側車驗證。 | 2026-10-24 |
| [0.1.0.dev3](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev3)（預發布） | 保留 RUC 設定和原生 Word 格式，同時整合 Word 驗證與有限跨工具指引。 | 2026-09-27 |
| [0.1.0-dev.1](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0-dev.1)（預發布） | 首個公開 OfficeCLI Academic Word 開發預覽，包含合成測試與打包。 | 2026-09-10 |

完整紀錄見 [CHANGELOG.md](CHANGELOG.md) 與 [Releases](https://github.com/lzhs1995/officecli-word-revision/releases)。

## 相關專案

![圖 3. 修訂流程呼叫 OfficeCLI 處理文件，其他儲存庫各自負責不同的研究任務。](assets/related-projects.png)

以下 GitHub 資料核查於臺北時間 2026-12-08 21:34。各儲存庫的預設分支均為 `main`。GitHub 將本專案與表中的儲存庫均標為非 fork。

### 外部相依工具

| 儲存庫 | 分工與原始碼 | 星標 | SPDX | 最近提交（UTC） |
| --- | --- | ---: | --- | --- |
| [iOfficeAI/OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) | 文件操作。上游 Word 處理器可在 DOCX 中新增元素；本專案的流程呼叫其執行檔並查核結果檔案。 [原始碼](https://github.com/iOfficeAI/OfficeCLI/blob/95b66e3392a33ec6150cbb2a18b2efaa99cabf76/src/officecli/Handlers/Word/WordHandler.Add.cs#L18-L21) | 33,843 | Apache-2.0 | [2026-12-08 08:24:06](https://github.com/iOfficeAI/OfficeCLI/commit/95b66e3392a33ec6150cbb2a18b2efaa99cabf76) |

本次文件更新未複製 OfficeCLI 的程式碼。 [本專案呼叫位置](https://github.com/lzhs1995/officecli-word-revision/blob/f088992eb269832fccaae68dbb24725b792fbb43/skills/officecli-word-revision/scripts/word_revision_pipeline.py#L274-L279)

### 相關研究儲存庫

| 儲存庫 | 分工與原始碼 | 星標 | SPDX | 最近提交（UTC） |
| --- | --- | ---: | --- | --- |
| [thesis-refiner](https://github.com/lzhs1995/thesis-refiner) | 評閱稿件，盤點 DOCX 並追溯論點的證據。 [原始碼](https://github.com/lzhs1995/thesis-refiner/blob/05f33acfdb57a33f9c8a3b50ce755863c404270e/scripts/workflow.py#L56-L63) | 0 | MIT | [2026-12-05 21:26:00](https://github.com/lzhs1995/thesis-refiner/commit/05f33acfdb57a33f9c8a3b50ce755863c404270e) |
| [clauder-rstudio-workbench](https://github.com/lzhs1995/clauder-rstudio-workbench) | 在具名 RStudio 工作階段中進行統計分析。[RStudio 整合指南](docs/rstudio-integration.md)說明如何將分析結果用於文件。 [原始碼](https://github.com/lzhs1995/clauder-rstudio-workbench/blob/8a2d0fa52af780abd1bfaf31c369987571ec84fa/skills/clauder-rstudio-workbench/clauder_workbench/mcp_client.py#L219-L227) | 0 | MIT | [2026-12-08 13:16:36](https://github.com/lzhs1995/clauder-rstudio-workbench/commit/8a2d0fa52af780abd1bfaf31c369987571ec84fa) |
| [yang-ppt-framework](https://github.com/lzhs1995/yang-ppt-framework) | 製作可編輯的 PowerPoint 研究架構圖。 [原始碼](https://github.com/lzhs1995/yang-ppt-framework/blob/846a6066fd2a16fb9430bddd2380185bdfe72bbf/SKILL.md#L21-L25) | 0 | MIT | [2026-12-05 21:26:24](https://github.com/lzhs1995/yang-ppt-framework/commit/846a6066fd2a16fb9430bddd2380185bdfe72bbf) |
| [academic-llm-wiki](https://github.com/lzhs1995/academic-llm-wiki) | 維護研究筆記，查核引文與連結。 [原始碼](https://github.com/lzhs1995/academic-llm-wiki/blob/9cd70c99f152b0c6147514bccfe22908988cc458/tools/wiki-lint.py#L138-L143) | 0 | MIT | [2026-12-05 21:26:45](https://github.com/lzhs1995/academic-llm-wiki/commit/9cd70c99f152b0c6147514bccfe22908988cc458) |
| [RUC-thesisdown](https://github.com/lzhs1995/RUC-thesisdown) | 規劃中的 bookdown 範本，目前只發布了狀態頁。 [狀態](https://github.com/lzhs1995/RUC-thesisdown/blob/57a5044b67afbd7beacd10046369e50d559bc7dc/README.md#L5-L11) | 0 | 未標示 | [2026-12-05 20:51:11](https://github.com/lzhs1995/RUC-thesisdown/commit/57a5044b67afbd7beacd10046369e50d559bc7dc) |
| [multi-agent-collaboration](https://github.com/lzhs1995/multi-agent-collaboration) | 協調多個 agent 的任務分工與交接。 [原始碼](https://github.com/lzhs1995/multi-agent-collaboration/blob/992b4482785d07379706237338619053c01349d7/scripts/collaboration_profile.py#L40-L48) | 0 | MIT | [2026-12-08 12:59:46](https://github.com/lzhs1995/multi-agent-collaboration/commit/992b4482785d07379706237338619053c01349d7) |

## 引用

如果 OfficeCLI Academic Word 對已發表的研究有幫助，請引用：

```text
Lu, R. (2026). OfficeCLI Academic Word (Version 0.1.0.dev5) [Computer software]. https://github.com/lzhs1995/officecli-word-revision
```

```bibtex
@software{Lu_OfficeCLI_Academic_Word_2026,
author = {Lu, Ruipeng},
license = {MIT},
month = oct,
title = {{OfficeCLI Academic Word}},
url = {https://github.com/lzhs1995/officecli-word-revision},
version = {0.1.0.dev5},
year = {2026}
}
```

GitHub 儲存庫側欄的「Cite this repository」按鈕會根據 [CITATION.cff](CITATION.cff) 給出相同的 APA 與 BibTeX 條目。

## Star 歷史

[![Star History Chart](https://api.star-history.com/svg?repos=lzhs1995/officecli-word-revision&type=Date)](https://star-history.com/#lzhs1995/officecli-word-revision&Date)

[MIT授權](LICENSE) · © 2026 lzhs1995
