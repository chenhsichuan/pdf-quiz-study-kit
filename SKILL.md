---
name: pdf-quiz-study-kit
description: >-
  將 PDF 題庫轉換為含逐題詳解的橫式 A4 Word 檔（可將答案設為白色隱藏並於題號加星號），
  再進一步產出單檔離線互動刷題 HTML（支援滑鼠移入看答案與詳解、點擊題號累加與取消星號、
  自動記憶與匯出保存進度、跨版本星號同步）。當使用者要求「把 PDF 題庫轉成 Word 加說明欄」、
  「將答案設成白色隱藏」、「製作滑鼠移入顯示答案的 HTML」、「點擊題號加星號或取消星號並記憶」、
  或「同步 HTML 與 Word 星號」時使用。
---

# PDF Quiz Study Kit（PDF 題庫轉 Word 詳解與互動刷題 HTML 技能）

## Overview

本技能完整封裝「從原始 PDF 題庫 → 結構化擷取 → 逐題繁體中文詳解與勘誤 → 白色隱藏答案 Word 版 → 單檔離線互動刷題 HTML」的端到端工作流程。

支援兩種常見題庫 PDF 版型：
1. **表格式題庫（Table Mode）**：含 `[題號, 答案, 題目]` 表格、跨頁合併列圖片、程式碼縮排及 PDF 漂浮文字註解（`Text` Annotations）。
2. **混合／螢光筆標記題庫（Highlight Mode）**：是非表格＋「第 N 題」段落、黃底向量高光選項答案、以及「組合是非題／配對題／填空題」行內解答自動抽離遮蔽。

## Dependencies

執行 `scripts/quiz_kit.py` 需安裝以下 Python 套件：
```bash
pip install pymupdf pdfplumber python-docx
```
（選用：若需用本機 Word COM 匯出 PDF 預覽，Windows 需安裝 `pywin32` 與 Microsoft Word。）

## Quick Start

```bash
# 1. 偵測 PDF 版型、註解與圖片數量
python scripts/quiz_kit.py inspect-pdf --pdf exam.pdf --output work/inspect.json

# 2. 解析 PDF 成標準 JSON（自動判斷 table 或 highlight 模式）
python scripts/quiz_kit.py extract-pdf --pdf exam.pdf --images-dir work/images --output work/bank.json

# 3. 切分尚未填寫說明的題目成批次，供平行 AI 代理撰寫詳解
python scripts/quiz_kit.py export-batches --input-json work/bank.json --output-dir work/batches --batch-size 40 --only-empty-notes

# 4. 合併 AI 產出的詳解 JSON（保留原 PDF 註解）
python scripts/quiz_kit.py merge-notes --input-json work/bank.json --notes-dir work/notes --output work/bank_explained.json --preserve-existing

# 5. 產出橫式 A4 Word 詳解檔（--hide-answers 將答案文字設為純白 #FFFFFF）
python scripts/quiz_kit.py build-docx --input-json work/bank_explained.json --images-dir work/images --output out/exam_hidden.docx --title "模擬試題" --hide-answers

# 6. 產出單檔離線互動 HTML（滑鼠移入顯示答案／說明、點題號增減星號與自動記憶）
python scripts/quiz_kit.py build-html --input-json work/bank_explained.json --images-dir work/images --output out/exam_interactive.html --title "模擬試題"

# 7. 若在 HTML 更新過星號，可將最新星號反向同步回 Word 題號
python scripts/quiz_kit.py sync-stars --from-html out/exam_interactive.html --input-docx out/exam_hidden.docx --output out/exam_starred.docx

# 8. 驗證 Word 與 HTML 完整性
python scripts/quiz_kit.py verify --docx out/exam_starred.docx --html out/exam_interactive.html --expected-total 5 --expect-hidden-answers
```

## End-to-End Workflow（標準作業流程）

### 階段 1：偵測 PDF 結構與保留原始註解
1. 先執行 `inspect-pdf` 檢查頁數、表格、內嵌圖片、黃底向量高光與 PDF 文字註解。
2. 執行 `extract-pdf` 抽取所有題目與圖片：
   - **表格式 PDF**：利用 PyMuPDF `get_text("dict")` 保留程式碼前導縮排、智慧合併中文斷行並保護 URL 斷行（如 `<container>/<file>.jpg`）；PDF `Text` 註解會依垂直 Y 座標自動對應至該題 `notes` 並標記 `is_orig_note: true`，同時清理 `\r\n` 與 `$\rightarrow$` → `→`。
   - **混合／螢光筆 PDF**：自動將組合是非題的 `（是）／（否）`、配對題的彩色標籤及行內 `第一空／第二空` 抽離至 `answer` 欄位，避免題幹洩漏答案。

### 階段 2：平行產生逐題詳解與答案勘誤
1. 用 `export-batches --only-empty-notes` 將缺說明的題目切分為每批約 35–45 題的 JSON。
2. 平行指派子代理撰寫繁體中文純文字詳解，**嚴格遵守格式規則**：
   - 禁止使用 Markdown 語法（`**`、`###`、反引號 `` ` ``）或 LaTeX（`$...$`），改用 `「」`、`→` 與 `\n\n` 分段。
   - **單／複選題**：第 1 段說明正確答案與原理，第 2 段簡述各誤選項為何不選（約 160–320 字元，確保 Word 橫式單頁不溢位）。
   - **是非題**：2–4 句指出正確原理或錯誤關鍵（約 60–140 字元）。
   - **技術勘誤檢查**：若題庫原答案明顯與官方文件矛盾，在詳解中說明正確技術行為並加上 `【題庫答案勘誤提醒】...`；若有圖片題（`image_context`）須將圖表／程式碼細節納入解說。
3. 執行 `merge-notes --preserve-existing` 彙整並確認 100% 覆蓋率與零殘留符號。

### 階段 3：產出 Word 詳解版與隱藏答案版
1. 執行 `build-docx` 產出橫式 A4 四欄表格（`題號 | 答案 | 題目 | 說明`），設定表頭跨頁重複（`w:tblHeader`）、列不跨頁截斷（`w:cantSplit`）、`bottom_margin = 1.45 cm` 與 `footer_distance = 0.65 cm`（防止長詳解撞到頁尾）。
2. **保留區隔**：原 PDF 註解之「說明」欄套用淺藍底 `#EDF5FC`，新撰詳解使用白底。
3. **隱藏答案**：加上 `--hide-answers` 即將所有「答案」欄文字設為純白 `#FFFFFF`（讀者平時看不見，反白或調深字色即可顯示）。
4. **注意絕對不覆蓋前版**：每次結構或狀態變更應另存新檔。

### 階段 4：轉換為單檔離線互動 HTML
1. 執行 `build-html`（可吃 `bank_explained.json` 或直接吃整理好的 `.docx`）產出 100% 離線單一 `.html` 檔（圖片自動轉 Base64、無任何外部 CDN 相依）：
   - **懸停看答案／詳解**：滑鼠移入「答案」或「說明」欄立即顯示，移開即隱藏；點擊可固定顯示。
   - **點擊題號累加與刪除星號**：左鍵點題號 `+1` 顆星（`0 → * → ** → *** → **** → ★×5` 無上限），右鍵或點下方 `−` 減 1 顆星，點 `✕` 取消該題所有星號（含預設星號）。
   - **雙重記憶保存**：每次點擊即時寫入該檔案專屬 `STORAGE_KEY` 的 `localStorage`（同一瀏覽器重開自動還原）；點工具列 **`💾 保存進度到 HTML 檔`** 可將最新 `#saved-stars-data` JSON 永久寫回或匯出獨立 HTML 檔供跨電腦使用。
   - **多維度篩選**：分區切換、★ 重點星號題篩選、`★★+` 高頻多星篩選、即時關鍵字搜尋、全開／全關與列印最佳化。

### 階段 5：跨版本題號對照與雙向同步
- 當使用者提供舊版題庫的星號清單要套用到新版題庫時，**務必先以文字相似度比對題幹**（不可盲信題號數字，新版常有題目順序移位或合併補充題庫），確認後再寫入。
- 若在 HTML 調整完星號，可用 `sync-stars` 同步寫回新的 `.docx` 檔；若勘誤修正題庫答案（如組合是非題），記得同步更新 Word 與 HTML 兩邊並執行 `verify`。

## Utility Scripts（`scripts/quiz_kit.py` 子命令一覽）

| 子命令 | 主要用途 | 關鍵參數 |
| :--- | :--- | :--- |
| `inspect-pdf` | 偵測 PDF 版型與資源 | `--pdf`, `--output` |
| `extract-pdf` | 抽取題目、答案、圖片與註解 | `--pdf`, `--output`, `--images-dir`, `--mode auto\|table\|highlight` |
| `export-batches` | 切分缺說明題目批次 JSON | `--input-json`, `--output-dir`, `--batch-size`, `--only-empty-notes` |
| `merge-notes` | 合併多批詳解 JSON 並清理格式 | `--input-json`, `--notes-dir`, `--output`, `--preserve-existing` |
| `build-docx` | 產出橫式 A4 Word（支援隱藏答案／星號） | `--input-json`, `--output`, `--hide-answers`, `--stars-json` |
| `build-html` | 產出單檔離線互動 HTML | `--input-json` 或 `--input-docx`, `--output`, `--storage-key` |
| `sync-stars` | 將 HTML 星號狀態同步回 Word | `--from-html`, `--input-docx`, `--output` |
| `verify` | 檢核 Word 與 HTML 完整性 | `--docx`, `--html`, `--expected-total`, `--expected-stars`, `--expect-hidden-answers` |

## Common Mistakes（常見陷阱）

1. **忽略跨版題號移位**：不同版本 PDF 的題號常因合併「補充題庫」或增刪題目而改變；套用星號清單前必須先比對題幹文字，不可只看題號。
2. **忘記清除題幹內嵌解答**：組合是非題或配對填空題常把 `（是）／（否）` 或 `(註：依答案 True...)` 直接印在題目文字中；只把答案欄設白卻沒清洗題幹會導致洩題。
3. **Word 頁尾與長詳解重疊**：橫式 A4 下若 `bottom_margin` 與 `footer_distance` 同為 `1.27 cm`，超長詳解列會撞到頁碼；應維持 `bottom_margin=1.45cm`、`footer_distance=0.65cm` 與超過 500 字元降為 `9.0pt`。
4. **HTML 多行答案被 `position: absolute` 截斷**：組合是非題的 3–4 行答案若用絕對定位顯示會溢出或被裁切，應維持 `.ans-val` 在正常文件流中撐開高度。
5. **Windows PowerShell 中文亂碼**：在繁體中文 Windows 執行 CLI 務必先設定 `[Console]::OutputEncoding = [System.Text.Encoding]::UTF8;`。
