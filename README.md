# 📚 pdf-quiz-study-kit

> **將 PDF 題庫一鍵整理成「逐題詳解＋隱藏白色答案 Word 檔」與「滑鼠懸停看答案＋可點擊累加／刪除星號並記憶保存的單檔離線互動刷題 HTML」之 AI Agent 技能包。**

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg)](https://www.python.org/)
[![Offline HTML](https://img.shields.io/badge/HTML-100%25_Offline_Single_File-10B981.svg)](#✨-互動刷題-html-核心功能)

---

## 🎯 為什麼做這個技能？

準備證照或課程測驗時，拿到的 PDF 題庫常遇到幾個痛點：
1. **只有題號與答案，缺乏詳細解釋**（甚至 PDF 裡只有零散的漂浮註解、或有少量翻譯錯誤／答案勘誤）。
2. **答案直接寫在旁邊或以螢光筆／括號標示**，練習時一眼就看到答案，無法自我測驗。
3. **Word 不支援滑鼠移入顯示／移開隱藏**，複習重點題（錯題星號）也不容易動態加星與篩選。

**`pdf-quiz-study-kit`** 將整個工作流程標準化並工具化：

```mermaid
flowchart LR
    A["原始 PDF 題庫<br/>(表格 / 螢光筆 / PDF 註解 / 附圖)"] --> B["解析結構化 JSON<br/>保留縮排、圖片與原註解"]
    B --> C["AI 平行產生逐題詳解<br/>自動檢查勘誤與翻譯誤差"]
    C --> D["橫式 A4 Word 詳解版<br/>白色隱藏答案＋重點星號"]
    C --> E["單檔離線互動 HTML<br/>懸停看答案＋點題號增減星號"]
    E -. "星號雙向同步" .-> D
```

---

## ✨ 互動刷題 HTML 核心功能

轉出的 `.html` **不需連網、不需架站、不依賴任何外部套件**，傳給朋友雙擊即可用瀏覽器（Chrome / Edge / Safari）開啟：

- **👀 滑鼠移入看答案、移開即隱藏**：「答案」欄與「說明」欄預設皆為隱藏遮罩（支援單選、多選與多行組合是非題），滑鼠移入立刻顯示、移開自動隱藏；點擊格子可固定顯示。
- **⭐ 點擊題號自由加星號／減星／取消**：
  - **左鍵點題號**：`0 → * → ** → *** → **** → ★×5` 持續累加星號（標記高頻錯題超方便！）。
  - **右鍵點題號／按 `−`**：減少 1 顆星號。
  - **按 `✕`**：一鍵取消該題所有星號（含預設星號）。
- **💾 雙重記憶保存，重開不遺失**：
  - **自動記憶（`localStorage`）**：每次點擊立即自動保存，同一台電腦重開檔案會自動還原上次最後的星號狀態。
  - **永久保存進度（`💾 保存進度到 HTML 檔`）**：一鍵將最新星號紀錄寫回或匯出成新的 HTML 檔，換電腦或分享給同學也能保留標記！
- **🔍 強大篩選與搜尋**：依題型分頁切換、**`★ 僅顯示重點星號題`**、**`★★+` 多星高頻題篩選**、即時關鍵字搜尋，以及列印模式自動展開全部答案與詳解。

---

## 🧪 立即試用 Demo（5 題原創範例）

本倉庫不包含任何受版權保護的外部課程或認證題庫，特別附上一份 5 題原創示範題庫供您直接體驗：
- 下載或複製本倉庫後，直接雙擊開啟 [examples/demo_interactive.html](./examples/demo_interactive.html) 即可體驗所有懸停顯示、點擊累加星號、保存進度與篩選功能！

---

## 📂 專案結構

```text
pdf-quiz-study-kit/
├── SKILL.md                      # AI Agent 核心技能規範與 5 階段作業流程
├── README.md                     # 本說明文件
├── LICENSE                       # MIT 授權條款
├── .gitignore                    # Git 忽略清單
├── scripts/
│   └── quiz_kit.py               # 8 合 1 CLI 自動化轉換、同步與驗證工具
└── examples/
    ├── demo_questions.json       # 5 題原創範例結構化題庫
    └── demo_interactive.html     # 由 CLI 直接產出的單檔離線互動刷題 Demo
```

---

## 🚀 安裝與使用指南

### 1. 安裝 Python 相依套件
```bash
pip install pymupdf pdfplumber python-docx
```

### 2. 安裝至 AI Coding Agent

* **Google Antigravity (AGY)**：
  ```powershell
  # 僅安裝於目前專案（區域技能，推薦團隊分享）
  git clone https://github.com/chenhsichuan/pdf-quiz-study-kit.git .agents/skills/pdf-quiz-study-kit

  # 或安裝於本機全域技能（所有專案共用）
  git clone https://github.com/chenhsichuan/pdf-quiz-study-kit.git "$HOME\.gemini\config\skills\pdf-quiz-study-kit"
  ```
* **Claude Code / Codex**：
  ```bash
  git clone https://github.com/chenhsichuan/pdf-quiz-study-kit.git .claude/skills/pdf-quiz-study-kit
  ```
* **使用方式**：安裝後直接把 PDF 題庫放進資料夾，對 AI 說：
  > 「請使用 `pdf-quiz-study-kit` 技能，幫我把這份 PDF 題庫轉成含逐題詳解與隱藏答案的 Word 檔，並產出可滑鼠移入看答案、可點擊題號加星號與記憶保存的互動 HTML 檔。」

### 3. 直接執行 CLI 工具（進階手動操作）
```bash
# 檢查 PDF 版型（表格式或螢光筆式）
python scripts/quiz_kit.py inspect-pdf --pdf your_exam.pdf --output inspect.json

# 抽取題庫 JSON（含圖片與原 PDF 註解）
python scripts/quiz_kit.py extract-pdf --pdf your_exam.pdf --images-dir images --output bank.json

# 產生白色隱藏答案 Word 檔
python scripts/quiz_kit.py build-docx --input-json bank_explained.json --images-dir images --output exam_hidden.docx --hide-answers

# 產生單檔離線互動 HTML（也可直接由 --input-docx 轉換）
python scripts/quiz_kit.py build-html --input-json bank_explained.json --images-dir images --output exam_interactive.html
```
更多子命令（`export-batches`、`merge-notes`、`sync-stars`、`verify`）請參閱 [SKILL.md](./SKILL.md)。
