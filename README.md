# Markdown → Word 模板轉換

將 Markdown 轉成 Word（`.docx`），並可套用公司模板或內建命名樣式的 **Agent Skill** 與命令列工具組。

## 功能摘要

- **格式對應**：標題 H1–H6、表格（含交替列色）、圍欄程式碼（含語言標籤）、有序／無序清單（巢狀至多三層）、粗體／斜體、行內程式碼、超連結、圖片、引用、分隔線。
- **模板**：上傳 `.docx` 時可選 **clone**（保留頁首頁尾與版面）或 **extract**（萃取字型與段落樣式至新文件）。
- **內建樣式**：`api-doc`、`report`、`meeting-notes`、`tech-spec`（不需自備模板亦可輸出一致外觀）。

詳細元素對照、兩種模板模式差異與常見問題，見 [`SKILL.md`](SKILL.md)。

## 適用情境（觸發技能時）

例如：「把這份 markdown 轉成 word」、「套用公司模板產出 docx」、「用 api-doc 模板輸出 word」、「markdown 轉 word 保留格式」，或「內容是這份 md，請產出 Word」。

## 環境需求

```bash
pip install python-docx mistune
```

（若使用隔離環境，請依專案慣例安裝，不必使用 `--break-system-packages`。）

## 目錄結構

```
markdown-to-word-template/
├── README.md                 # 本說明
├── SKILL.md                  # Agent 執行步驟、路徑說明、進階 API
└── scripts/
    ├── md_to_word.py         # 主要 CLI：一般 Markdown → Word
    └── sia_aware_convert.py  # 選用：SIA 模板智慧對應、章節插入、--analyse
```

## 快速使用（本機）

以下路徑請依你的專案根目錄調整；範例以本儲存庫為準。

**Windows（PowerShell）範例：**

```powershell
$script = "e:\Project\AI\AgentSkills\markdown-to-word-template\scripts\md_to_word.py"
python $script input.md -o output.docx
```

**套用使用者模板（保留頁首頁尾）：**

```powershell
python $script input.md --template template.docx --mode clone -o output.docx
```

**僅萃取模板樣式：**

```powershell
python $script input.md --template template.docx --mode extract -o output.docx
```

**內建模板：**

```powershell
python $script input.md --builtin api-doc -o output.docx
python $script --list-builtins
```

## 內建模板一覽

| 名稱 | 說明 |
|------|------|
| `api-doc` | API 文件風格（藍色標題、Calibri） |
| `report` | 正式報告（深灰標題、Arial） |
| `meeting-notes` | 會議記錄（綠色標題、Calibri） |
| `tech-spec` | 技術規格（深色標題、Segoe UI） |

## SIA 模板（選用）

若模板為 SIA 結構化樣式，可使用 `scripts/sia_aware_convert.py`：支援 `--analyse` 檢視樣式、`--chapter` 指定插入位置、`--list-chapters` 等。使用方式見該檔案頂部說明。

## 與 Agent 環境的差異

[`SKILL.md`](SKILL.md) 中的路徑（例如 `/mnt/skills/user/...`）對應雲端／沙盒環境；在本機或 CI 請改為上述 `scripts\md_to_word.py` 的實際路徑。

## 授權與貢獻

若本技能隸屬於上層儲存庫，請依該儲存庫的授權與貢獻指南為準。
