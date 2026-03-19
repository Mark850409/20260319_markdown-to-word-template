---
name: markdown-to-word-template
description: >
  將 Markdown 文件轉換為 Word (.docx) 格式，並套用制式模板樣式，確保格式完整保留。
  支援使用者上傳的 .docx 模板（保留頁首頁尾/樣式），或從模板萃取樣式套用至新文件，
  以及預設的命名模板（api-doc、report、meeting-notes、tech-spec）。
  Markdown 元素對應：H1-H6 標題、表格（含交替色列）、圍欄程式碼區塊（含語言標籤）、
  有序/無序清單（支援巢狀）、粗體、斜體、行內程式碼、超連結、圖片、引用區塊、分隔線。
  當使用者說「把這份 markdown 轉成 word」、「套用公司模板產出 docx」、
  「用 api-doc 模板輸出 word」、「markdown 轉 word 保留格式」時立即啟用此技能。
  即使使用者只是說「幫我產一份 word 文件，內容是這份 md 檔」也應觸發此技能。
---

# Markdown → Word 模板轉換技能

## 快速決策表

| 情境 | 使用方式 |
|------|----------|
| 使用者上傳 `.docx` 模板，要保留頁首頁尾 | `--template file.docx --mode clone` |
| 使用者上傳 `.docx` 模板，只要套用字型/顏色 | `--template file.docx --mode extract` |
| 使用預設的 API 文件樣式 | `--builtin api-doc` |
| 使用預設的報告樣式 | `--builtin report` |
| 使用預設的會議記錄樣式 | `--builtin meeting-notes` |
| 使用預設的技術規格樣式 | `--builtin tech-spec` |
| 無模板，純轉換 | 不加任何模板參數 |

---

## 執行步驟

### Step 1：安裝依賴

```bash
pip install python-docx mistune --break-system-packages -q
```

### Step 2：取得腳本

腳本路徑：`/mnt/skills/user/markdown-to-word-template/scripts/md_to_word.py`

如需修改，先複製到工作目錄：
```bash
cp /mnt/skills/user/markdown-to-word-template/scripts/md_to_word.py /home/claude/
```

### Step 3：準備輸入檔案

- **Markdown 檔**：若使用者貼上內容，先存成 `/home/claude/input.md`
- **模板檔**：若使用者上傳 `.docx`，位於 `/mnt/user-data/uploads/` 下

```bash
# 儲存貼上的 Markdown 內容
cat > /home/claude/input.md << 'EOF'
# 標題
內容...
EOF
```

### Step 4：執行轉換

```bash
SCRIPT=/mnt/skills/user/markdown-to-word-template/scripts/md_to_word.py

# 模式 A：Clone 模板（保留頁首頁尾）
python3 $SCRIPT input.md \
  --template /mnt/user-data/uploads/template.docx \
  --mode clone \
  -o /home/claude/output.docx

# 模式 B：萃取樣式
python3 $SCRIPT input.md \
  --template /mnt/user-data/uploads/template.docx \
  --mode extract \
  -o /home/claude/output.docx

# 模式 C：預設命名模板
python3 $SCRIPT input.md \
  --builtin api-doc \
  -o /home/claude/output.docx

# 模式 D：純轉換
python3 $SCRIPT input.md -o /home/claude/output.docx
```

### Step 5：驗證輸出

```bash
python3 << 'PYEOF'
from docx import Document
doc = Document('/home/claude/output.docx')
paras = [p for p in doc.paragraphs if p.text.strip()]
tables = doc.tables
print(f"段落數: {len(paras)}, 表格數: {len(tables)}")
for p in paras[:5]:
    print(f"  [{p.style.name}] {p.text[:60]}")
PYEOF
```

### Step 6：輸出給使用者

```bash
cp /home/claude/output.docx /mnt/user-data/outputs/output.docx
```

然後用 `present_files` 工具呈現檔案。

---

## Markdown → Word 元素對應

| Markdown | Word 樣式 |
|----------|-----------|
| `# 標題` | Heading 1 |
| `## 標題` | Heading 2 |
| `### 標題` | Heading 3 |
| `**粗體**` | Bold run |
| `*斜體*` | Italic run |
| `` `行內碼` `` | Courier New + 灰底 |
| ` ```程式碼區塊``` ` | Courier New + 灰底邊框 |
| `| 表格 |` | Table Grid 樣式 + 交替行色 |
| `- 清單` | List Bullet / List Bullet 2 |
| `1. 清單` | List Number / List Number 2 |
| `> 引用` | Quote 樣式 |
| `---` | 段落下底線 |
| `[文字](url)` | Hyperlink 樣式 |
| `![圖片](path)` | 嵌入圖片（路徑存在時）或佔位文字 |

---

## 兩種模板模式的差異

### Mode: clone（預設，推薦）
- 以模板 `.docx` 為基底文件開啟
- **保留**：頁首、頁尾、頁面尺寸、邊距、所有樣式定義
- **清空**：Body 內容（只保留 sectPr）
- **適用**：公司有固定信頭、頁碼格式、章節格式的模板

### Mode: extract
- 開啟全新文件，從模板複製樣式屬性
- **複製**：字型、大小、顏色、段距（Normal、Heading 1-6、List 等）
- **不複製**：頁首頁尾、頁面設定（但會複製頁面尺寸/邊距）
- **適用**：只需要套用品牌字體顏色，不需要頁首頁尾

---

## 內建模板說明

```bash
python3 $SCRIPT --list-builtins
```

| 名稱 | 說明 |
|------|------|
| `api-doc` | API 文件：藍色標題（#1F4E79 / #2E74B5），Calibri 字型 |
| `report` | 正式報告：深灰標題，Arial 字型 |
| `meeting-notes` | 會議記錄：綠色標題，Calibri 字型 |
| `tech-spec` | 技術規格：深色標題，Segoe UI 字型 |

---

## 常見問題排除

**Q: 表格樣式跑掉**
→ 確認 Markdown 表格格式正確（需有 `|---|` 分隔行）

**Q: 圖片顯示為佔位文字**
→ 圖片路徑需為本機絕對路徑，相對路徑請先轉絕對路徑

**Q: Clone 模式後頁首不見**
→ 確認模板的頁首設定在 `sections[0].header`，且 `is_linked_to_previous = False`

**Q: 巢狀清單超過 3 層**
→ 腳本最多支援 3 層，第 4 層以上會回退到第 3 層樣式

**Q: 使用者模板有特殊字型**
→ Clone 模式會自動保留，但輸出電腦需安裝該字型才能正常顯示

---

## 進階：在 Python 中直接呼叫

```python
import sys
sys.path.insert(0, '/mnt/skills/user/markdown-to-word-template/scripts')
from md_to_word import (
    convert_tokens_to_docx, strategy_clone, strategy_extract,
    apply_builtin_template, BUILTIN_TEMPLATES
)
import mistune
from docx import Document

md_text = "# 標題\n\n內容..."
md_parser = mistune.create_markdown(renderer='ast')
tokens = md_parser(md_text)

# 使用 clone 模式
doc = strategy_clone('/path/to/template.docx')
convert_tokens_to_docx(doc, tokens)
doc.save('output.docx')
```
