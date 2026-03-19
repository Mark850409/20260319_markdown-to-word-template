#!/usr/bin/env python3
"""
sia_aware_convert.py — SIA 模板智慧對應轉換工具

功能：
  1. 自動掃描 SIA .docx 模板，辨識所有段落樣式（含自訂 SIA 樣式）
  2. 智慧對應 Markdown 元素 → 對應 Word 樣式（標題→標題、表格→表格樣式...）
  3. 支援指定章節插入：將 Markdown 內容插入指定章節後方
  4. 支援全文轉換（clone 模式）或僅套用樣式（extract 模式）
  5. 提供 --analyse 模式，顯示模板所有樣式供使用者確認/覆蓋

Usage:
  # 分析模板樣式（必看！先執行這個了解你的模板）
  python sia_aware_convert.py --analyse template.docx

  # 全文轉換，自動套用 SIA 樣式
  python sia_aware_convert.py input.md --template template.docx -o output.docx

  # 指定插入章節（章節編號 or 標題關鍵字）
  python sia_aware_convert.py input.md --template template.docx --chapter "3.0" -o output.docx
  python sia_aware_convert.py input.md --template template.docx --chapter "API 規格" -o output.docx

  # 覆蓋預設樣式對應（JSON 格式）
  python sia_aware_convert.py input.md --template template.docx \\
      --style-map '{"paragraph":"SIA 條文內容","table_cell":"SIA 表格文字"}' -o output.docx

  # 列出可用章節
  python sia_aware_convert.py --list-chapters template.docx
"""

import argparse
import copy
import json
import os
import re
import sys
from pathlib import Path

# ── Dependencies ─────────────────────────────────────────────────────────────
try:
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches, Cm
    from docx.enum.style import WD_STYLE_TYPE
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("ERROR: python-docx not installed. Run: pip install python-docx --break-system-packages")
    sys.exit(1)

try:
    import mistune
except ImportError:
    print("ERROR: mistune not installed. Run: pip install mistune --break-system-packages")
    sys.exit(1)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 1: Template Analyser
# ══════════════════════════════════════════════════════════════════════════════

def analyse_template(template_path: str) -> dict:
    """
    Scan all paragraph styles in a .docx template and suggest
    smart Markdown → Word style mappings.

    Returns:
        {
            'all_styles': {name: {id, font, size, bold, color}},
            'suggested':  {markdown_element: word_style_name},
            'chapters':   [{index, text, style, level}],
        }
    """
    doc = Document(template_path)

    # ── Collect all paragraph styles ──────────────────────────────────────────
    all_styles = {}
    for s in doc.styles:
        if s.type != WD_STYLE_TYPE.PARAGRAPH:
            continue
        info = {'name': s.name, 'id': s.style_id}
        try:
            if s.font.name:                    info['font'] = s.font.name
            if s.font.size:                    info['size_pt'] = round(s.font.size.pt, 1)
            if s.font.bold:                    info['bold'] = True
            if s.font.italic:                  info['italic'] = True
            if s.font.color and s.font.color.type:
                info['color'] = str(s.font.color.rgb)
        except Exception:
            pass
        all_styles[s.name] = info

    # ── Collect chapters (headings) from body ────────────────────────────────
    chapters = []
    for i, para in enumerate(doc.paragraphs):
        txt = para.text.strip()
        if not txt:
            continue
        sname = para.style.name
        if _is_heading_style(sname):
            chapters.append({
                'index': i,
                'text':  txt,
                'style': sname,
                'level': _guess_heading_level(sname),
            })

    # ── Smart mapping: Markdown element → best matching Word style ────────────
    suggested = _build_smart_mapping(all_styles)

    return {
        'all_styles': all_styles,
        'suggested':  suggested,
        'chapters':   chapters,
    }


def _is_heading_style(sname: str) -> bool:
    keywords = ['heading', '標題', 'head', 'title', 'sia heading']
    return any(k in sname.lower() for k in keywords)


def _guess_heading_level(sname: str) -> int:
    """Guess heading level from style name."""
    s = sname.lower()
    for i in range(1, 7):
        if f' {i}' in s or f'h{i}' == s[-2:] or f'heading{i}' in s.replace(' ', ''):
            return i
    return 1


def _build_smart_mapping(all_styles: dict) -> dict:
    """
    Build Markdown element → Word style mapping using keyword matching.
    Priority: SIA custom styles > standard Word styles > fallback.
    """
    style_names = list(all_styles.keys())

    def pick(*keyword_groups, fallback='Normal'):
        """Try each keyword group in order, return first match."""
        for keywords in keyword_groups:
            if isinstance(keywords, str):
                keywords = [keywords]
            for kw in keywords:
                for name in style_names:
                    if kw.lower() in name.lower():
                        return name
        return fallback

    return {
        # Headings
        'heading_1': pick(['sia heading 1'], ['heading 1', '標題 1', 'h1', 'title 1'], fallback='Heading 1'),
        'heading_2': pick(['sia heading 2'], ['heading 2', '標題 2', 'h2'], fallback='Heading 2'),
        'heading_3': pick(['sia heading 3'], ['heading 3', '標題 3', 'h3'], fallback='Heading 3'),
        'heading_4': pick(['sia heading 4'], ['heading 4', '標題 4', 'h4'], fallback='Heading 4'),
        'heading_5': pick(['sia heading 5'], ['heading 5', '標題 5'], fallback='Heading 5'),
        'heading_6': pick(['sia heading 6'], ['heading 6', '標題 6'], fallback='Heading 6'),
        # Body text
        'paragraph':    pick(['sia 條文', '條文內容', 'sia body', 'body text'], ['normal'], fallback='Normal'),
        # Code
        'code':         pick(['sia 程式', '程式碼', 'sia code', 'code', 'monospace'], fallback='Normal'),
        # Tables
        'table_header': pick(['sia 表格標題', '表格標題', 'table head', 'table header'], fallback='Normal'),
        'table_cell':   pick(['sia 表格文字', '表格文字', 'table text', 'table cell'], fallback='Normal'),
        # Lists
        'list_bullet':  pick(['list bullet', 'bullet'], fallback='List Bullet'),
        'list_number':  pick(['list number', 'number'], fallback='List Number'),
        # Special
        'note':         pick(['sia 附註', '附註', 'note', 'annotation'], fallback='Normal'),
        'definition':   pick(['sia 定義', '定義', 'definition'], fallback='Normal'),
        'blockquote':   pick(['sia 附註', 'quote', '引用'], fallback='Normal'),
    }


def print_analysis(info: dict) -> None:
    """Pretty-print template analysis results to stdout."""
    styles = info['all_styles']
    chapters = info['chapters']
    suggested = info['suggested']

    # Separate SIA/custom styles from standard
    custom = {n: v for n, v in styles.items() if
              not any(n.startswith(p) for p in ['Normal', 'Heading', 'Default', 'No ', 'List', 'Caption',
                                                  'Footer', 'Header', 'TOC', 'Hyperlink', 'Quote',
                                                  'Table', 'Body', 'Balloon'])}
    standard = {n: v for n, v in styles.items() if n not in custom}

    print("\n" + "═"*60)
    print("  SIA 模板分析結果")
    print("═"*60)

    print(f"\n【自訂段落樣式】（共 {len(custom)} 個）")
    for name, info_s in sorted(custom.items()):
        attrs = []
        if info_s.get('font'):    attrs.append(f"字型:{info_s['font']}")
        if info_s.get('size_pt'): attrs.append(f"{info_s['size_pt']}pt")
        if info_s.get('bold'):    attrs.append("粗體")
        if info_s.get('color'):   attrs.append(f"#{info_s['color']}")
        print(f"  • {name:<25s}  {', '.join(attrs)}")

    print(f"\n【標準 Word 樣式】（共 {len(standard)} 個）")
    std_names = sorted(standard.keys())
    for i in range(0, len(std_names), 4):
        row = std_names[i:i+4]
        print("  " + "  |  ".join(f"{n:<20s}" for n in row))

    print(f"\n【章節結構】（共 {len(chapters)} 個標題）")
    for c in chapters:
        indent = "  " * (c['level'] - 1)
        print(f"  {indent}[{c['index']:2d}] {c['text'][:55]}")

    print(f"\n【智慧樣式對應】（自動推薦，可用 --style-map 覆蓋）")
    md_labels = {
        'heading_1': 'Markdown #    (H1)',
        'heading_2': 'Markdown ##   (H2)',
        'heading_3': 'Markdown ###  (H3)',
        'paragraph': 'Markdown 段落',
        'code':      'Markdown 程式碼',
        'table_header': '表格標題列',
        'table_cell':   '表格內容格',
        'list_bullet':  '無序清單',
        'list_number':  '有序清單',
        'note':         '附註/引用區塊',
    }
    for key, label in md_labels.items():
        target = suggested.get(key, 'Normal')
        print(f"  {label:<22s} → {target}")

    print("\n【使用範例】")
    print("  # 全文轉換")
    print("  python sia_aware_convert.py input.md --template template.docx -o output.docx")
    print("\n  # 插入到指定章節")
    if chapters:
        ex_ch = chapters[0]['text'][:20]
        print(f"  python sia_aware_convert.py input.md --template template.docx --chapter \"{ex_ch}\" -o output.docx")
    print("\n  # 覆蓋樣式對應")
    p_style = suggested.get('paragraph', 'Normal')
    print(f'  python sia_aware_convert.py input.md --template template.docx \\')
    print(f'      --style-map \'{{"paragraph":"{p_style}"}}\' -o output.docx')
    print("═"*60 + "\n")


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 2: Chapter-aware Insertion
# ══════════════════════════════════════════════════════════════════════════════

def find_chapter_insert_point(doc: Document, chapter_query: str):
    """
    Find the paragraph index to insert content AFTER.

    Supports:
      - Chapter number prefix: "3", "3.0", "3.1", "第3章"
      - Title keyword substring: "API 規格", "安全規範"

    Returns: (paragraph_index, paragraph_object) or (None, None)
    """
    query = str(chapter_query).strip().lower()

    # Extract numeric part (e.g. "第3.0章" → "3")
    num_match = re.search(r'(\d+)', query)
    query_num = num_match.group(1) if num_match else None

    best_match = (None, None)

    for i, para in enumerate(doc.paragraphs):
        txt = para.text.strip()
        if not txt:
            continue
        if not _is_heading_style(para.style.name):
            continue

        txt_lower = txt.lower()

        # 1. Exact number prefix match (e.g. text starts with "3." or "3 " or "3\t")
        if query_num:
            para_num = re.match(r'^(\d+)', txt)
            if para_num and para_num.group(1) == query_num:
                return i, para  # Best: exact chapter number

        # 2. Keyword substring match
        if query in txt_lower and len(query) > 1:
            best_match = (i, para)

    return best_match


def insert_after_chapter(doc: Document, anchor_idx: int,
                          tokens: list, style_map: dict) -> int:
    """
    Insert converted markdown content after the paragraph at anchor_idx.

    Strategy: build content in a scratch document, then splice XML elements
    into the main document body immediately after the anchor paragraph.
    """
    body = doc.element.body
    anchor_el = doc.paragraphs[anchor_idx]._element

    # Build content in a scratch doc that shares the same styles
    scratch = Document()
    _copy_all_styles(doc, scratch)

    convert_tokens_with_sia_styles(scratch, tokens, style_map)

    # Collect elements from scratch (paragraphs + tables, skip empty leading para)
    new_els = []
    for child in scratch.element.body:
        tag = child.tag
        if tag.endswith('}p') or tag.endswith('}tbl'):
            # Skip the default empty paragraph at start
            if tag.endswith('}p'):
                text = ''.join(t.text or '' for t in child.iter() if t.tag.endswith('}t'))
                if not text.strip() and not new_els:
                    continue
            new_els.append(copy.deepcopy(child))

    # Splice: insert after anchor_el in body
    ref = anchor_el
    for el in new_els:
        ref.addnext(el)
        ref = el

    return len(new_els)


def _copy_all_styles(src_doc: Document, dst_doc: Document) -> None:
    """Copy all paragraph styles from src into dst document via XML clone."""
    src_styles_el = src_doc.styles.element
    dst_styles_el = dst_doc.styles.element

    for style_el in src_styles_el:
        if style_el.get(qn('w:type')) != 'paragraph':
            continue
        style_id = style_el.get(qn('w:styleId'), '')
        # Check if already exists in dst
        exists = any(
            el.get(qn('w:styleId')) == style_id
            for el in dst_styles_el
        )
        if not exists:
            dst_styles_el.append(copy.deepcopy(style_el))


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 3: SIA-aware Markdown → Word Renderer
# ══════════════════════════════════════════════════════════════════════════════

HEADING_LEVEL_KEY = {
    1: 'heading_1', 2: 'heading_2', 3: 'heading_3',
    4: 'heading_4', 5: 'heading_5', 6: 'heading_6',
}


def convert_tokens_with_sia_styles(doc: Document, tokens: list, style_map: dict) -> None:
    """Convert mistune AST token list into docx, using the given style_map."""
    for token in tokens:
        t = token.get('type')

        if t in ('blank_line', 'newline'):
            continue

        elif t == 'heading':
            level = token['attrs']['level']
            skey = HEADING_LEVEL_KEY.get(level, 'heading_6')
            style = style_map.get(skey, f'Heading {level}')
            para = _safe_add_para(doc, style)
            render_inline(para, token.get('children', []))

        elif t == 'paragraph':
            style = style_map.get('paragraph', 'Normal')
            para = _safe_add_para(doc, style)
            render_inline(para, token.get('children', []))

        elif t == 'block_code':
            attrs = token.get('attrs') or {}
            _add_code_block(doc, token.get('raw', ''), attrs.get('info', ''), style_map)

        elif t == 'table':
            _add_table(doc, token, style_map)

        elif t == 'list':
            is_ordered = token.get('attrs', {}).get('ordered', False)
            _render_list(doc, token, is_ordered, style_map, level=1)

        elif t == 'block_quote':
            style = style_map.get('blockquote', 'Normal')
            for child in token.get('children', []):
                if child.get('type') == 'paragraph':
                    para = _safe_add_para(doc, style)
                    render_inline(para, child.get('children', []))

        elif t == 'thematic_break':
            _add_horizontal_rule(doc)

        elif t == 'html':
            text = re.sub(r'<[^>]+>', '', token.get('raw', ''))
            if text.strip():
                _safe_add_para(doc, 'Normal').add_run(text.strip())


def _safe_add_para(doc: Document, style_name: str):
    """Add paragraph with style, falling back to Normal if style missing."""
    try:
        return doc.add_paragraph(style=style_name)
    except Exception:
        return doc.add_paragraph()


# ── Inline Rendering ──────────────────────────────────────────────────────────

def render_inline(paragraph, children: list, bold=False, italic=False) -> None:
    """Recursively render inline tokens (bold, italic, code, links, images)."""
    for child in children:
        t = child.get('type')

        if t == 'text':
            run = paragraph.add_run(child['raw'])
            if bold:   run.bold = True
            if italic: run.italic = True

        elif t == 'strong':
            render_inline(paragraph, child.get('children', []), bold=True, italic=italic)

        elif t == 'emphasis':
            render_inline(paragraph, child.get('children', []), bold=bold, italic=True)

        elif t == 'codespan':
            run = paragraph.add_run(child['raw'])
            run.font.name = 'Courier New'
            run.font.size = Pt(9)
            _shade_run(run, 'F0F0F0')

        elif t == 'link':
            url  = child.get('attrs', {}).get('url', '#')
            text = _flatten_text(child.get('children', []))
            _add_hyperlink(paragraph, url, text)

        elif t == 'image':
            attrs = child.get('attrs', {})
            _insert_image_or_placeholder(paragraph, attrs.get('url', ''), attrs.get('alt', 'image'))

        elif t in ('softbreak', 'linebreak'):
            paragraph.add_run('\n')

        elif t == 'raw_html':
            text = re.sub(r'<[^>]+>', '', child.get('raw', ''))
            if text.strip():
                paragraph.add_run(text)


def _flatten_text(children: list) -> str:
    parts = []
    for c in children:
        if c.get('type') == 'text':
            parts.append(c.get('raw', ''))
        elif 'children' in c:
            parts.append(_flatten_text(c['children']))
    return ''.join(parts)


def _shade_run(run, fill_hex: str) -> None:
    rPr = run._r.get_or_add_rPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    rPr.append(shd)


def _shade_cell(cell, fill_hex: str) -> None:
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    tcPr.append(shd)


def _add_hyperlink(paragraph, url: str, text: str) -> None:
    try:
        rel_id = paragraph.part.relate_to(
            url,
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
            is_external=True,
        )
        hl = OxmlElement('w:hyperlink')
        hl.set(qn('r:id'), rel_id)
        r  = OxmlElement('w:r')
        rPr = OxmlElement('w:rPr')
        rs = OxmlElement('w:rStyle')
        rs.set(qn('w:val'), 'Hyperlink')
        rPr.append(rs); r.append(rPr)
        t_el = OxmlElement('w:t')
        t_el.text = text
        r.append(t_el); hl.append(r)
        paragraph._p.append(hl)
    except Exception:
        run = paragraph.add_run(text)
        run.underline = True
        run.font.color.rgb = RGBColor(0x00, 0x70, 0xC0)


def _insert_image_or_placeholder(paragraph, src: str, alt: str) -> None:
    if src and os.path.isfile(src):
        try:
            paragraph.add_run().add_picture(src, width=Inches(4))
            return
        except Exception:
            pass
    run = paragraph.add_run(f'[🖼 {alt}]')
    run.italic = True
    run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)


# ── Block Elements ────────────────────────────────────────────────────────────

def _add_code_block(doc: Document, code_text: str, lang: str, style_map: dict) -> None:
    """Add a fenced code block using the 'code' style from style_map."""
    style = style_map.get('code', 'Normal')
    para = _safe_add_para(doc, style)
    para.paragraph_format.left_indent = Cm(0.5)
    para.paragraph_format.right_indent = Cm(0.5)
    para.paragraph_format.space_before = Pt(4)
    para.paragraph_format.space_after  = Pt(4)

    pPr = para._p.get_or_add_pPr()
    # Gray background
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'F5F5F5')
    pPr.append(shd)
    # Border
    pBdr = OxmlElement('w:pBdr')
    for side in ('top', 'left', 'bottom', 'right'):
        b = OxmlElement(f'w:{side}')
        b.set(qn('w:val'), 'single'); b.set(qn('w:sz'), '4')
        b.set(qn('w:space'), '4');    b.set(qn('w:color'), 'CCCCCC')
        pBdr.append(b)
    pPr.append(pBdr)

    # Language label
    if lang:
        lr = para.add_run(f'{lang}\n')
        lr.font.name = 'Courier New'; lr.font.size = Pt(8)
        lr.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    run = para.add_run(code_text.rstrip('\n'))
    run.font.name = 'Courier New'
    run.font.size = Pt(9)


def _add_table(doc: Document, token: dict, style_map: dict) -> None:
    """Add a markdown table using SIA table styles."""
    children = token.get('children', [])
    head_sec = next((c for c in children if c.get('type') == 'table_head'), None)
    body_sec = next((c for c in children if c.get('type') == 'table_body'), None)

    hcells = head_sec.get('children', []) if head_sec else []
    brows  = body_sec.get('children', []) if body_sec else []

    if not hcells:
        return

    cols  = len(hcells)
    table = doc.add_table(rows=1 + len(brows), cols=cols)
    table.style = 'Table Grid'

    hdr_style  = style_map.get('table_header', 'Normal')
    cell_style = style_map.get('table_cell', 'Normal')

    # ── Header row ────────────────────────────────────────────────────────────
    for i, ct in enumerate(hcells[:cols]):
        cell = table.rows[0].cells[i]
        try:
            cell.paragraphs[0].style = doc.styles[hdr_style]
        except Exception:
            pass
        render_inline(cell.paragraphs[0], ct.get('children', []), bold=True)
        _shade_cell(cell, '1F3864')
        # Make text white
        for run in cell.paragraphs[0].runs:
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # ── Body rows ─────────────────────────────────────────────────────────────
    for r_idx, row_tok in enumerate(brows):
        row = table.rows[r_idx + 1]
        for c_idx, ct in enumerate(row_tok.get('children', [])[:cols]):
            cell = row.cells[c_idx]
            try:
                cell.paragraphs[0].style = doc.styles[cell_style]
            except Exception:
                pass
            render_inline(cell.paragraphs[0], ct.get('children', []))
            # Alternating row shade
            if r_idx % 2 == 1:
                _shade_cell(cell, 'EBF3FB')

    doc.add_paragraph()  # Spacer after table


def _render_list(doc: Document, list_token: dict, is_ordered: bool,
                 style_map: dict, level: int) -> None:
    """Render list items, up to 3 nesting levels."""
    bkey  = 'list_number' if is_ordered else 'list_bullet'
    style = style_map.get(bkey, 'List Number' if is_ordered else 'List Bullet')

    for item in list_token.get('children', []):
        para = _safe_add_para(doc, style)
        if level > 1:
            para.paragraph_format.left_indent = Inches(0.25 * (level - 1))

        for child in item.get('children', []):
            ct = child.get('type')
            if ct in ('block_text', 'paragraph'):
                render_inline(para, child.get('children', []))
            elif ct == 'list':
                nested_ordered = child.get('attrs', {}).get('ordered', False)
                _render_list(doc, child, nested_ordered, style_map, min(level + 1, 3))
            elif ct == 'block_code':
                attrs = child.get('attrs') or {}
                _add_code_block(doc, child.get('raw', ''), attrs.get('info', ''), style_map)


def _add_horizontal_rule(doc: Document) -> None:
    para = doc.add_paragraph()
    pPr  = para._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot  = OxmlElement('w:bottom')
    bot.set(qn('w:val'), 'single'); bot.set(qn('w:sz'), '6')
    bot.set(qn('w:color'), 'AAAAAA')
    pBdr.append(bot); pPr.append(pBdr)


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 4: Document Strategies (clone / extract / plain)
# ══════════════════════════════════════════════════════════════════════════════

def strategy_clone(template_path: str) -> Document:
    """Open template and clear body content (keep styles + header/footer)."""
    doc  = Document(template_path)
    body = doc.element.body
    for child in list(body)[:-1]:   # keep final sectPr
        body.remove(child)
    return doc


def strategy_extract(template_path: str) -> Document:
    """New document with styles copied from template."""
    template = Document(template_path)
    doc      = Document()
    _copy_all_styles(template, doc)

    # Copy page layout
    try:
        src = template.sections[0]; dst = doc.sections[0]
        dst.page_width    = src.page_width
        dst.page_height   = src.page_height
        dst.left_margin   = src.left_margin
        dst.right_margin  = src.right_margin
        dst.top_margin    = src.top_margin
        dst.bottom_margin = src.bottom_margin
    except Exception:
        pass

    return doc


# ══════════════════════════════════════════════════════════════════════════════
# SECTION 5: CLI Entry Point
# ══════════════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description='SIA 模板智慧對應 Markdown 轉換工具',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument('input',            nargs='?', help='輸入 Markdown 檔 (.md)')
    parser.add_argument('-o', '--output',   help='輸出 .docx 路徑')
    parser.add_argument('--template',       help='.docx 模板路徑')
    parser.add_argument('--mode',           choices=['clone', 'extract'], default='clone',
                        help='clone: 保留頁首頁尾 | extract: 僅套用樣式（預設 clone）')
    parser.add_argument('--chapter',        help='指定插入章節（章節號碼或標題關鍵字）')
    parser.add_argument('--style-map',      help='JSON 格式的樣式對應覆蓋，例如 \'{"paragraph":"SIA 條文內容"}\'')
    parser.add_argument('--analyse',        metavar='TEMPLATE', help='分析指定模板樣式後退出')
    parser.add_argument('--list-chapters',  metavar='TEMPLATE', help='列出模板所有章節後退出')

    args = parser.parse_args()

    # ── Analyse-only mode ─────────────────────────────────────────────────────
    if args.analyse:
        if not os.path.isfile(args.analyse):
            print(f"ERROR: 找不到模板檔 {args.analyse}")
            sys.exit(1)
        info = analyse_template(args.analyse)
        print_analysis(info)
        return

    # ── List chapters mode ────────────────────────────────────────────────────
    if args.list_chapters:
        if not os.path.isfile(args.list_chapters):
            print(f"ERROR: 找不到模板檔 {args.list_chapters}")
            sys.exit(1)
        info = analyse_template(args.list_chapters)
        print(f"\n{'─'*50}")
        print(f"  {args.list_chapters} 章節列表")
        print(f"{'─'*50}")
        for c in info['chapters']:
            indent = '  ' * (c['level'] - 1)
            print(f"  [{c['index']:2d}] {indent}{c['text']}")
        print(f"{'─'*50}\n")
        print("使用範例：")
        if info['chapters']:
            ex = info['chapters'][0]['text'][:15]
            print(f'  python sia_aware_convert.py input.md --template {args.list_chapters} --chapter "{ex}" -o output.docx')
        return

    # ── Conversion mode ───────────────────────────────────────────────────────
    if not args.input:
        parser.print_help()
        sys.exit(1)

    if not os.path.isfile(args.input):
        print(f"ERROR: 找不到輸入檔 {args.input}")
        sys.exit(1)

    if not args.template:
        print("ERROR: 請指定 --template 模板檔案")
        sys.exit(1)

    if not os.path.isfile(args.template):
        print(f"ERROR: 找不到模板檔 {args.template}")
        sys.exit(1)

    # Determine output path
    output_path = args.output or str(Path(args.input).with_suffix('')) + '_sia_output.docx'

    # Read markdown
    with open(args.input, 'r', encoding='utf-8') as f:
        md_text = f.read()

    # Analyse template
    print(f"🔍 分析模板: {args.template}")
    info = analyse_template(args.template)
    style_map = info['suggested']

    # Apply user overrides
    if args.style_map:
        try:
            overrides = json.loads(args.style_map)
            style_map.update(overrides)
            print(f"✏️  套用樣式覆蓋: {overrides}")
        except json.JSONDecodeError as e:
            print(f"ERROR: --style-map JSON 格式錯誤: {e}")
            sys.exit(1)

    # Parse markdown
    md_parser = mistune.create_markdown(
        renderer='ast',
        plugins=['table', 'strikethrough', 'task_lists'],
    )
    tokens = md_parser(md_text)

    # ── Chapter insertion mode ────────────────────────────────────────────────
    if args.chapter:
        print(f"📌 模式: 插入至章節 → \"{args.chapter}\"")
        doc = Document(args.template)   # Always open template as-is for chapter mode

        anchor_idx, anchor_para = find_chapter_insert_point(doc, args.chapter)
        if anchor_idx is None:
            print(f"ERROR: 找不到章節 \"{args.chapter}\"。請用 --list-chapters 查看可用章節。")
            sys.exit(1)

        print(f"   ✓ 找到章節: [{anchor_idx}] {anchor_para.text}")
        n = insert_after_chapter(doc, anchor_idx, tokens, style_map)
        print(f"   ✓ 已插入 {n} 個元素")

    # ── Full-document conversion mode ────────────────────────────────────────
    else:
        if args.mode == 'clone':
            print(f"📄 模式: clone（保留頁首頁尾）")
            doc = strategy_clone(args.template)
        else:
            print(f"📄 模式: extract（僅套用樣式）")
            doc = strategy_extract(args.template)

        convert_tokens_with_sia_styles(doc, tokens, style_map)

    # Save
    doc.save(output_path)
    print(f"\n✅ 輸出完成: {output_path}")

    # Summary
    final = Document(output_path)
    paras = [p for p in final.paragraphs if p.text.strip()]
    tables = final.tables
    print(f"   段落數: {len(paras)}, 表格數: {len(tables)}")


if __name__ == '__main__':
    main()
