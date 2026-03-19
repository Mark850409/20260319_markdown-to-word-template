#!/usr/bin/env python3
"""
md_to_word.py — Convert Markdown to Word (.docx) with template support.

Usage:
  # Mode A: Apply user-uploaded template (preserves header/footer/styles)
  python md_to_word.py input.md --template template.docx -o output.docx

  # Mode B: Extract styles from template, apply to fresh document
  python md_to_word.py input.md --template template.docx --mode extract -o output.docx

  # Mode C: Use built-in named template
  python md_to_word.py input.md --builtin api-doc -o output.docx

  # Mode D: No template (plain conversion)
  python md_to_word.py input.md -o output.docx
"""

import argparse
import os
import sys
import re
from pathlib import Path

# ── Dependencies ────────────────────────────────────────────────────────────
try:
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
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


# ── Inline rendering ─────────────────────────────────────────────────────────

def render_inline(paragraph, children, bold=False, italic=False):
    """Recursively render inline tokens into a paragraph."""
    for child in children:
        t = child.get('type')

        if t == 'text':
            run = paragraph.add_run(child['raw'])
            run.bold = bold or None
            run.italic = italic or None

        elif t == 'strong':
            render_inline(paragraph, child.get('children', []), bold=True, italic=italic)

        elif t == 'emphasis':
            render_inline(paragraph, child.get('children', []), bold=bold, italic=True)

        elif t == 'codespan':
            run = paragraph.add_run(child['raw'])
            run.font.name = 'Courier New'
            run.font.size = Pt(9)
            _apply_run_shading(run, 'F0F0F0')

        elif t == 'link':
            url = child.get('attrs', {}).get('url', '#')
            link_text = _flatten_text(child.get('children', []))
            _add_hyperlink(paragraph, url, link_text)

        elif t == 'image':
            attrs = child.get('attrs', {})
            alt = attrs.get('alt', 'image')
            src = attrs.get('url', '')
            _insert_image_or_placeholder(paragraph, src, alt)

        elif t in ('softline_break', 'linebreak'):
            paragraph.add_run('\n')

        elif t == 'raw_html':
            # Strip HTML tags, render plain text
            text = re.sub(r'<[^>]+>', '', child.get('raw', ''))
            if text.strip():
                paragraph.add_run(text)


def _flatten_text(children):
    """Extract plain text from a token children list."""
    parts = []
    for c in children:
        if c.get('type') == 'text':
            parts.append(c.get('raw', ''))
        elif 'children' in c:
            parts.append(_flatten_text(c['children']))
    return ''.join(parts)


def _apply_run_shading(run, fill_hex):
    rPr = run._r.get_or_add_rPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    rPr.append(shd)


def _add_hyperlink(paragraph, url, text):
    try:
        rel_id = paragraph.part.relate_to(
            url,
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
            is_external=True
        )
        hyperlink = OxmlElement('w:hyperlink')
        hyperlink.set(qn('r:id'), rel_id)
        r = OxmlElement('w:r')
        rPr = OxmlElement('w:rPr')
        rStyle = OxmlElement('w:rStyle')
        rStyle.set(qn('w:val'), 'Hyperlink')
        rPr.append(rStyle)
        r.append(rPr)
        t_el = OxmlElement('w:t')
        t_el.text = text
        r.append(t_el)
        hyperlink.append(r)
        paragraph._p.append(hyperlink)
    except Exception:
        # Fallback: plain underlined text
        run = paragraph.add_run(text)
        run.underline = True
        run.font.color.rgb = RGBColor(0x00, 0x70, 0xC0)


def _insert_image_or_placeholder(paragraph, src, alt):
    """Insert image if file exists, otherwise insert a placeholder."""
    if src and os.path.isfile(src):
        try:
            run = paragraph.add_run()
            run.add_picture(src, width=Inches(4))
            return
        except Exception:
            pass
    # Placeholder
    run = paragraph.add_run(f'[🖼 {alt}]')
    run.italic = True
    run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)


# ── Block rendering ──────────────────────────────────────────────────────────

def add_code_block(doc, code_text, lang=''):
    """Add a fenced code block with monospace font + gray background + border."""
    para = doc.add_paragraph()
    para.paragraph_format.left_indent = Cm(0.5)
    para.paragraph_format.right_indent = Cm(0.5)
    para.paragraph_format.space_before = Pt(4)
    para.paragraph_format.space_after = Pt(4)

    pPr = para._p.get_or_add_pPr()

    # Background shading
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'F5F5F5')
    pPr.append(shd)

    # Border
    pBdr = OxmlElement('w:pBdr')
    for side in ('top', 'left', 'bottom', 'right'):
        b = OxmlElement(f'w:{side}')
        b.set(qn('w:val'), 'single')
        b.set(qn('w:sz'), '4')
        b.set(qn('w:space'), '4')
        b.set(qn('w:color'), 'CCCCCC')
        pBdr.append(b)
    pPr.append(pBdr)

    # Language label
    if lang:
        label_run = para.add_run(f'{lang}\n')
        label_run.font.name = 'Courier New'
        label_run.font.size = Pt(8)
        label_run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    run = para.add_run(code_text.rstrip('\n'))
    run.font.name = 'Courier New'
    run.font.size = Pt(9)
    return para


def add_table_token(doc, token):
    """Convert a mistune table AST token to a docx table."""
    children = token.get('children', [])
    if not children:
        return

    # mistune table plugin uses type='table_head' / 'table_body'
    head_section = next((c for c in children if c.get('type') == 'table_head'), None)
    body_section = next((c for c in children if c.get('type') == 'table_body'), None)

    header_cells = head_section.get('children', []) if head_section else []
    body_rows = body_section.get('children', []) if body_section else []

    if not header_cells:
        return

    cols = len(header_cells)
    rows = 1 + len(body_rows)

    table = doc.add_table(rows=rows, cols=cols)
    table.style = 'Table Grid'

    # Header row
    hdr_row = table.rows[0]
    for i, cell_token in enumerate(header_cells):
        cell = hdr_row.cells[i]
        para = cell.paragraphs[0]
        render_inline(para, cell_token.get('children', []), bold=True)
        _apply_cell_shading(cell, 'D9E1F2')

    # Body rows (each is a table_row token)
    for r_idx, row_token in enumerate(body_rows):
        row = table.rows[r_idx + 1]
        cells = row_token.get('children', [])  # these are table_cell tokens
        for c_idx, cell_token in enumerate(cells[:cols]):
            cell = row.cells[c_idx]
            para = cell.paragraphs[0]
            render_inline(para, cell_token.get('children', []))
            # Alternating row shading
            if r_idx % 2 == 1:
                _apply_cell_shading(cell, 'F2F2F2')

    # Add a blank paragraph after table
    doc.add_paragraph()


def _apply_cell_shading(cell, fill_hex):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    tcPr.append(shd)


def add_thematic_break(doc):
    para = doc.add_paragraph()
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:color'), 'AAAAAA')
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_blockquote(doc, token):
    for child in token.get('children', []):
        if child.get('type') == 'paragraph':
            try:
                para = doc.add_paragraph(style='Quote')
            except Exception:
                para = doc.add_paragraph()
                para.paragraph_format.left_indent = Inches(0.5)
                run_marker = para.add_run('│ ')
                run_marker.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
            render_inline(para, child.get('children', []))


# ── Main AST traversal ───────────────────────────────────────────────────────

HEADING_STYLES = {
    1: 'Heading 1', 2: 'Heading 2', 3: 'Heading 3',
    4: 'Heading 4', 5: 'Heading 5', 6: 'Heading 6',
}

def convert_tokens_to_docx(doc, tokens, ordered=False):
    """Convert a list of AST tokens into docx content."""
    for token in tokens:
        t = token.get('type')

        if t in ('blank_line', 'newline'):
            continue

        elif t == 'heading':
            level = token['attrs']['level']
            style_name = HEADING_STYLES.get(level, 'Heading 1')
            try:
                para = doc.add_paragraph(style=style_name)
            except Exception:
                para = doc.add_paragraph()
            render_inline(para, token.get('children', []))

        elif t == 'paragraph':
            para = doc.add_paragraph()
            render_inline(para, token.get('children', []))

        elif t == 'block_code':
            attrs = token.get('attrs', {})
            lang = attrs.get('info', '') if attrs else ''
            add_code_block(doc, token.get('raw', ''), lang)

        elif t == 'table':
            add_table_token(doc, token)

        elif t == 'list':
            is_ordered = token.get('attrs', {}).get('ordered', False)
            _render_list(doc, token, is_ordered, level=1)

        elif t == 'thematic_break':
            add_thematic_break(doc)

        elif t == 'block_quote':
            add_blockquote(doc, token)

        elif t == 'html':
            # Strip HTML, render as plain text
            text = re.sub(r'<[^>]+>', '', token.get('raw', ''))
            if text.strip():
                doc.add_paragraph(text.strip())


def _render_list(doc, list_token, is_ordered, level=1):
    """Render list items, supporting nested lists up to 3 levels."""
    level_map_bullet = {1: 'List Bullet', 2: 'List Bullet 2', 3: 'List Bullet 3'}
    level_map_number = {1: 'List Number', 2: 'List Number 2', 3: 'List Number 3'}

    for item in list_token.get('children', []):
        style_name = (level_map_number if is_ordered else level_map_bullet).get(level, 'List Bullet')
        try:
            para = doc.add_paragraph(style=style_name)
        except Exception:
            para = doc.add_paragraph()
            para.paragraph_format.left_indent = Inches(0.25 * level)

        # Render item content
        for child in item.get('children', []):
            ct = child.get('type')
            if ct in ('block_text', 'paragraph'):
                render_inline(para, child.get('children', []))
            elif ct == 'list':
                # Nested list
                nested_ordered = child.get('attrs', {}).get('ordered', False)
                _render_list(doc, child, nested_ordered, level=min(level + 1, 3))
            elif ct == 'block_code':
                attrs = child.get('attrs', {})
                lang = attrs.get('info', '') if attrs else ''
                add_code_block(doc, child.get('raw', ''), lang)


# ── Template strategies ──────────────────────────────────────────────────────

def strategy_clone(template_path):
    """
    Strategy A: Open template, clear body content, keep styles + header/footer.
    Best for: preserving exact company layout, page setup, header/footer.
    """
    doc = Document(template_path)
    body = doc.element.body
    # Remove all body children except the last sectPr
    children = list(body)
    for child in children[:-1]:
        body.remove(child)
    return doc


def strategy_extract(template_path):
    """
    Strategy B: Create a fresh document, copy styles from template.
    Best for: clean slate with branded typography only.
    """
    template = Document(template_path)
    doc = Document()

    style_names_to_copy = [
        'Normal', 'Heading 1', 'Heading 2', 'Heading 3',
        'Heading 4', 'Heading 5', 'Heading 6',
        'List Bullet', 'List Bullet 2', 'List Number', 'List Number 2',
        'Quote', 'Intense Quote', 'Caption',
    ]

    for name in style_names_to_copy:
        try:
            src = template.styles[name]
            dst = doc.styles[name]
            if src.font.name:
                dst.font.name = src.font.name
            if src.font.size:
                dst.font.size = src.font.size
            if src.font.bold is not None:
                dst.font.bold = src.font.bold
            if src.font.italic is not None:
                dst.font.italic = src.font.italic
            if src.font.color and src.font.color.type:
                try:
                    dst.font.color.rgb = src.font.color.rgb
                except Exception:
                    pass
            # Copy paragraph spacing
            if src.paragraph_format.space_before:
                dst.paragraph_format.space_before = src.paragraph_format.space_before
            if src.paragraph_format.space_after:
                dst.paragraph_format.space_after = src.paragraph_format.space_after
        except Exception:
            pass

    # Copy page layout from first section
    try:
        src_sec = template.sections[0]
        dst_sec = doc.sections[0]
        dst_sec.page_width = src_sec.page_width
        dst_sec.page_height = src_sec.page_height
        dst_sec.left_margin = src_sec.left_margin
        dst_sec.right_margin = src_sec.right_margin
        dst_sec.top_margin = src_sec.top_margin
        dst_sec.bottom_margin = src_sec.bottom_margin
    except Exception:
        pass

    return doc


BUILTIN_TEMPLATES = {
    'api-doc': {
        'description': 'API 文件模板：藍色標題、程式碼高亮、表格樣式',
        'h1_color': '1F4E79', 'h2_color': '2E74B5', 'h3_color': '5B9BD5',
        'font': 'Calibri', 'base_size': 11,
    },
    'report': {
        'description': '正式報告模板：深色標題、簡潔版面',
        'h1_color': '1A1A1A', 'h2_color': '333333', 'h3_color': '555555',
        'font': 'Arial', 'base_size': 11,
    },
    'meeting-notes': {
        'description': '會議記錄模板：輕量樣式、清單友善',
        'h1_color': '375623', 'h2_color': '538135', 'h3_color': '70AD47',
        'font': 'Calibri', 'base_size': 11,
    },
    'tech-spec': {
        'description': '技術規格模板：等寬程式碼、灰色系設計',
        'h1_color': '2B2B2B', 'h2_color': '444444', 'h3_color': '666666',
        'font': 'Segoe UI', 'base_size': 10,
    },
}


def apply_builtin_template(doc, name):
    """Apply a built-in template's style settings to the document."""
    cfg = BUILTIN_TEMPLATES.get(name)
    if not cfg:
        print(f"WARNING: Unknown built-in template '{name}'. Available: {list(BUILTIN_TEMPLATES.keys())}")
        return doc

    def hex_to_rgb(h):
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

    try:
        doc.styles['Normal'].font.name = cfg['font']
        doc.styles['Normal'].font.size = Pt(cfg['base_size'])
    except Exception:
        pass

    heading_colors = {
        'Heading 1': cfg['h1_color'],
        'Heading 2': cfg['h2_color'],
        'Heading 3': cfg['h3_color'],
    }
    heading_sizes = {'Heading 1': 18, 'Heading 2': 14, 'Heading 3': 12}

    for style_name, color_hex in heading_colors.items():
        try:
            style = doc.styles[style_name]
            style.font.name = cfg['font']
            style.font.size = Pt(heading_sizes[style_name])
            style.font.color.rgb = hex_to_rgb(color_hex)
            style.font.bold = True
        except Exception:
            pass

    return doc


# ── Entry point ──────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description='Convert Markdown to Word with template support')
    parser.add_argument('input', help='Input Markdown file (.md)')
    parser.add_argument('-o', '--output', help='Output .docx file path')
    parser.add_argument('--template', help='Path to .docx template file')
    parser.add_argument('--mode', choices=['clone', 'extract'], default='clone',
                        help='Template mode: clone (keep header/footer) or extract (styles only)')
    parser.add_argument('--builtin', choices=list(BUILTIN_TEMPLATES.keys()),
                        help='Use a built-in named template')
    parser.add_argument('--list-builtins', action='store_true',
                        help='List available built-in templates')
    args = parser.parse_args()

    if args.list_builtins:
        print("Available built-in templates:")
        for k, v in BUILTIN_TEMPLATES.items():
            print(f"  {k:15s} — {v['description']}")
        return

    # Read markdown
    if not os.path.isfile(args.input):
        print(f"ERROR: Input file not found: {args.input}")
        sys.exit(1)

    with open(args.input, 'r', encoding='utf-8') as f:
        md_text = f.read()

    # Determine output path
    output_path = args.output
    if not output_path:
        stem = Path(args.input).stem
        output_path = str(Path(args.input).parent / f"{stem}_output.docx")

    # Create document
    if args.template:
        if not os.path.isfile(args.template):
            print(f"ERROR: Template file not found: {args.template}")
            sys.exit(1)
        if args.mode == 'clone':
            print(f"Mode: clone template (preserve header/footer/styles) from {args.template}")
            doc = strategy_clone(args.template)
        else:
            print(f"Mode: extract styles from {args.template}")
            doc = strategy_extract(args.template)
    elif args.builtin:
        print(f"Mode: built-in template '{args.builtin}'")
        doc = Document()
        apply_builtin_template(doc, args.builtin)
    else:
        print("Mode: plain conversion (no template)")
        doc = Document()

    # Parse markdown
    md_parser = mistune.create_markdown(renderer='ast', plugins=['table', 'strikethrough', 'task_lists'])
    tokens = md_parser(md_text)

    # Convert
    convert_tokens_to_docx(doc, tokens)

    # Save
    doc.save(output_path)
    print(f"✅ Output saved: {output_path}")


if __name__ == '__main__':
    main()
