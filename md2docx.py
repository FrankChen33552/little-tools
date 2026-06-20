#!/usr/bin/env python3
"""
Markdown to DOCX converter
Converts a markdown file to a Word (.docx) document.
Handles: headers, code blocks, tables, blockquotes, lists, bold, italic,
inline code, horizontal rules, paragraphs.
"""

import sys
import re
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from markdown_it import MarkdownIt
from markdown_it.token import Token


def set_cell_shading(cell, color):
    """Set cell background color."""
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:fill'), color)
    shading_elm.set(qn('w:val'), 'clear')
    cell._tc.get_or_add_tcPr().append(shading_elm)


def set_cell_border(cell, **kwargs):
    """Set cell borders."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge, val in kwargs.items():
        element = OxmlElement(f'w:{edge}')
        element.set(qn('w:val'), val.get('val', 'single'))
        element.set(qn('w:sz'), val.get('sz', '4'))
        element.set(qn('w:color'), val.get('color', '000000'))
        element.set(qn('w:space'), '0')
        tcBorders.append(element)
    tcPr.append(tcBorders)


def add_code_block(doc, code_text, language=None):
    """Add a code block to the document with monospace font and background."""
    # Add a paragraph with monospace font and light gray shading
    lines = code_text.strip().split('\n')
    for i, line in enumerate(lines):
        p = doc.add_paragraph()
        p.style = doc.styles['Normal']
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = Pt(13)

        # Set shading
        pPr = p._p.get_or_add_pPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), 'F0F0F0')
        shd.set(qn('w:val'), 'clear')
        pPr.append(shd)

        run = p.add_run(line if line else ' ')
        run.font.name = 'Consolas'
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
        # Set East Asian font
        rPr = run._r.get_or_add_rPr()
        rFonts = OxmlElement('w:rFonts')
        rFonts.set(qn('w:eastAsia'), '微软雅黑')
        rPr.insert(0, rFonts)

    # Add a small spacer after the code block
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(2)
    spacer.paragraph_format.space_after = Pt(2)


def add_inline_code(paragraph, text):
    """Add inline code formatting to a paragraph."""
    run = paragraph.add_run(text)
    run.font.name = 'Consolas'
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0xC7, 0x25, 0x4E)
    # Light background for inline code
    rPr = run._r.get_or_add_rPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), 'F5F5F5')
    shd.set(qn('w:val'), 'clear')
    rPr.append(shd)
    return run


def add_link(paragraph, text, url):
    """Add a hyperlink to a paragraph."""
    # python-docx doesn't have great hyperlink support,
    # so we'll add the link text with a distinctive color and underline
    run = paragraph.add_run(text)
    run.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
    run.font.underline = True
    return run


def add_horizontal_rule(doc):
    """Add a horizontal rule (line) to the document."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    # Add a bottom border to simulate a horizontal rule
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '999999')
    pBdr.append(bottom)
    pPr.append(pBdr)


def setup_styles(doc):
    """Set up document styles for consistent formatting."""
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)
    style.paragraph_format.space_after = Pt(6)
    style.paragraph_format.line_spacing = 1.15

    # Configure heading styles
    for level in range(1, 5):
        heading_style = doc.styles[f'Heading {level}']
        heading_style.font.name = 'Calibri'
        heading_style.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
        if level == 1:
            heading_style.font.size = Pt(22)
            heading_style.font.bold = True
        elif level == 2:
            heading_style.font.size = Pt(16)
            heading_style.font.bold = True
        elif level == 3:
            heading_style.font.size = Pt(13)
            heading_style.font.bold = True
        elif level == 4:
            heading_style.font.size = Pt(11.5)
            heading_style.font.bold = True


def process_tokens_to_docx(doc, tokens, list_depth=0, list_counter=None):
    """Process markdown-it tokens and convert to docx elements."""
    if list_counter is None:
        list_counter = []

    i = 0
    while i < len(tokens):
        token = tokens[i]
        t_type = token.type

        if t_type == 'heading_open':
            level = int(token.tag[1])  # h1 -> 1, h2 -> 2, etc.
            i += 1
            text_content = ''
            while i < len(tokens) and tokens[i].type != 'heading_close':
                if tokens[i].type == 'inline':
                    text_content += extract_text(tokens[i])
                i += 1
            i += 1  # skip heading_close

            heading = doc.add_heading(text_content.strip(), level=min(level, 4))

        elif t_type == 'paragraph_open':
            i += 1
            para = doc.add_paragraph()
            para.style = doc.styles['Normal']

            while i < len(tokens) and tokens[i].type != 'paragraph_close':
                child = tokens[i]
                if child.type == 'inline':
                    process_inline_content(para, child)
                i += 1
            i += 1  # skip paragraph_close

            # Remove empty trailing paragraph
            if not para.text.strip():
                p = para._element
                p.getparent().remove(p)

        elif t_type == 'fence':
            # Fenced code block
            language = token.info.strip() if token.info else None
            add_code_block(doc, token.content, language)
            i += 1

        elif t_type == 'blockquote_open':
            # Collect all tokens inside blockquote
            i += 1
            bq_tokens = []
            depth = 1
            while i < len(tokens) and depth > 0:
                if tokens[i].type == 'blockquote_open':
                    depth += 1
                elif tokens[i].type == 'blockquote_close':
                    depth -= 1
                    if depth == 0:
                        i += 1
                        break
                bq_tokens.append(tokens[i])
                i += 1

            # Process blockquote content
            for bt in bq_tokens:
                if bt.type == 'paragraph_open':
                    # Find matching close
                    j = bq_tokens.index(bt)
                    k = j + 1
                    while k < len(bq_tokens) and bq_tokens[k].type != 'paragraph_close':
                        k += 1

                    para = doc.add_paragraph()
                    para.style = doc.styles['Normal']
                    para.paragraph_format.left_indent = Cm(1.5)
                    # Add left border (bar) for blockquote
                    pPr = para._p.get_or_add_pPr()
                    pBdr = OxmlElement('w:pBdr')
                    left = OxmlElement('w:left')
                    left.set(qn('w:val'), 'single')
                    left.set(qn('w:sz'), '18')
                    left.set(qn('w:space'), '8')
                    left.set(qn('w:color'), 'CCCCCC')
                    pBdr.append(left)
                    pPr.append(pBdr)

                    for ct in bq_tokens[j+1:k]:
                        if ct.type == 'inline':
                            process_inline_content(para, ct)

            # Add spacing after blockquote
            if bq_tokens:
                spacer = doc.add_paragraph()
                spacer.paragraph_format.space_before = Pt(2)
                spacer.paragraph_format.space_after = Pt(2)

        elif t_type == 'bullet_list_open':
            i += 1
            list_items = []
            depth_counter = []

            while i < len(tokens) and tokens[i].type != 'bullet_list_close':
                if tokens[i].type == 'list_item_open':
                    i += 1
                    item_text = ''
                    item_inlines = []
                    while i < len(tokens) and tokens[i].type != 'list_item_close':
                        if tokens[i].type == 'inline':
                            item_inlines.append(tokens[i])
                        elif tokens[i].type in ('bullet_list_open', 'ordered_list_open'):
                            # Nested list - skip for now, handled simply
                            nest_depth = 1
                            i += 1
                            close_type = 'bullet_list_close' if tokens[i-1].type == 'bullet_list_open' else 'ordered_list_close'
                            while i < len(tokens) and nest_depth > 0:
                                if tokens[i].type == tokens[i-1].type:
                                    nest_depth += 1
                                elif tokens[i].type == close_type:
                                    nest_depth -= 1
                                i += 1
                            continue
                        i += 1
                    i += 1  # skip list_item_close

                    if item_inlines:
                        para = doc.add_paragraph(style='List Bullet')
                        # Clear default text
                        para.clear()
                        for inline_token in item_inlines:
                            process_inline_content(para, inline_token)

            i += 1  # skip bullet_list_close

        elif t_type == 'ordered_list_open':
            i += 1
            while i < len(tokens) and tokens[i].type != 'ordered_list_close':
                if tokens[i].type == 'list_item_open':
                    i += 1
                    item_inlines = []
                    while i < len(tokens) and tokens[i].type != 'list_item_close':
                        if tokens[i].type == 'inline':
                            item_inlines.append(tokens[i])
                        elif tokens[i].type in ('bullet_list_open', 'ordered_list_open'):
                            # Skip nested lists for simplicity
                            nest_depth = 1
                            i += 1
                            close_type = 'bullet_list_close' if tokens[i-1].type == 'bullet_list_open' else 'ordered_list_close'
                            while i < len(tokens) and nest_depth > 0:
                                if tokens[i].type == tokens[i-1].type:
                                    nest_depth += 1
                                elif tokens[i].type == close_type:
                                    nest_depth -= 1
                                i += 1
                            continue
                        i += 1
                    i += 1

                    if item_inlines:
                        para = doc.add_paragraph(style='List Number')
                        para.clear()
                        for inline_token in item_inlines:
                            process_inline_content(para, inline_token)

            i += 1  # skip ordered_list_close

        elif t_type == 'table_open':
            i += 1
            # Collect table data
            thead_data = []
            tbody_data = []
            current_section = None

            while i < len(tokens) and tokens[i].type != 'table_close':
                if tokens[i].type == 'thead_open':
                    current_section = 'thead'
                    i += 1
                elif tokens[i].type == 'tbody_open':
                    current_section = 'tbody'
                    i += 1
                elif tokens[i].type == 'tr_open':
                    i += 1
                    row_data = []
                    while i < len(tokens) and tokens[i].type != 'tr_close':
                        if tokens[i].type in ('th_open', 'td_open'):
                            cell_type = 'th' if tokens[i].type == 'th_open' else 'td'
                            i += 1
                            cell_text = ''
                            while i < len(tokens) and tokens[i].type not in ('th_close', 'td_close'):
                                if tokens[i].type == 'inline':
                                    cell_text += extract_text(tokens[i])
                                i += 1
                            i += 1  # skip close tag
                            row_data.append(cell_text.strip())
                        else:
                            i += 1
                    i += 1  # skip tr_close

                    if current_section == 'thead':
                        thead_data.append(row_data)
                    else:
                        tbody_data.append(row_data)
                elif tokens[i].type in ('thead_close', 'tbody_close'):
                    i += 1
                else:
                    i += 1

            # Calculate number of columns
            all_rows = thead_data + tbody_data
            if all_rows:
                num_cols = max(len(r) for r in all_rows)

                table = doc.add_table(rows=len(all_rows), cols=num_cols)
                table.style = 'Table Grid'
                table.autofit = True

                row_idx = 0
                for row_data in thead_data:
                    for col_idx, cell_text in enumerate(row_data):
                        if col_idx < num_cols:
                            cell = table.cell(row_idx, col_idx)
                            cell.text = ''
                            p = cell.paragraphs[0]
                            run = p.add_run(cell_text)
                            run.font.bold = True
                            run.font.size = Pt(9)
                            set_cell_shading(cell, '2F5496')
                            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                    row_idx += 1

                for row_data in tbody_data:
                    for col_idx, cell_text in enumerate(row_data):
                        if col_idx < num_cols:
                            cell = table.cell(row_idx, col_idx)
                            cell.text = ''
                            p = cell.paragraphs[0]
                            run = p.add_run(cell_text)
                            run.font.size = Pt(9)
                            if row_idx % 2 == 0:
                                set_cell_shading(cell, 'F2F7FB')
                    row_idx += 1

                # Add spacing after table
                spacer = doc.add_paragraph()
                spacer.paragraph_format.space_before = Pt(4)

            i += 1  # skip table_close

        elif t_type == 'hr':
            add_horizontal_rule(doc)
            i += 1

        elif t_type == 'html_block':
            # Handle HTML blocks - often used for diagrams in markdown
            content = token.content.strip()
            if content:
                # Render as preformatted text
                add_code_block(doc, content, None)
            i += 1

        else:
            i += 1


def extract_text(inline_token):
    """Recursively extract plain text from an inline token."""
    if inline_token.type == 'text':
        return inline_token.content
    elif inline_token.type == 'code_inline':
        return inline_token.content
    elif inline_token.type in ('softbreak', 'hardbreak'):
        return ' '
    text = ''
    if inline_token.children:
        for child in inline_token.children:
            text += extract_text(child)
    return text


def process_inline_content(paragraph, inline_token):
    """Process an inline token and add formatted runs to the paragraph."""
    if inline_token.type == 'text':
        paragraph.add_run(inline_token.content)

    elif inline_token.type == 'strong_open':
        # Bold - handled via children
        pass
    elif inline_token.type == 'strong_close':
        pass

    elif inline_token.type == 'em_open':
        # Italic - handled via children
        pass
    elif inline_token.type == 'em_close':
        pass

    elif inline_token.type == 'code_inline':
        add_inline_code(paragraph, inline_token.content)

    elif inline_token.type == 'link_open':
        # Links handled differently - we process all at once
        pass
    elif inline_token.type == 'link_close':
        pass

    elif inline_token.type == 'softbreak':
        paragraph.add_run(' ')
    elif inline_token.type == 'hardbreak':
        paragraph.add_run('\n')

    elif inline_token.type == 's_open':
        pass
    elif inline_token.type == 's_close':
        pass

    elif inline_token.type == 'html_inline':
        # Skip HTML tags
        pass

    # For tokens that have children, process recursively
    if hasattr(inline_token, 'children') and inline_token.children:
        # Handle special inline formatting
        if inline_token.type == 'strong':
            for child in inline_token.children:
                run = process_formatted_run(paragraph, child, bold=True)
        elif inline_token.type == 'em':
            for child in inline_token.children:
                run = process_formatted_run(paragraph, child, italic=True)
        elif inline_token.type == 's':
            for child in inline_token.children:
                run = process_formatted_run(paragraph, child, strikethrough=True)
        elif inline_token.type == 'link':
            # Extract link text and URL
            text = extract_text(inline_token)
            href = inline_token.attrs.get('href', '') if hasattr(inline_token, 'attrs') else ''
            add_link(paragraph, text, href)
        elif inline_token.type == 'image':
            # Images are difficult in docx - just add alt text
            alt = inline_token.attrs.get('alt', '[Image]') if hasattr(inline_token, 'attrs') else '[Image]'
            run = paragraph.add_run(f' [{alt}] ')
            run.font.italic = True
            run.font.color.rgb = RGBColor(0x99, 0x99, 0x99)
        else:
            # Generic inline container - process children directly
            for child in inline_token.children:
                process_inline_content(paragraph, child)


def process_formatted_run(paragraph, token, bold=False, italic=False, strikethrough=False):
    """Create a formatted run for an inline token."""
    if token.type == 'text':
        run = paragraph.add_run(token.content)
        run.font.bold = bold
        run.font.italic = italic
        if strikethrough:
            run.font.strike = True
        return run
    elif token.type == 'code_inline':
        run = add_inline_code(paragraph, token.content)
        run.font.bold = bold
        run.font.italic = italic
        return run
    elif token.type == 'strong':
        for child in token.children:
            process_formatted_run(paragraph, child, bold=True, italic=italic)
    elif token.type == 'em':
        for child in token.children:
            process_formatted_run(paragraph, child, bold=bold, italic=True)
    elif token.type == 'link':
        text = extract_text(token)
        href = token.attrs.get('href', '') if hasattr(token, 'attrs') else ''
        run = add_link(paragraph, text, href)
        run.font.bold = bold
        run.font.italic = italic
        return run
    elif token.type in ('softbreak', 'hardbreak'):
        paragraph.add_run(' ')
    elif hasattr(token, 'children') and token.children:
        for child in token.children:
            process_formatted_run(paragraph, child, bold=bold, italic=italic)
    return None


def convert_md_to_docx(input_path, output_path):
    """Convert a markdown file to a docx file."""
    # Read markdown
    with open(input_path, 'r', encoding='utf-8') as f:
        md_content = f.read()

    # Parse markdown
    md = MarkdownIt('commonmark')
    tokens = md.parse(md_content)

    # Create document
    doc = Document()

    # Set up page margins
    section = doc.sections[0]
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

    # Set up styles
    setup_styles(doc)

    # Process tokens
    process_tokens_to_docx(doc, tokens)

    # Remove trailing empty paragraphs
    while doc.paragraphs and not doc.paragraphs[-1].text.strip():
        p = doc.paragraphs[-1]._element
        p.getparent().remove(p)

    # Save
    doc.save(output_path)
    print(f'Successfully converted: {input_path} → {output_path}')


if __name__ == '__main__':
    input_file = r''
    output_file = r''

    if len(sys.argv) > 1:
        input_file = sys.argv[1]
    if len(sys.argv) > 2:
        output_file = sys.argv[2]

    convert_md_to_docx(input_file, output_file)
