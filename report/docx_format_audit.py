#!/usr/bin/env python3
"""
Complete DOCX Format Audit Script
===========================
Extracts EVERY formatting detail from a Word document into structured JSON.
Covers: headings, fonts, spacing, margins, headers/footers, tables, images,
page breaks, sections, TOC, numbering, and more.

Usage:
    python docx_format_audit.py <input.docx> [output.json]
    python docx_format_audit.py <input.docx> --markdown report.md

If output path is omitted, prints JSON to stdout.
"""

import json
import sys
import os
import re
from pathlib import Path
from collections import OrderedDict

try:
    from docx import Document
    from docx.shared import Emu, Cm, Pt, Inches, RGBColor
    from docx.enum.text import (
        WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK_TYPE
    )
    from docx.enum.section import WD_ORIENT
    from docx.enum.style import WD_STYLE_TYPE
    from docx.oxml.ns import qn, nsmap
    from docx.oxml import parse_xml
except ImportError:
    print("Error: python-docx required. Run: pip install python-docx")
    sys.exit(1)


# =============================================================================
# Conversion helpers
# =============================================================================

def emu_to_cm(val):
    """EMU to centimeters. 1 cm = 360000 EMU"""
    if val is None:
        return None
    return round(val / 360000, 3)

def emu_to_pt(val):
    """EMU to points. 1 pt = 12700 EMU"""
    if val is None:
        return None
    return round(val / 12700, 1)

def emu_to_inches(val):
    """EMU to inches. 1 inch = 914400 EMU"""
    if val is None:
        return None
    return round(val / 914400, 3)

def twips_to_cm(val):
    """Twips to cm. 1 cm = 567 twips"""
    if val is None:
        return None
    return round(val / 567, 2)

def twips_to_pt(val):
    """Twips to pt. 1 pt = 20 twips"""
    if val is None:
        return None
    return round(val / 20, 1)

def safe_text(val):
    """Return stripped text or None."""
    if val is None:
        return None
    t = str(val).strip()
    return t if t else None

def rgb_to_hex(rgb):
    """RGBColor to hex string."""
    if rgb is None:
        return None
    try:
        return str(rgb)
    except Exception:
        return None

def align_name(val):
    """Convert WD_ALIGN_PARAGRAPH to readable string."""
    if val is None:
        return None
    mapping = {
        WD_ALIGN_PARAGRAPH.LEFT: 'LEFT',
        WD_ALIGN_PARAGRAPH.CENTER: 'CENTER',
        WD_ALIGN_PARAGRAPH.RIGHT: 'RIGHT',
        WD_ALIGN_PARAGRAPH.JUSTIFY: 'JUSTIFY',
        WD_ALIGN_PARAGRAPH.DISTRIBUTE: 'DISTRIBUTE',
    }
    return mapping.get(val, str(val))

def line_spacing_rule_name(val):
    """Convert WD_LINE_SPACING to readable string."""
    if val is None:
        return None
    mapping = {
        WD_LINE_SPACING.SINGLE: 'SINGLE',
        WD_LINE_SPACING.ONE_POINT_FIVE: 'ONE_POINT_FIVE',
        WD_LINE_SPACING.DOUBLE: 'DOUBLE',
        WD_LINE_SPACING.AT_LEAST: 'AT_LEAST',
        WD_LINE_SPACING.EXACTLY: 'EXACTLY',
        WD_LINE_SPACING.MULTIPLE: 'MULTIPLE',
    }
    return mapping.get(val, str(val))

def orient_name(val):
    """Convert WD_ORIENT to readable string."""
    if val is None:
        return None
    mapping = {
        WD_ORIENT.PORTRAIT: 'PORTRAIT',
        WD_ORIENT.LANDSCAPE: 'LANDSCAPE',
    }
    return mapping.get(val, str(val))

def bool_attr(val):
    """Return True/False/None for tri-state XML attributes."""
    if val is None:
        return False
    if isinstance(val, bool):
        return val
    v = str(val).lower()
    if v in ('true', '1', 'on'):
        return True
    if v in ('false', '0', 'off'):
        return False
    return None


# =============================================================================
# Style extraction
# =============================================================================

def extract_font_properties(rPr):
    """Extract font properties from a run-properties XML element."""
    if rPr is None:
        return {}
    result = {}
    # Font name - western
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is not None:
        result['font_west'] = rFonts.get(qn('w:ascii'))
        result['font_east'] = rFonts.get(qn('w:eastAsia'))
        result['font_cs'] = rFonts.get(qn('w:cstheme'))
        result['font_hAnsi'] = rFonts.get(qn('w:hAnsi'))
    # Font size
    sz = rPr.find(qn('w:sz'))
    if sz is not None:
        result['font_size_pt'] = emu_to_pt(int(sz.get(qn('w:val'), 0)) * 12700)
    szCs = rPr.find(qn('w:szCs'))
    if szCs is not None:
        result['font_size_cs_pt'] = emu_to_pt(int(szCs.get(qn('w:val'), 0)) * 12700)
    # Bold
    b = rPr.find(qn('w:b'))
    if b is not None:
        result['bold'] = bool_attr(b.get(qn('w:val'))) if b.get(qn('w:val')) else True
    # Italic
    i = rPr.find(qn('w:i'))
    if i is not None:
        result['italic'] = bool_attr(i.get(qn('w:val'))) if i.get(qn('w:val')) else True
    # Underline
    u = rPr.find(qn('w:u'))
    if u is not None:
        result['underline'] = u.get(qn('w:val'), 'single')
    # Color
    color = rPr.find(qn('w:color'))
    if color is not None:
        result['color'] = color.get(qn('w:val'))
    # Highlight
    highlight = rPr.find(qn('w:highlight'))
    if highlight is not None:
        result['highlight'] = highlight.get(qn('w:val'))
    # Strikethrough
    strike = rPr.find(qn('w:strike'))
    if strike is not None:
        result['strikethrough'] = True
    # Small caps
    smallCaps = rPr.find(qn('w:smallCaps'))
    if smallCaps is not None:
        result['small_caps'] = True
    # All caps
    caps = rPr.find(qn('w:caps'))
    if caps is not None:
        result['all_caps'] = True
    # Superscript / Subscript
    vertAlign = rPr.find(qn('w:vertAlign'))
    if vertAlign is not None:
        result['vert_align'] = vertAlign.get(qn('w:val'))
    # Character spacing
    spacing = rPr.find(qn('w:spacing'))
    if spacing is not None:
        result['char_spacing_pt'] = emu_to_pt(int(spacing.get(qn('w:val'), 0)) * 12700)
    return result


def extract_paragraph_properties(pPr, ns_prefix='w'):
    """Extract paragraph properties from a pPr XML element."""
    if pPr is None:
        return {}
    result = {}
    # Indentation
    ind = pPr.find(qn(f'{ns_prefix}:ind'))
    if ind is not None:
        left = ind.get(qn(f'{ns_prefix}:left'))
        if left:
            result['indent_left_cm'] = twips_to_cm(int(left))
        right = ind.get(qn(f'{ns_prefix}:right'))
        if right:
            result['indent_right_cm'] = twips_to_cm(int(right))
        first = ind.get(qn(f'{ns_prefix}:firstLine'))
        if first:
            result['indent_first_line_cm'] = twips_to_cm(int(first))
        hanging = ind.get(qn(f'{ns_prefix}:hanging'))
        if hanging:
            result['indent_hanging_cm'] = twips_to_cm(int(hanging))
    # Spacing
    spacing = pPr.find(qn(f'{ns_prefix}:spacing'))
    if spacing is not None:
        before = spacing.get(qn(f'{ns_prefix}:before'))
        if before:
            result['space_before_pt'] = twips_to_pt(int(before))
        after = spacing.get(qn(f'{ns_prefix}:after'))
        if after:
            result['space_after_pt'] = twips_to_pt(int(after))
        line = spacing.get(qn(f'{ns_prefix}:line'))
        if line:
            result['line_spacing_val'] = int(line)
        lineRule = spacing.get(qn(f'{ns_prefix}:lineRule'))
        if lineRule:
            result['line_spacing_rule'] = lineRule
        beforeAuto = spacing.get(qn(f'{ns_prefix}:beforeAutospacing'))
        afterAuto = spacing.get(qn(f'{ns_prefix}:afterAutospacing'))
        if beforeAuto:
            result['space_before_auto'] = bool_attr(beforeAuto)
        if afterAuto:
            result['space_after_auto'] = bool_attr(afterAuto)
    # Alignment
    jc = pPr.find(qn(f'{ns_prefix}:jc'))
    if jc is not None:
        result['alignment'] = jc.get(qn(f'{ns_prefix}:val'))
    # Page break before
    pbb = pPr.find(qn(f'{ns_prefix}:pageBreakBefore'))
    if pbb is not None:
        val = pbb.get(qn(f'{ns_prefix}:val'))
        result['page_break_before'] = bool_attr(val) if val else True
    # Keep with next
    kwn = pPr.find(qn(f'{ns_prefix}:keepNext'))
    if kwn is not None:
        result['keep_with_next'] = True
    # Keep lines together
    klt = pPr.find(qn(f'{ns_prefix}:keepLines'))
    if klt is not None:
        result['keep_lines_together'] = True
    # Widow control
    widow = pPr.find(qn(f'{ns_prefix}:widowControl'))
    if widow is not None:
        val = widow.get(qn(f'{ns_prefix}:val'))
        result['widow_control'] = bool_attr(val) if val else True
    # Outline level
    ol = pPr.find(qn(f'{ns_prefix}:outlineLvl'))
    if ol is not None:
        result['outline_level'] = int(ol.get(qn(f'{ns_prefix}:val'), 0))
    # Numbering
    numPr = pPr.find(qn(f'{ns_prefix}:numPr'))
    if numPr is not None:
        ilvl = numPr.find(qn(f'{ns_prefix}:ilvl'))
        numId = numPr.find(qn(f'{ns_prefix}:numId'))
        if numId is not None:
            result['num_id'] = int(numId.get(qn(f'{ns_prefix}:val'), 0))
        if ilvl is not None:
            result['num_level'] = int(ilvl.get(qn(f'{ns_prefix}:val'), 0))
    # Tabs
    tabs = pPr.find(qn(f'{ns_prefix}:tabs'))
    if tabs is not None:
        tab_list = []
        for tab in tabs.findall(qn(f'{ns_prefix}:tab')):
            tab_list.append({
                'position_cm': twips_to_cm(int(tab.get(qn(f'{ns_prefix}:pos'), 0))),
                'type': tab.get(qn(f'{ns_prefix}:val'), 'left'),
                'leader': tab.get(qn(f'{ns_prefix}:leader'), 'none'),
            })
        if tab_list:
            result['tabs'] = tab_list
    # Shading
    shd = pPr.find(qn(f'{ns_prefix}:shd'))
    if shd is not None:
        fill = shd.get(qn(f'{ns_prefix}:fill'))
        if fill and fill != 'auto':
            result['shading_fill'] = fill
    # Borders
    pbdr = pPr.find(qn(f'{ns_prefix}:pBdr'))
    if pbdr is not None:
        borders = {}
        for side in ['top', 'left', 'bottom', 'right', 'between', 'bar']:
            side_el = pbdr.find(qn(f'{ns_prefix}:{side}'))
            if side_el is not None:
                borders[side] = {
                    'style': side_el.get(qn(f'{ns_prefix}:val')),
                    'color': side_el.get(qn(f'{ns_prefix}:color')),
                    'size_pt': emu_to_pt(int(side_el.get(qn(f'{ns_prefix}:sz'), 0)) * 6350),
                    'space_pt': emu_to_pt(int(side_el.get(qn(f'{ns_prefix}:space'), 0)) * 6350),
                }
        if borders:
            result['borders'] = borders
    # Section break inside paragraph (w:sectPr inside w:pPr)
    sectPr = pPr.find(qn(f'{ns_prefix}:sectPr'))
    if sectPr is not None:
        result['has_section_break'] = True
        result['section_properties'] = extract_section_properties(sectPr)
    return result


# =============================================================================
# Style definitions
# =============================================================================

def extract_all_styles(doc):
    """Extract all style definitions from the document."""
    styles = {}
    for style in doc.styles:
        s = {}
        s['name'] = style.name
        s['style_id'] = style.style_id
        s['type'] = str(style.type) if style.type else None
        s['builtin'] = style.builtin
        s['hidden'] = style.hidden
        s['priority'] = style.priority
        try:
            if style.base_style:
                s['base_on'] = style.base_style.name
        except Exception:
            pass
        try:
            if style.next_paragraph_style:
                s['next_style'] = style.next_paragraph_style.name
        except Exception:
            pass

        # Font properties from style definition
        try:
            if style.font:
                f = {}
                try:
                    f['name'] = style.font.name
                except Exception:
                    pass
                try:
                    f['size_pt'] = emu_to_pt(style.font.size) if style.font.size else None
                except Exception:
                    pass
                try:
                    f['bold'] = style.font.bold
                except Exception:
                    pass
                try:
                    f['italic'] = style.font.italic
                except Exception:
                    pass
                try:
                    f['underline'] = style.font.underline
                except Exception:
                    pass
                try:
                    if style.font.color and style.font.color.rgb:
                        f['color'] = rgb_to_hex(style.font.color.rgb)
                except Exception:
                    pass
                s['font'] = {k: v for k, v in f.items() if v is not None}
        except Exception:
            pass

        # Paragraph format from style definition
        try:
            pf = style.paragraph_format
            pf_dict = {}
            if pf.alignment is not None:
                pf_dict['alignment'] = align_name(pf.alignment)
            if pf.line_spacing is not None:
                pf_dict['line_spacing'] = pf.line_spacing
            if pf.line_spacing_rule is not None:
                pf_dict['line_spacing_rule'] = line_spacing_rule_name(pf.line_spacing_rule)
            if pf.space_before is not None:
                pf_dict['space_before_pt'] = emu_to_pt(pf.space_before)
            if pf.space_after is not None:
                pf_dict['space_after_pt'] = emu_to_pt(pf.space_after)
            if pf.first_line_indent is not None:
                pf_dict['first_line_indent_cm'] = emu_to_cm(pf.first_line_indent)
            if pf.left_indent is not None:
                pf_dict['left_indent_cm'] = emu_to_cm(pf.left_indent)
            if pf.right_indent is not None:
                pf_dict['right_indent_cm'] = emu_to_cm(pf.right_indent)
            if pf_dict:
                s['paragraph_format'] = pf_dict
        except Exception:
            pass

        # Deep XML extraction for style
        xml_props = _extract_style_xml_props(style)
        if xml_props:
            s['xml_properties'] = xml_props

        styles[style.name] = s
    return styles


def _extract_style_xml_props(style):
    """Extract low-level XML properties from style definition."""
    result = {}
    elem = style._element
    pPr = elem.find(qn('w:pPr'))
    rPr = elem.find(qn('w:rPr'))
    if pPr is not None:
        pp = extract_paragraph_properties(pPr)
        if pp:
            result['paragraph_properties'] = pp
    if rPr is not None:
        rp = extract_font_properties(rPr)
        if rp:
            result['run_properties'] = rp
    return result


# =============================================================================
# Section properties
# =============================================================================

def extract_section_properties(sectPr):
    """Extract section properties from a w:sectPr element."""
    result = {}
    # Page dimensions
    pgSz = sectPr.find(qn('w:pgSz'))
    if pgSz is not None:
        w = pgSz.get(qn('w:w'))
        h = pgSz.get(qn('w:h'))
        orient = pgSz.get(qn('w:orient'))
        if w:
            result['page_width_cm'] = twips_to_cm(int(w))
        if h:
            result['page_height_cm'] = twips_to_cm(int(h))
        if orient:
            result['orientation'] = orient

    # Margins
    pgMar = sectPr.find(qn('w:pgMar'))
    if pgMar is not None:
        result['margins_cm'] = {}
        for attr, label in [
            ('top', 'top'), ('bottom', 'bottom'),
            ('left', 'left'), ('right', 'right'),
            ('header', 'header'), ('footer', 'footer'),
            ('gutter', 'gutter'),
        ]:
            val = pgMar.get(qn(f'w:{attr}'))
            if val:
                result['margins_cm'][label] = twips_to_cm(int(val))

    # Columns
    cols = sectPr.find(qn('w:cols'))
    if cols is not None:
        num = cols.get(qn('w:num'))
        space = cols.get(qn('w:space'))
        sep = cols.get(qn('w:sep'))
        equalWidth = cols.get(qn('w:equalWidth'))
        col_info = {}
        if num:
            col_info['num'] = int(num)
        if space:
            col_info['space_cm'] = twips_to_cm(int(space))
        if sep:
            col_info['separator_line'] = bool_attr(sep)
        if equalWidth is not None:
            col_info['equal_width'] = bool_attr(equalWidth)
        if col_info:
            result['columns'] = col_info

    # Line numbering
    lnNumType = sectPr.find(qn('w:lnNumType'))
    if lnNumType is not None:
        result['line_numbering'] = {
            'count_by': int(lnNumType.get(qn('w:countBy'), 1)),
            'start': int(lnNumType.get(qn('w:start'), 1)),
            'distance_cm': twips_to_cm(int(lnNumType.get(qn('w:distance'), 0))),
        }

    # Page borders
    pgBorders = sectPr.find(qn('w:pgBorders'))
    if pgBorders is not None:
        borders = {}
        for side in ['top', 'left', 'bottom', 'right']:
            side_el = pgBorders.find(qn(f'w:{side}'))
            if side_el is not None:
                borders[side] = {
                    'style': side_el.get(qn('w:val')),
                    'color': side_el.get(qn('w:color')),
                    'size_pt': emu_to_pt(int(side_el.get(qn('w:sz'), 0)) * 6350),
                }
        if borders:
            result['page_borders'] = borders

    # Different first page
    titlePg = sectPr.find(qn('w:titlePg'))
    if titlePg is not None:
        result['different_first_page'] = True

    # Different odd/even
    evenAndOddHeaders = sectPr.find(qn('w:evenAndOddHeaders'))
    if evenAndOddHeaders is not None:
        result['different_odd_even'] = True

    # Page number type
    pgNumType = sectPr.find(qn('w:pgNumType'))
    if pgNumType is not None:
        fmt = pgNumType.get(qn('w:fmt'))
        start = pgNumType.get(qn('w:start'))
        if fmt or start:
            result['page_numbering'] = {}
            if fmt:
                result['page_numbering']['format'] = fmt
            if start is not None:
                result['page_numbering']['start'] = int(start)

    return result


# =============================================================================
# Header / Footer extraction
# =============================================================================

def extract_header_footer(section, index):
    """Extract all headers and footers for a section."""
    result = {}

    # Check for different first page / odd-even
    sectPr = section._sectPr
    titlePg = sectPr.find(qn('w:titlePg'))
    evenOdd = sectPr.find(qn('w:evenAndOddHeaders'))

    types = ['default']
    if titlePg is not None:
        types.append('first')
    if evenOdd is not None:
        types.extend(['even', 'odd'])

    for hf_type in types:
        try:
            header = section.header
            if header and not header.is_linked_to_previous:
                key = f'header_{hf_type}' if hf_type != 'default' else 'header'
                content = extract_part_content(header)
                if content:
                    result[key] = content
        except Exception:
            pass

        try:
            footer = section.footer
            if footer and not footer.is_linked_to_previous:
                key = f'footer_{hf_type}' if hf_type != 'default' else 'footer'
                content = extract_part_content(footer)
                if content:
                    result[key] = content
        except Exception:
            pass

    # Check linkage
    try:
        if section.header:
            result['header_linked_to_previous'] = section.header.is_linked_to_previous
    except Exception:
        pass
    try:
        if section.footer:
            result['footer_linked_to_previous'] = section.footer.is_linked_to_previous
    except Exception:
        pass

    return result


def extract_part_content(part):
    """Extract paragraphs and tables from a header/footer part."""
    content = []
    body = part._element
    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'p':
            para_info = extract_paragraph_full(child)
            if para_info:
                content.append({'type': 'paragraph', **para_info})
        elif tag == 'tbl':
            tbl_info = extract_table_full(child)
            if tbl_info:
                content.append({'type': 'table', **tbl_info})
    return content


# =============================================================================
# Paragraph extraction
# =============================================================================

def extract_paragraph_full(p_elem):
    """Extract complete paragraph info from XML element."""
    result = OrderedDict()

    # Style
    pPr = p_elem.find(qn('w:pPr'))
    pStyle = pPr.find(qn('w:pStyle')) if pPr is not None else None
    if pStyle is not None:
        result['style'] = pStyle.get(qn('w:val'))

    # Paragraph properties
    pp = extract_paragraph_properties(pPr)
    if pp:
        result['properties'] = pp

    # Paragraph text
    text_parts = []
    for child in p_elem:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag

        if tag == 'r':
            # Run
            run_info = extract_run_full(child)
            text_parts.append(run_info)
        elif tag == 'hyperlink':
            # Hyperlink
            hl_info = {
                'type': 'hyperlink',
                'id': child.get(qn('r:id')),
            }
            hl_runs = []
            for hl_child in child:
                hl_tag = hl_child.tag.split('}')[-1] if '}' in hl_child.tag else hl_child.tag
                if hl_tag == 'r':
                    hl_runs.append(extract_run_full(hl_child))
            hl_info['runs'] = hl_runs
            text_parts.append(hl_info)
        elif tag == 'fldSimple':
            # Simple field (e.g., page number, date)
            fld_info = {
                'type': 'field_simple',
                'instruction': child.get(qn('w:instr')),
            }
            fld_runs = []
            for fld_child in child:
                fld_tag = fld_child.tag.split('}')[-1] if '}' in fld_child.tag else fld_child.tag
                if fld_tag == 'r':
                    fld_runs.append(extract_run_full(fld_child))
            fld_info['runs'] = fld_runs
            text_parts.append(fld_info)
        elif tag == 'r':
            text_parts.append(extract_run_full(child))

    # Combine text
    full_text = ''
    for part in text_parts:
        if 'text' in part:
            full_text += part['text']
        elif 'runs' in part:
            for r in part['runs']:
                full_text += r.get('text', '')

    result['text'] = safe_text(full_text) or ''

    # Check for explicit page/column breaks in runs
    has_page_break = False
    has_column_break = False
    for child in p_elem:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'r':
            for br in child.findall(qn('w:br')):
                br_type = br.get(qn('w:type'))
                if br_type == 'page':
                    has_page_break = True
                elif br_type == 'column':
                    has_column_break = True
    if has_page_break:
        result['explicit_page_break'] = True
    if has_column_break:
        result['explicit_column_break'] = True

    # Check for images
    images = []
    for child in p_elem:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'r':
            for drawing in child.findall('.//' + qn('w:drawing')):
                img_info = extract_image_from_drawing(drawing)
                if img_info:
                    images.append(img_info)
            for pict in child.findall('.//' + qn('w:pict')):
                img_info = extract_image_from_pict(pict)
                if img_info:
                    images.append(img_info)
    if images:
        result['images'] = images

    # Field codes (complex fields like TOC, page refs)
    fields = []
    _extract_complex_fields(p_elem, fields)
    if fields:
        result['fields'] = fields

    # Runs detail
    if text_parts:
        result['runs'] = text_parts

    # Annotation: empty paragraph (potential blank line)
    if not result.get('text') and not images and not fields:
        result['is_empty'] = True

    # Annotation: standalone page indicator
    pp = result.get('properties', {})
    if pp.get('page_break_before') or pp.get('has_section_break'):
        result['starts_new_page'] = True

    return result


def extract_run_full(r_elem):
    """Extract complete run info."""
    result = OrderedDict()
    rPr = r_elem.find(qn('w:rPr'))
    if rPr is not None:
        result['formatting'] = extract_font_properties(rPr)

    # Text
    texts = []
    for child in r_elem:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 't':
            space = child.get('{http://www.w3.org/XML/1998/namespace}space')
            t = child.text or ''
            if space == 'preserve' and t == ' ':
                t = ' '
            texts.append(t)
        elif tag == 'tab':
            texts.append('\t')
        elif tag == 'br':
            br_type = child.get(qn('w:type'))
            if br_type:
                texts.append(f'[{br_type}_break]')
            else:
                texts.append('\n')
        elif tag == 'drawing':
            result['has_image'] = True
        elif tag == 'object':
            result['has_embedded_object'] = True
        elif tag == 'sym':
            char_val = child.get(qn('w:char'))
            if char_val:
                texts.append(chr(int(char_val, 16)))
            else:
                texts.append('[symbol]')
        elif tag == 'footnoteReference':
            fid = child.get(qn('w:id'))
            result['footnote_ref'] = int(fid) if fid else None
        elif tag == 'endnoteReference':
            eid = child.get(qn('w:id'))
            result['endnote_ref'] = int(eid) if eid else None

    result['text'] = ''.join(texts)
    return result


def extract_image_from_drawing(drawing):
    """Extract image info from a w:drawing element."""
    result = {}
    # Get extent (size)
    for ext in drawing.findall('.//' + qn('wp:extent')):
        cx = ext.get('cx')
        cy = ext.get('cy')
        if cx:
            result['width_cm'] = emu_to_cm(int(cx))
        if cy:
            result['height_cm'] = emu_to_cm(int(cy))

    # Get image relationship ID
    for blip in drawing.findall('.//' + qn('a:blip')):
        embed = blip.get(qn('r:embed'))
        if embed:
            result['rId'] = embed

    # Get name/description
    for cNvPr in drawing.findall('.//' + qn('wp:cNvPr')):
        name = cNvPr.get('name')
        desc = cNvPr.get('descr')
        if name:
            result['name'] = name
        if desc:
            result['description'] = desc

    # Position info
    for posOffset in drawing.findall('.//' + qn('wp:posOffset')):
        val = posOffset.text
        if val and posOffset.getparent().tag == qn('wp:positionH'):
            result['position_h_cm'] = emu_to_cm(int(val))
        if val and posOffset.getparent().tag == qn('wp:positionV'):
            result['position_v_cm'] = emu_to_cm(int(val))

    # Wrap type
    for wrap in drawing.findall('.//' + qn('wp:wrapNone')):
        result['wrap'] = 'none'
    for wrap in drawing.findall('.//' + qn('wp:wrapSquare')):
        result['wrap'] = 'square'
    for wrap in drawing.findall('.//' + qn('wp:wrapTight')):
        result['wrap'] = 'tight'
    for wrap in drawing.findall('.//' + qn('wp:wrapThrough')):
        result['wrap'] = 'through'
    for wrap in drawing.findall('.//' + qn('wp:wrapTopAndBottom')):
        result['wrap'] = 'top_and_bottom'
    for wrap in drawing.findall('.//' + qn('wp:wrapBehind')):
        result['wrap'] = 'behind_text'
    for wrap in drawing.findall('.//' + qn('wp:wrapInFront')):
        result['wrap'] = 'in_front_of_text'

    # Chart detection
    for chart in drawing.findall('.//' + qn('c:chart')):
        result['is_chart'] = True
        rId = chart.get(qn('r:id'))
        if rId:
            result['chart_rId'] = rId
        break

    if not result:
        return None
    return result


def extract_image_from_pict(pict):
    """Extract image info from a VML w:pict element."""
    result = {'type': 'vml_image'}
    for imagedata in pict.findall('.//' + qn('v:imagedata')):
        rId = imagedata.get(qn('r:id'))
        if rId:
            result['rId'] = rId
    # Style contains width/height
    style = pict.get('style')
    if style:
        result['style_str'] = style
    return result if result else None


def _extract_complex_fields(elem, fields):
    """Recursively extract complex field codes (w:fldChar + w:instrText)."""
    # Find field instructions
    for child in elem:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'r':
            instrText = child.find(qn('w:instrText'))
            if instrText is not None:
                text = instrText.text or ''
                space = instrText.get('{http://www.w3.org/XML/1998/namespace}space')
                if space:
                    text = ' ' + text
                fields.append({
                    'type': 'field_instruction',
                    'text': text.strip(),
                })
            fldChar = child.find(qn('w:fldChar'))
            if fldChar is not None:
                fld_type = fldChar.get(qn('w:fldCharType'))
                fields.append({
                    'type': 'field_marker',
                    'marker': fld_type,
                })


# =============================================================================
# Table extraction
# =============================================================================

def extract_table_full(tbl_elem):
    """Extract complete table info."""
    result = OrderedDict()

    # Table properties
    tblPr = tbl_elem.find(qn('w:tblPr'))
    if tblPr is not None:
        props = {}

        # Style
        tblStyle = tblPr.find(qn('w:tblStyle'))
        if tblStyle is not None:
            props['style'] = tblStyle.get(qn('w:val'))

        # Width
        tblW = tblPr.find(qn('w:tblW'))
        if tblW is not None:
            props['width'] = {
                'value': twips_to_cm(int(tblW.get(qn('w:w'), 0))),
                'type': tblW.get(qn('w:type')),
            }

        # Alignment
        jc = tblPr.find(qn('w:jc'))
        if jc is not None:
            props['alignment'] = jc.get(qn('w:val'))

        # Borders
        tblBorders = tblPr.find(qn('w:tblBorders'))
        if tblBorders is not None:
            borders = {}
            for side in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
                side_el = tblBorders.find(qn(f'w:{side}'))
                if side_el is not None:
                    borders[side] = {
                        'style': side_el.get(qn('w:val')),
                        'color': side_el.get(qn('w:color')),
                        'size_pt': emu_to_pt(int(side_el.get(qn('w:sz'), 0)) * 6350),
                    }
            if borders:
                props['borders'] = borders

        # Cell margins
        tblCellMar = tblPr.find(qn('w:tblCellMar'))
        if tblCellMar is not None:
            margins = {}
            for side in ['top', 'left', 'bottom', 'right']:
                side_el = tblCellMar.find(qn(f'w:{side}'))
                if side_el is not None:
                    margins[side] = {
                        'value_cm': twips_to_cm(int(side_el.get(qn('w:w'), 0))),
                        'type': side_el.get(qn('w:type')),
                    }
            if margins:
                props['cell_margins'] = margins

        # Look (conditional formatting)
        tblLook = tblPr.find(qn('w:tblLook'))
        if tblLook is not None:
            props['look'] = tblLook.attrib

        if props:
            result['properties'] = props

    # Grid (column definitions)
    tblGrid = tbl_elem.find(qn('w:tblGrid'))
    if tblGrid is not None:
        cols = []
        for gridCol in tblGrid.findall(qn('w:gridCol')):
            w = gridCol.get(qn('w:w'))
            cols.append(twips_to_cm(int(w)) if w else None)
        if cols:
            result['column_widths_cm'] = cols

    # Rows
    rows = []
    for tr in tbl_elem.findall(qn('w:tr')):
        row = extract_row_full(tr)
        rows.append(row)
    result['rows'] = rows
    result['row_count'] = len(rows)
    result['col_count'] = len(rows[0]['cells']) if rows else 0

    # Detect merged cells
    merged_info = _detect_merged_cells(tbl_elem)
    if merged_info:
        result['merged_cells'] = merged_info

    return result


def extract_row_full(tr_elem):
    """Extract a table row."""
    result = OrderedDict()

    # Row properties
    trPr = tr_elem.find(qn('w:trPr'))
    if trPr is not None:
        props = {}
        trHeight = trPr.find(qn('w:trHeight'))
        if trHeight is not None:
            val = trHeight.get(qn('w:val'))
            rule = trHeight.get(qn('w:hRule'))
            if val:
                props['height_cm'] = twips_to_cm(int(val))
            if rule:
                props['height_rule'] = rule
        # Header row
        tblHeader = trPr.find(qn('w:tblHeader'))
        if tblHeader is not None:
            props['is_header'] = True
        if props:
            result['properties'] = props

    # Cells
    cells = []
    for tc in tr_elem.findall(qn('w:tc')):
        cell = extract_cell_full(tc)
        cells.append(cell)
    result['cells'] = cells

    return result


def extract_cell_full(tc_elem):
    """Extract a table cell."""
    result = OrderedDict()
    tcPr = tc_elem.find(qn('w:tcPr'))
    if tcPr is not None:
        props = {}
        # Width
        tcW = tcPr.find(qn('w:tcW'))
        if tcW is not None:
            props['width_cm'] = twips_to_cm(int(tcW.get(qn('w:w'), 0)))
            props['width_type'] = tcW.get(qn('w:type'))
        # Grid span (merged horizontally)
        gridSpan = tcPr.find(qn('w:gridSpan'))
        if gridSpan is not None:
            val = int(gridSpan.get(qn('w:val'), 1))
            if val > 1:
                props['grid_span'] = val
        # Vertical merge
        vMerge = tcPr.find(qn('w:vMerge'))
        if vMerge is not None:
            vm_val = vMerge.get(qn('w:val'))
            if vm_val == 'restart':
                props['v_merge'] = 'start'
            else:
                props['v_merge'] = 'continue'
        # Vertical alignment
        vAlign = tcPr.find(qn('w:vAlign'))
        if vAlign is not None:
            props['v_align'] = vAlign.get(qn('w:val'))
        # Shading
        shd = tcPr.find(qn('w:shd'))
        if shd is not None:
            fill = shd.get(qn('w:fill'))
            if fill and fill != 'auto':
                props['shading_fill'] = fill
        # Borders
        tcBorders = tcPr.find(qn('w:tcBorders'))
        if tcBorders is not None:
            borders = {}
            for side in ['top', 'left', 'bottom', 'right']:
                side_el = tcBorders.find(qn(f'w:{side}'))
                if side_el is not None:
                    borders[side] = {
                        'style': side_el.get(qn('w:val')),
                        'color': side_el.get(qn('w:color')),
                        'size_pt': emu_to_pt(int(side_el.get(qn('w:sz'), 0)) * 6350),
                    }
            if borders:
                props['borders'] = borders
        if props:
            result['properties'] = props

    # Content: paragraphs
    paragraphs = []
    for child in tc_elem:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag == 'p':
            para_info = extract_paragraph_full(child)
            paragraphs.append(para_info)
        elif tag == 'tbl':
            # Nested table
            nested = extract_table_full(child)
            paragraphs.append({'type': 'nested_table', 'table': nested})
    result['content'] = paragraphs

    return result


def _detect_merged_cells(tbl_elem):
    """Detect all merged cells in a table."""
    merges = []
    rows = tbl_elem.findall(qn('w:tr'))
    for r_idx, tr in enumerate(rows):
        cells = tr.findall(qn('w:tc'))
        for c_idx, tc in enumerate(cells):
            tcPr = tc.find(qn('w:tcPr'))
            if tcPr is None:
                continue
            gridSpan = tcPr.find(qn('w:gridSpan'))
            vMerge = tcPr.find(qn('w:vMerge'))
            if gridSpan is not None:
                span = int(gridSpan.get(qn('w:val'), 1))
                if span > 1:
                    merges.append({
                        'type': 'horizontal',
                        'row': r_idx,
                        'col': c_idx,
                        'span': span,
                    })
            if vMerge is not None:
                vm_val = vMerge.get(qn('w:val'))
                merges.append({
                    'type': 'vertical',
                    'row': r_idx,
                    'col': c_idx,
                    'action': 'start' if vm_val == 'restart' else 'continue',
                })
    return merges if merges else None


# =============================================================================
# Numbering definitions
# =============================================================================

def extract_numbering(doc):
    """Extract all numbering definitions."""
    try:
        numbering_part = doc.part.numbering_part
        if numbering_part is None:
            return None
    except (KeyError, NotImplementedError, AttributeError):
        return None

    result = {}
    root = numbering_part._element

    # Abstract numbering definitions
    for absNum in root.findall(qn('w:abstractNum')):
        abs_id = absNum.get(qn('w:abstractNumId'))
        levels = {}
        for lvl in absNum.findall(qn('w:lvl')):
            ilvl = int(lvl.get(qn('w:ilvl'), 0))
            lvl_info = {}

            # Number format
            numFmt = lvl.find(qn('w:numFmt'))
            if numFmt is not None:
                lvl_info['format'] = numFmt.get(qn('w:val'))

            # Level text
            lvlText = lvl.find(qn('w:lvlText'))
            if lvlText is not None:
                lvl_info['text_template'] = lvlText.get(qn('w:val'))

            # Start
            start = lvl.find(qn('w:start'))
            if start is not None:
                lvl_info['start'] = int(start.get(qn('w:val'), 1))

            # Justification
            lvlJc = lvl.find(qn('w:lvlJc'))
            if lvlJc is not None:
                lvl_info['alignment'] = lvlJc.get(qn('w:val'))

            # Paragraph and run properties
            pPr = lvl.find(qn('w:pPr'))
            if pPr is not None:
                lvl_info['paragraph_properties'] = extract_paragraph_properties(pPr)
            rPr = lvl.find(qn('w:rPr'))
            if rPr is not None:
                lvl_info['run_properties'] = extract_font_properties(rPr)

            levels[ilvl] = lvl_info

        name_el = absNum.find(qn('w:name'))
        name = name_el.get(qn('w:val')) if name_el is not None else f'abstract_{abs_id}'
        result[f'abstract_{abs_id} ({name})'] = {
            'abstract_num_id': int(abs_id),
            'name': name,
            'levels': levels,
        }

    # Numbering instances
    for num in root.findall(qn('w:num')):
        num_id = num.get(qn('w:numId'))
        absRef = num.find(qn('w:abstractNumId'))
        if absRef is not None:
            ref_id = absRef.get(qn('w:val'))
            result[f'num_{num_id}'] = {
                'num_id': int(num_id),
                'references_abstract': int(ref_id),
            }

    return result


# =============================================================================
# Document properties
# =============================================================================

def extract_core_properties(doc):
    """Extract core document properties."""
    cp = doc.core_properties
    return {
        'author': cp.author,
        'created': str(cp.created) if cp.created else None,
        'last_modified_by': cp.last_modified_by,
        'modified': str(cp.modified) if cp.modified else None,
        'title': cp.title,
        'subject': cp.subject,
        'keywords': cp.keywords,
        'category': cp.category,
        'revision': cp.revision,
        'version': cp.version,
        'last_printed': str(cp.last_printed) if cp.last_printed else None,
    }


# =============================================================================
# Footnotes / Endnotes
# =============================================================================

def extract_footnotes(doc):
    """Extract footnote content."""
    try:
        footnotes_part = doc.part.footnotes_part
        if footnotes_part is None:
            return None
        root = footnotes_part._element
        notes = {}
        for fn in root.findall(qn('w:footnote')):
            fn_id = fn.get(qn('w:id'))
            paras = []
            for p in fn.findall(qn('w:p')):
                paras.append(extract_paragraph_full(p))
            notes[int(fn_id)] = paras
        return notes
    except Exception:
        return None


def extract_endnotes(doc):
    """Extract endnote content."""
    try:
        endnotes_part = doc.part.endnotes_part
        if endnotes_part is None:
            return None
        root = endnotes_part._element
        notes = {}
        for en in root.findall(qn('w:endnote')):
            en_id = en.get(qn('w:id'))
            paras = []
            for p in en.findall(qn('w:p')):
                paras.append(extract_paragraph_full(p))
            notes[int(en_id)] = paras
        return notes
    except Exception:
        return None


# =============================================================================
# Document themes / fonts
# =============================================================================

def extract_theme_fonts(doc):
    """Extract theme fonts (major/minor) from the theme part."""
    try:
        theme_part = doc.part.theme_part
        if theme_part is None:
            return None
        root = theme_part._element
        result = {}
        # Major font (headings)
        for major in root.findall('.//' + qn('a:majorFont')):
            fonts = {}
            for child in major:
                tag = child.tag.split('}')[-1]
                if child.get('script') or child.get('typeface'):
                    fonts[tag] = child.get('typeface') or child.get('script')
            if fonts:
                result['major_font'] = fonts
        # Minor font (body)
        for minor in root.findall('.//' + qn('a:minorFont')):
            fonts = {}
            for child in minor:
                tag = child.tag.split('}')[-1]
                if child.get('script') or child.get('typeface'):
                    fonts[tag] = child.get('typeface') or child.get('script')
            if fonts:
                result['minor_font'] = fonts
        return result if result else None
    except Exception:
        return None


# =============================================================================
# Main audit
# =============================================================================

def audit_docx(filepath):
    """Perform complete format audit of a docx file."""
    doc = Document(filepath)

    result = OrderedDict()

    # 1. File info
    abs_path = os.path.abspath(filepath)
    result['file_info'] = {
        'path': abs_path,
        'filename': os.path.basename(filepath),
        'size_bytes': os.path.getsize(filepath),
    }

    # 2. Core properties
    result['core_properties'] = extract_core_properties(doc)

    # 3. Theme fonts
    theme = extract_theme_fonts(doc)
    if theme:
        result['theme_fonts'] = theme

    # 4. All style definitions
    result['styles'] = extract_all_styles(doc)

    # 5. Numbering definitions
    numbering = extract_numbering(doc)
    if numbering:
        result['numbering'] = numbering

    # 6. Section analysis
    sections = []
    for i, section in enumerate(doc.sections):
        sec = OrderedDict()
        sec['index'] = i
        sec['properties'] = extract_section_properties(section._sectPr)

        # Headers and footers
        hf = extract_header_footer(section, i)
        if hf:
            sec['headers_footers'] = hf

        sections.append(sec)
    result['sections'] = sections

    # 7. Content sequence (paragraphs + tables in document order)
    content_seq = []
    body = doc.element.body
    para_count = 0
    table_count = 0
    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag

        if tag == 'p':
            para_info = extract_paragraph_full(child)
            para_info['index'] = para_count
            para_count += 1
            content_seq.append({'type': 'paragraph', **para_info})
        elif tag == 'tbl':
            tbl_info = extract_table_full(child)
            tbl_info['index'] = table_count
            table_count += 1
            content_seq.append({'type': 'table', 'table': tbl_info})
        elif tag == 'sdt':
            # Structured Document Tag (often contains TOC)
            sdt_info = extract_sdt(child)
            if sdt_info:
                content_seq.append({'type': 'sdt', 'sdt': sdt_info})
        elif tag == 'sectPr':
            # Last section properties (already covered in sections above)
            pass
        # else: other elements like w:bookmarkStart, w:bookmarkEnd, w:commentRangeStart etc.

    result['content'] = content_seq

    # 8. Summary statistics
    toc_entries = []
    for item in content_seq:
        if item['type'] == 'sdt':
            if item.get('sdt', {}).get('is_toc'):
                toc_entries.append(item)
        elif item['type'] == 'paragraph':
            for field in item.get('fields', []):
                if field.get('type') == 'field_instruction' and 'TOC' in field.get('text', ''):
                    toc_entries.append(item)

    headings = []
    empty_paras = []
    page_break_before = []
    explicit_page_breaks = []
    section_change_items = []
    images_all = []
    tables_all = []

    for item in content_seq:
        if item['type'] == 'paragraph':
            style = item.get('style', '')
            props = item.get('properties', {})
            if style and (style.startswith('Heading') or style.startswith('heading')):
                headings.append({
                    'level': props.get('outline_level', 0),
                    'text': item.get('text', ''),
                    'style': style,
                    'content_index': item['index'],
                })
            if item.get('is_empty'):
                empty_paras.append(item['index'])
            if item.get('starts_new_page'):
                page_break_before.append(item['index'])
            if item.get('explicit_page_break'):
                explicit_page_breaks.append(item['index'])
            if props.get('has_section_break'):
                section_change_items.append(item['index'])
            if item.get('images'):
                images_all.append({
                    'content_index': item['index'],
                    'images': item['images'],
                })
        elif item['type'] == 'table':
            tables_all.append({
                'content_index': item['table']['index'],
                'rows': item['table'].get('row_count', 0),
                'cols': item['table'].get('col_count', 0),
            })

    result['summary'] = {
        'total_paragraphs': para_count,
        'total_tables': table_count,
        'total_sections': len(sections),
        'heading_count': len(headings),
        'empty_paragraph_count': len(empty_paras),
        'image_count': len(images_all),
        'heading_structure': headings,
    }

    # 9. Format flags (interpreted format rules)
    flags = {
        'empty_paragraph_positions': empty_paras,
        'page_break_before_positions': page_break_before,
        'explicit_page_break_positions': explicit_page_breaks,
        'section_change_positions': section_change_items,
        'images': images_all,
        'tables_summary': tables_all,
        'toc_entries': toc_entries,
    }
    result['format_flags'] = flags

    # 10. Footnotes / Endnotes
    footnotes = extract_footnotes(doc)
    if footnotes:
        result['footnotes'] = footnotes

    endnotes = extract_endnotes(doc)
    if endnotes:
        result['endnotes'] = endnotes

    # 11. Settings (zoom, view, etc.)
    settings = extract_settings(doc)
    if settings:
        result['settings'] = settings

    return result


def extract_sdt(sdt_elem):
    """Extract Structured Document Tag info (often used for TOC)."""
    result = OrderedDict()
    sdtPr = sdt_elem.find(qn('w:sdtPr'))
    if sdtPr is not None:
        # Check for TOC marker
        for tag_elem in sdtPr.findall(qn('w:tag')):
            tag_val = tag_elem.get(qn('w:val'))
            result['tag'] = tag_val
        # Doc part object (TOC)
        docPartObj = sdtPr.find(qn('w:docPartObj'))
        if docPartObj is not None:
            result['is_toc'] = True
            docPartGallery = docPartObj.find(qn('w:docPartGallery'))
            if docPartGallery is not None:
                result['gallery'] = docPartGallery.get(qn('w:val'))
            docPartUnique = docPartObj.find(qn('w:docPartUnique'))
            if docPartUnique is not None:
                result['unique'] = True
        # Alias
        alias = sdtPr.find(qn('w:alias'))
        if alias is not None:
            result['alias'] = alias.get(qn('w:val'))
        # Lock
        lock = sdtPr.find(qn('w:lock'))
        if lock is not None:
            result['lock'] = lock.get(qn('w:val'))
        # Placeholder
        placeholder = sdtPr.find(qn('w:placeholder'))
        if placeholder is not None:
            result['placeholder'] = True

    # Content inside SDT
    sdtContent = sdt_elem.find(qn('w:sdtContent'))
    if sdtContent is not None:
        content = []
        for child in sdtContent:
            tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
            if tag == 'p':
                content.append(extract_paragraph_full(child))
            elif tag == 'tbl':
                content.append({'type': 'table', 'table': extract_table_full(child)})
        result['content'] = content
    return result


def extract_settings(doc):
    """Extract document settings (zoom, view, etc.)."""
    try:
        settings_part = doc.part.settings_part
        if settings_part is None:
            return None
        root = settings_part._element
        result = {}
        zoom = root.find(qn('w:zoom'))
        if zoom is not None:
            result['zoom'] = zoom.get(qn('w:percent'))
            result['zoom_type'] = zoom.get(qn('w:val'))
        view = root.find(qn('w:view'))
        if view is not None:
            result['view'] = view.get(qn('w:val'))
        defaultTabStop = root.find(qn('w:defaultTabStop'))
        if defaultTabStop is not None:
            result['default_tab_stop_cm'] = twips_to_cm(int(defaultTabStop.get(qn('w:val'), 0)))
        evenAndOddHeaders = root.find(qn('w:evenAndOddHeaders'))
        if evenAndOddHeaders is not None:
            result['even_and_odd_headers'] = True
        return result if result else None
    except Exception:
        return None


# =============================================================================
# Markdown report generator
# =============================================================================

def generate_markdown_report(audit_data, output_path):
    """Generate a human-readable Markdown report."""
    lines = []

    fi = audit_data.get('file_info', {})
    summary = audit_data.get('summary', {})
    sections = audit_data.get('sections', [])
    styles = audit_data.get('styles', {})
    content = audit_data.get('content', [])
    flags = audit_data.get('format_flags', {})

    lines.append('# DOCX Format Audit Report')
    lines.append('')
    lines.append(f'**File:** `{fi.get("filename", "N/A")}`')
    lines.append(f'**Size:** {fi.get("size_bytes", 0):,} bytes')
    lines.append('')

    # Core properties
    cp = audit_data.get('core_properties', {})
    if cp:
        lines.append('## Document Properties')
        lines.append('')
        lines.append(f'| Property | Value |')
        lines.append(f'|----------|-------|')
        for k, v in cp.items():
            if v:
                lines.append(f'| {k} | {v} |')
        lines.append('')

    # Summary
    lines.append('## Summary')
    lines.append('')
    lines.append(f'| Metric | Count |')
    lines.append(f'|--------|-------|')
    lines.append(f'| Total paragraphs | {summary.get("total_paragraphs", 0)} |')
    lines.append(f'| Total tables | {summary.get("total_tables", 0)} |')
    lines.append(f'| Total sections | {summary.get("total_sections", 0)} |')
    lines.append(f'| Headings | {summary.get("heading_count", 0)} |')
    lines.append(f'| Images | {summary.get("image_count", 0)} |')
    lines.append(f'| Empty paragraphs (blank lines) | {summary.get("empty_paragraph_count", 0)} |')
    lines.append('')

    # Heading structure
    headings = summary.get('heading_structure', [])
    if headings:
        lines.append('## Heading Structure')
        lines.append('')
        lines.append(f'| # | Level | Style | Text |')
        lines.append(f'|---|-------|-------|------|')
        for h in headings:
            lines.append(f'| {h["content_index"]} | {h["level"]} | {h["style"]} | {h["text"][:80]} |')
        lines.append('')

    # Sections
    if sections:
        lines.append('## Page Setup / Sections')
        lines.append('')
        for i, sec in enumerate(sections):
            lines.append(f'### Section {i + 1}')
            props = sec.get('properties', {})
            margins = props.get('margins_cm', {})
            lines.append('')
            lines.append(f'| Property | Value |')
            lines.append(f'|----------|-------|')
            lines.append(f'| Page size | {props.get("page_width_cm", "?")} x {props.get("page_height_cm", "?")} cm |')
            lines.append(f'| Orientation | {props.get("orientation", "?")} |')
            if margins:
                lines.append(f'| Top margin | {margins.get("top", "?")} cm |')
                lines.append(f'| Bottom margin | {margins.get("bottom", "?")} cm |')
                lines.append(f'| Left margin | {margins.get("left", "?")} cm |')
                lines.append(f'| Right margin | {margins.get("right", "?")} cm |')
                lines.append(f'| Header distance | {margins.get("header", "?")} cm |')
                lines.append(f'| Footer distance | {margins.get("footer", "?")} cm |')
            pn = props.get('page_numbering', {})
            if pn:
                lines.append(f'| Page number format | {pn.get("format", "?")} |')
                lines.append(f'| Page number start | {pn.get("start", "?")} |')
            if props.get('different_first_page'):
                lines.append(f'| Different first page | Yes |')
            if props.get('different_odd_even'):
                lines.append(f'| Different odd/even | Yes |')

            # Columns
            cols = props.get('columns', {})
            if cols:
                lines.append(f'| Columns | {cols.get("num", 1)} |')

            lines.append('')

            # Headers/Footers
            hf = sec.get('headers_footers', {})
            if hf:
                lines.append(f'**Headers/Footers:**')
                for k, v in hf.items():
                    if k in ('header_linked_to_previous', 'footer_linked_to_previous'):
                        continue
                    lines.append(f'- **{k}:**')
                    for item in v:
                        if isinstance(item, dict) and item.get('type') == 'paragraph':
                            lines.append(f'  - "{item.get("text", "")[:100]}" (style: {item.get("style", "default")})')
                lines.append('')

    # Format flags
    lines.append('## Format Flags')
    lines.append('')

    if flags.get('page_break_before_positions'):
        lines.append('### Page Break Before (standalone pages)')
        items = flags['page_break_before_positions']
        lines.append(f'Paragraphs {", ".join(str(i) for i in items)} start on a new page.')
        lines.append('')

    if flags.get('explicit_page_break_positions'):
        lines.append('### Explicit Page Breaks')
        items = flags['explicit_page_break_positions']
        lines.append(f'Paragraphs {", ".join(str(i) for i in items)} contain explicit page breaks.')
        lines.append('')

    if flags.get('section_change_positions'):
        lines.append('### Section Breaks (in-paragraph)')
        items = flags['section_change_positions']
        lines.append(f'Paragraphs {", ".join(str(i) for i in items)} contain section breaks.')
        lines.append('')

    if flags.get('empty_paragraph_positions'):
        lines.append('### Empty Paragraphs (blank lines)')
        items = flags['empty_paragraph_positions'][:30]  # cap at 30 for readability
        suffix = '...' if len(flags['empty_paragraph_positions']) > 30 else ''
        lines.append(f'Paragraphs: {", ".join(str(i) for i in items)}{suffix}')
        lines.append(f'Total: {len(flags["empty_paragraph_positions"])}')
        lines.append('')

    # Tables
    if flags.get('tables_summary'):
        lines.append('### Tables')
        lines.append('')
        lines.append(f'| Index | Rows | Cols |')
        lines.append(f'|-------|------|------|')
        for t in flags['tables_summary']:
            lines.append(f'| {t["content_index"]} | {t["rows"]} | {t["cols"]} |')
        lines.append('')

    # Images
    if flags.get('images'):
        lines.append('### Images')
        lines.append('')
        for img_group in flags['images']:
            for img in img_group.get('images', []):
                w = img.get('width_cm', '?')
                h = img.get('height_cm', '?')
                name = img.get('name', 'unnamed')
                lines.append(f'- **{name}** ({w} x {h} cm) at paragraph {img_group["content_index"]}')
        lines.append('')

    # TOC info
    if flags.get('toc_entries'):
        lines.append('### Table of Contents')
        lines.append(f'Found {len(flags["toc_entries"])} TOC-related elements.')
        lines.append('')

    # Styles summary
    if styles:
        lines.append('## Defined Styles')
        lines.append('')
        lines.append(f'| # | Name | Type | Font | Size | Bold | Based On |')
        lines.append(f'|---|------|------|------|------|------|----------|')
        for i, (name, s) in enumerate(styles.items()):
            font_info = s.get('font', {})
            lines.append(
                f'| {i+1} | {name} | {s.get("type", "?")} | '
                f'{font_info.get("name", "-")} | '
                f'{font_info.get("size_pt", "-")} | '
                f'{font_info.get("bold", "-")} | '
                f'{s.get("base_on", "-")} |'
            )
        lines.append('')

    # Content detail (first 200 items for readability)
    lines.append('## Content Sequence (first 200 items)')
    lines.append('')
    lines.append(f'| Index | Type | Style | Text Preview | Key Format |')
    lines.append(f'|-------|------|-------|-------------|------------|')
    for i, item in enumerate(content[:200]):
        if item['type'] == 'paragraph':
            props = item.get('properties', {})
            fmt_bits = []
            if props.get('page_break_before'):
                fmt_bits.append('page-break-before')
            if props.get('keep_with_next'):
                fmt_bits.append('keep-with-next')
            if item.get('explicit_page_break'):
                fmt_bits.append('explicit-page-break')
            if item.get('is_empty'):
                fmt_bits.append('EMPTY')
            if props.get('has_section_break'):
                fmt_bits.append('SECTION-BREAK')
            ls = props.get('line_spacing_rule', '')
            if ls:
                fmt_bits.append(f'ls={ls}')
            fmt_str = ', '.join(fmt_bits) if fmt_bits else '-'
            text_preview = item.get('text', '')[:60]
            lines.append(
                f'| {item["index"]} | P | {item.get("style", "-")} | '
                f'{text_preview} | {fmt_str} |'
            )
        elif item['type'] == 'table':
            tbl = item.get('table', {})
            lines.append(
                f'| {tbl.get("index", "?")} | TABLE | '
                f'{tbl.get("properties", {}).get("style", "-")} | '
                f'{tbl.get("row_count", 0)}r x {tbl.get("col_count", 0)}c | - |'
            )
        elif item['type'] == 'sdt':
            sdt = item.get('sdt', {})
            tag = sdt.get('alias', sdt.get('tag', 'TOC' if sdt.get('is_toc') else 'SDT'))
            lines.append(f'| - | SDT | {tag} | - | - |')
    lines.append('')

    # Numbering
    numbering = audit_data.get('numbering', {})
    if numbering:
        lines.append('## Numbering Definitions')
        lines.append('')
        for name, ndef in numbering.items():
            if 'levels' in ndef:
                lines.append(f'### {name}')
                lines.append('')
                for lvl, ldef in sorted(ndef['levels'].items()):
                    rp = ldef.get('run_properties', {})
                    pp = ldef.get('paragraph_properties', {})
                    lines.append(
                        f'- Level {lvl}: {ldef.get("format", "?")} '
                        f'"{ldef.get("text_template", "")}" '
                        f'font={rp.get("font_size_pt", "?")}pt '
                        f'bold={rp.get("bold", False)} '
                        f'indent={pp.get("indent_left_cm", "?")}cm'
                    )
                lines.append('')

    # Write output
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))


# =============================================================================
# CLI
# =============================================================================

def main():
    if len(sys.argv) < 2:
        print(__doc__)
        print("Usage: python docx_format_audit.py <input.docx> [output.json]")
        print("       python docx_format_audit.py <input.docx> --markdown report.md")
        sys.exit(1)

    input_path = sys.argv[1]
    if not os.path.exists(input_path):
        print(f"Error: File not found: {input_path}")
        sys.exit(1)

    print(f"Auditing: {input_path}", file=sys.stderr)
    print(f"File size: {os.path.getsize(input_path):,} bytes", file=sys.stderr)

    # Run audit
    audit_data = audit_docx(input_path)

    # Determine output mode
    if '--markdown' in sys.argv or '-m' in sys.argv:
        # Markdown report
        md_idx = sys.argv.index('--markdown') if '--markdown' in sys.argv else sys.argv.index('-m')
        md_path = sys.argv[md_idx + 1] if md_idx + 1 < len(sys.argv) else input_path.replace('.docx', '_audit.md')
        print(f"Generating Markdown report: {md_path}", file=sys.stderr)
        generate_markdown_report(audit_data, md_path)
        print(f"Done: {md_path}", file=sys.stderr)
    else:
        # JSON output
        json_path = sys.argv[2] if len(sys.argv) > 2 else None

        class AuditEncoder(json.JSONEncoder):
            def default(self, obj):
                try:
                    return super().default(obj)
                except TypeError:
                    return str(obj)

        json_str = json.dumps(audit_data, cls=AuditEncoder, ensure_ascii=False, indent=2)

        if json_path:
            with open(json_path, 'w', encoding='utf-8') as f:
                f.write(json_str)
            print(f"Done: {json_path}", file=sys.stderr)
            # Quick stats
            stats = audit_data.get('summary', {})
            print(f"  Paragraphs: {stats.get('total_paragraphs', 0)}", file=sys.stderr)
            print(f"  Tables: {stats.get('total_tables', 0)}", file=sys.stderr)
            print(f"  Sections: {stats.get('total_sections', 0)}", file=sys.stderr)
            print(f"  Headings: {stats.get('heading_count', 0)}", file=sys.stderr)
            print(f"  Images: {stats.get('image_count', 0)}", file=sys.stderr)
        else:
            print(json_str)


if __name__ == '__main__':
    main()
