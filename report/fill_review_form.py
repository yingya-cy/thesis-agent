"""Fill review form by writing to fixed positions. All content from JSON config.
Usage: python fill_review_form.py <template.docx> <config.json>

Config format:
{
  "output": "/path/to/output.docx",
  "fills": {
    "p21": "paper title",
    "p25": "research purpose text",
    ...
    "t1_2_0": "table 1, row 2, col 0 text",
    ...
  }
}
"""
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import sys, json

def clear_yellow(doc):
    """Remove all yellow-highlighted text and highlights from the document.
    Returns count of yellow highlights found (should be >0 for a valid template)."""
    count = 0
    # Clear paragraphs
    for p in doc.paragraphs:
        for r in p.runs:
            rPr = r._element.find(qn('w:rPr'))
            if rPr is not None:
                hl = rPr.find(qn('w:highlight'))
                if hl is not None:
                    r.text = ''
                    rPr.remove(hl)
                    count += 1
    # Clear tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for r in p.runs:
                        rPr = r._element.find(qn('w:rPr'))
                        if rPr is not None:
                            hl = rPr.find(qn('w:highlight'))
                            if hl is not None:
                                r.text = ''
                                rPr.remove(hl)
                                count += 1
    return count

def write_para(doc, idx, text, append=False):
    """Write text to a paragraph by index.
    If append=True, keeps existing runs and adds text after a newline.
    If append=False (default), clears existing runs first."""
    if idx >= len(doc.paragraphs) or not text:
        if idx >= len(doc.paragraphs):
            import sys
            print('WARNING: paragraph index ' + str(idx) + ' out of range (max ' + str(len(doc.paragraphs) - 1) + ')', file=sys.stderr)
        return
    p = doc.paragraphs[idx]
    if append:
        # Add newline + text in a new run, preserving existing content
        br_elem = OxmlElement('w:r')
        br_t = OxmlElement('w:t')
        br_t.text = '\n'
        br_t.set(qn('xml:space'), 'preserve')
        br_elem.append(br_t)
        p._element.append(br_elem)
        r_elem = OxmlElement('w:r')
        t_elem = OxmlElement('w:t')
        t_elem.text = text
        t_elem.set(qn('xml:space'), 'preserve')
        r_elem.append(t_elem)
        p._element.append(r_elem)
    else:
        for r in p.runs:
            r.text = ''
        if p.runs:
            p.runs[0].text = text
        else:
            r_elem = OxmlElement('w:r')
            t_elem = OxmlElement('w:t')
            t_elem.text = text
            t_elem.set(qn('xml:space'), 'preserve')
            r_elem.append(t_elem)
            p._element.append(r_elem)

def write_cell(table, ri, ci, text):
    """Write text to a table cell by position."""
    if ri >= len(table.rows) or ci >= len(table.rows[ri].cells) or not text:
        if ri >= len(table.rows) or ci >= len(table.rows[ri].cells):
            import sys
            print('WARNING: table cell [' + str(ri) + ',' + str(ci) + '] out of range (max [' + str(len(table.rows) - 1) + ',' + str(len(table.rows[ri].cells) - 1) + '])', file=sys.stderr)
        return
    cell = table.rows[ri].cells[ci]
    for p in cell.paragraphs:
        for r in p.runs:
            r.text = ''
    if cell.paragraphs and cell.paragraphs[0].runs:
        cell.paragraphs[0].runs[0].text = text
    elif cell.paragraphs:
        r_elem = OxmlElement('w:r')
        t_elem = OxmlElement('w:t')
        t_elem.text = text
        t_elem.set(qn('xml:space'), 'preserve')
        r_elem.append(t_elem)
        cell.paragraphs[0]._element.append(r_elem)

def fill_review_form(template_path, fills, output_path):
    doc = Document(template_path)

    # Step 1: Clear all yellow text
    yellow_count = clear_yellow(doc)
    if yellow_count == 0:
        import sys
        print('WARNING: no yellow highlights found in template. Is this the correct file?', file=sys.stderr)

    # Step 2: Write by position
    for key, text in fills.items():
        if not text:
            continue
        if key.startswith('ap'):
            # Append to paragraph: "ap24" -> append to paragraph 24
            write_para(doc, int(key[2:]), text, append=True)
        elif key.startswith('p'):
            # Replace paragraph: "p21" -> replace paragraph 21
            write_para(doc, int(key[1:]), text)
        elif key.startswith('t'):
            # Table cell fill: "t1_2_0" -> table 1, row 2, col 0
            parts = key[1:].split('_')
            ti, ri, ci = int(parts[0]), int(parts[1]), int(parts[2])
            if ti < len(doc.tables):
                write_cell(doc.tables[ti], ri, ci, text)

    doc.save(output_path)
    return output_path

if __name__ == '__main__':
    if len(sys.argv) < 3:
        print('Usage: python fill_review_form.py <template.docx> <config.json>')
        sys.exit(1)
    with open(sys.argv[2], 'r', encoding='utf-8') as f:
        cfg = json.load(f)
    fill_review_form(sys.argv[1], cfg.get('fills', {}), cfg.get('output', '/tmp/review.docx'))
    print('SUCCESS: ' + cfg.get('output', '/tmp/review.docx'))
