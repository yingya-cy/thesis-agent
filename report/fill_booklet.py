# fill_booklet.py - Fill thesis booklet template (name+paper.docx)
# Usage: python fill_booklet.py <config.json>
# Config fields: title, research_goal, main_content[], research_method,
#   references[], argument{goal,significance,content,focus,difficulty,method},
#   design_plan, abstract_text, student{dept,major,class,name,id,advisor,advisor_title}

import sys, json, os, copy
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml.ns import qn

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(BASE_DIR, '姓名-论文册.docx')
OUTPUT = os.path.join(BASE_DIR, 'output')

def load_config(path):
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)

def is_red(run):
    if not run.font.color or not run.font.color.rgb:
        return False
    return str(run.font.color.rgb) != '000000'

def clear_red(run):
    run.font.color.rgb = RGBColor(0, 0, 0)

# Patterns to identify what kind of red text we're replacing
def is_title_text(text):
    """Short text that's a sample paper title (not a label)"""
    t = text.strip()
    if len(t) < 3: return False
    if len(t) > 60: return False
    if any(kw in t for kw in ['研究目标', '主要内容', '研究方法', '参考文献',
                                 '课题论证', '方案设计', '论文摘要',
                                 '目的：', '意义：', '基本内容', '重点', '难点',
                                 '计划进度', '指 导 教师', '教研室主任']):
        return False
    return True

def is_research_goal_para(para_idx):
    return para_idx == 25

def is_main_content_para(para_idx):
    return 27 <= para_idx <= 30

def is_research_method_para(para_idx):
    return para_idx == 32

def is_reference_para(text):
    return text.strip().startswith('[') and '[J]' in text

def is_argument_label(text):
    t = text.strip()
    return any(t.startswith(k) for k in [
        chr(0x8BFE)+chr(0x9898)+chr(0x8BBA)+chr(0x8BC1),  # 课题论证
        chr(0x76EE)+chr(0x7684)+chr(0xFF1A),                 # 目的：
        chr(0x610F)+chr(0x4E49)+chr(0xFF1A),                 # 意义：
        chr(0x57FA)+chr(0x672C)+chr(0x5185)+chr(0x5BB9),     # 基本内容
        chr(0x91CD)+chr(0x70B9),                              # 重点
        chr(0x96BE)+chr(0x70B9),                              # 难点
        chr(0x7814)+chr(0x7A76)+chr(0x65B9)+chr(0x6CD5),     # 研究方法
    ])

def is_design_label(text):
    return text.strip().startswith(chr(0x65B9)+chr(0x6848)+chr(0x8BBE)+chr(0x8BA1))  # 方案设计

def is_abstract_label(text):
    return text.strip() == chr(0x8BBA)+chr(0x6587)+chr(0x6458)+chr(0x8981)  # 论文摘要

def fill_docx(doc, cfg):
    title = cfg.get('title', '')
    refs = cfg.get('references', [])
    ref_idx = [0]

    # === FILL PARAGRAPHS ===
    for pi, para in enumerate(doc.paragraphs):
        runs = para.runs
        if not runs: continue

        # Check if any run is red
        red_runs = [r for r in runs if is_red(r)]
        if not red_runs: continue

        # Get full red text
        red_text = ''.join(r.text for r in red_runs)

        # Determine what to replace
        replacement = None
        if is_reference_para(red_text):
            i = ref_idx[0]
            if i < len(refs):
                replacement = refs[i]
                ref_idx[0] += 1
        elif is_main_content_para(pi):
            mc = cfg.get('main_content', [])
            idx = pi - 27
            if idx < len(mc):
                replacement = mc[idx]
        elif is_research_method_para(pi):
            replacement = cfg.get('research_method', '')
        elif is_research_goal_para(pi):
            replacement = cfg.get('research_goal', '')
        elif is_title_text(red_text):
            replacement = title

        if replacement is not None:
            for i, r in enumerate(red_runs):
                if i == 0:
                    r.text = replacement
                else:
                    r.text = ''
                clear_red(r)
        else:
            # Label text (section headers) — keep text, just clear red
            for r in red_runs:
                clear_red(r)

    # === FILL TABLE CELLS ===
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    runs = para.runs
                    if not runs: continue
                    red_runs = [r for r in runs if is_red(r)]
                    if not red_runs: continue

                    red_text = ''.join(r.text for r in red_runs)

                    replacement = None
                    if is_title_text(red_text):
                        replacement = title
                    elif is_abstract_label(red_text):
                        replacement = '论文摘要：' + cfg.get('abstract_text', '')
                    elif is_argument_label(red_text):
                        arg = cfg.get('argument', {})
                        t = red_text.strip()
                        label = ''
                        val = ''
                        # Match by which label keyword comes FIRST (strict prefix)
                        if t.startswith('目的：') or t.startswith('目的'):
                            label = '目的：'; val = arg.get('goal', '')
                        elif t.startswith('意义：') or t.startswith('意义'):
                            label = '意义：'; val = arg.get('significance', '')
                        elif t.startswith('基本内容'):
                            label = '基本内容：'; val = arg.get('content', '')
                        elif t.startswith('重点'):
                            label = '重点：'; val = arg.get('focus', '')
                        elif t.startswith('难点'):
                            label = '难点：'; val = arg.get('difficulty', '')
                        elif t.startswith('研究方法'):
                            label = '研究方法：'; val = arg.get('method', '')
                        if val:
                            replacement = label + val
                    elif is_design_label(red_text):
                        replacement = '方案设计：' + cfg.get('design_plan', '')

                    if replacement is not None:
                        # Clear ALL runs in paragraph (old black text + red labels)
                        for r in runs:
                            r.text = ''
                        # Put replacement in first run
                        runs[0].text = replacement
                        clear_red(runs[0])
                    else:
                        # Label text — keep, just clear red
                        for r in red_runs:
                            clear_red(r)

    return doc

def main():
    if len(sys.argv) < 2:
        print('Usage: python fill_booklet.py <config.json>')
        sys.exit(1)

    cfg_path = sys.argv[1]
    cfg = load_config(cfg_path)

    doc = Document(TEMPLATE)
    doc = fill_docx(doc, cfg)

    os.makedirs(OUTPUT, exist_ok=True)
    out_name = 'booklet_' + str(int(__import__('time').time() * 1000)) + '.docx'
    out_path = os.path.join(OUTPUT, out_name)
    doc.save(out_path)
    print(out_path)

if __name__ == '__main__':
    main()
