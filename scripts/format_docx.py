#!/usr/bin/env python3
"""
DocxFormatter — 公文格式刷工具
按照公文排版标准自动格式化 Word 文档。

用法:
    python format_docx.py <文件或目录路径>

依赖:
    pip install python-docx lxml
"""

import os
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, Cm
    from docx.enum.text import WD_LINE_SPACING, WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from lxml import etree
except ImportError:
    print("请先安装依赖: pip install python-docx lxml")
    sys.exit(1)


# ============================================================
# 常量
# ============================================================

MARGIN_TOP = 3.7
MARGIN_BOTTOM = 3.0
MARGIN_LEFT = 2.8
MARGIN_RIGHT = 2.6
LINE_SPACING = 29

ENG_FONT = "Times New Roman"
DEFAULT_CN_FONT = "方正仿宋_GBK"
DEFAULT_SIZE_PT = 16

FONT_MAP = {
    "title":  {"cn_font": "方正小标宋_GBK", "size_pt": 22},
    "h1":     {"cn_font": "方正黑体_GBK",   "size_pt": 16},
    "h2":     {"cn_font": "方正楷体_GBK",   "size_pt": 16},
}

RE_H1 = re.compile(r'^[一二三四五六七八九十百千]+、')
RE_H2 = re.compile(r'^（[一二三四五六七八九十百千]+）')

PUNCT_MAP = {
    ',': '，', ';': '；', ':': '：',
    '!': '！', '?': '？', '(': '（', ')': '）',
}

TABLE_CN_FONT = "方正仿宋_GBK"
TABLE_SIZE_PT = 10.5


# ============================================================
# 辅助
# ============================================================

def is_numeric_text(text):
    t = text.strip()
    if not t:
        return False
    if t in ('-', '—', '–'):
        return True
    t = t.replace('%', '').replace('，', '').replace(',', '').strip()
    try:
        float(t)
        return True
    except ValueError:
        return False


def classify_paragraph(text):
    t = text.strip()
    if RE_H1.match(t):
        return 'h1'
    if RE_H2.match(t):
        return 'h2'
    return 'body'


def _rm(rPr, tag):
    old = rPr.find(qn(tag))
    if old is not None:
        rPr.remove(old)


# ============================================================
# 字体
# ============================================================

def set_run_font(run, cn_font, size_pt):
    rPr = run._element.get_or_add_rPr()
    _rm(rPr, 'w:rFonts')
    rf = etree.SubElement(rPr, qn('w:rFonts'))
    rf.set(qn('w:ascii'), ENG_FONT)
    rf.set(qn('w:hAnsi'), ENG_FONT)
    rf.set(qn('w:cs'), ENG_FONT)
    rf.set(qn('w:eastAsia'), cn_font)
    half = str(int(size_pt * 2))
    for t in ('w:sz', 'w:szCs'):
        _rm(rPr, t)
        e = etree.SubElement(rPr, qn(t))
        e.set(qn('w:val'), half)
    _rm(rPr, 'w:b')


def set_run_font_bold(run, cn_font, size_pt):
    set_run_font(run, cn_font, size_pt)
    rPr = run._element.get_or_add_rPr()
    _rm(rPr, 'w:b')
    etree.SubElement(rPr, qn('w:b'))


# ============================================================
# 标点
# ============================================================

def replace_quotes_in_document(doc):
    is_open = True
    for para in doc.paragraphs:
        for run in para.runs:
            chars = []
            for ch in run.text:
                if ch == '"':
                    chars.append('「' if is_open else '」')
                    is_open = not is_open
                elif ch == "'":
                    chars.append('『' if is_open else '』')
                    is_open = not is_open
                else:
                    chars.append(ch)
            run.text = ''.join(chars)


def replace_punctuation_in_document(doc):
    for para in doc.paragraphs:
        for run in para.runs:
            text = run.text
            new = []
            for i, ch in enumerate(text):
                if ch.isdigit():
                    new.append(ch)
                    continue
                if ch == '.':
                    prev = text[i - 1] if i > 0 else ''
                    nxt = text[i + 1] if i < len(text) - 1 else ''
                    if prev.isdigit() and nxt.isdigit():
                        new.append(ch)
                        continue
                if ord(ch) < 127 and ch in PUNCT_MAP:
                    new.append(PUNCT_MAP[ch])
                else:
                    new.append(ch)
            run.text = ''.join(new)


# ============================================================
# 表格处理 (纯 python-docx)
# ============================================================

def _get_table_avail_width(doc):
    """计算表格可用宽度（dxa/twips）。"""
    s = doc.sections[0]
    avail_emu = s.page_width - s.left_margin - s.right_margin
    return int(avail_emu / 914400 * 1440)  # EMU -> twips


def process_table(table, avail_width_dxa):
    """按照公文标准格式化表格。

    简洁版：只做必要的格式化，不过度操作 XML。
    """
    tbl = table._tbl
    tblPr = tbl.tblPr
    num_rows = len(table.rows)
    num_cols = len(table.columns)
    if num_rows == 0 or num_cols == 0:
        return

    # ---- 0. 移除表格样式引用（避免样式干扰） ----
    for tag in ('w:tblStyle', 'w:tblStyleRowBandSize', 'w:tblStyleColBandSize'):
        old = tblPr.find(qn(tag))
        if old is not None:
            tblPr.remove(old)

    # ---- 1. 表格宽度 = 页面可用宽度 ----
    old_w = tblPr.find(qn('w:tblW'))
    if old_w is not None:
        tblPr.remove(old_w)
    tblW = etree.SubElement(tblPr, qn('w:tblW'))
    tblW.set(qn('w:w'), str(avail_width_dxa))
    tblW.set(qn('w:type'), 'dxa')

    # ---- 2. 均分列宽 ----
    cell_w = avail_width_dxa // num_cols
    for row in table.rows:
        for cell in row.cells:
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            old_tcW = tcPr.find(qn('w:tcW'))
            if old_tcW is not None:
                tcPr.remove(old_tcW)
            tcW = etree.SubElement(tcPr, qn('w:tcW'))
            tcW.set(qn('w:w'), str(cell_w))
            tcW.set(qn('w:type'), 'dxa')

    # ---- 3. 字体 ----
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                for run in para.runs:
                    set_run_font(run, TABLE_CN_FONT, TABLE_SIZE_PT)

    # ---- 4. 段落：无缩进、无间距、单倍行距 ----
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                pf = para.paragraph_format
                pf.left_indent = Pt(0)
                pf.right_indent = Pt(0)
                pf.first_line_indent = Pt(0)
                pf.space_before = Pt(0)
                pf.space_after = Pt(0)
                pf.line_spacing_rule = WD_LINE_SPACING.SINGLE

    # ---- 5. 行高：最小值 0.7cm ----
    for row in table.rows:
        tr = row._tr
        trPr = tr.get_or_add_trPr()
        old = trPr.find(qn('w:trHeight'))
        if old is not None:
            trPr.remove(old)
        h = etree.SubElement(trPr, qn('w:trHeight'))
        h.set(qn('w:val'), '397')  # 0.7cm ≈ 397 twips
        h.set(qn('w:hRule'), 'atLeast')

    # ---- 6. 单元格边距：上下0，左右0.19cm ----
    old_mar = tblPr.find(qn('w:tblCellMar'))
    if old_mar is not None:
        tblPr.remove(old_mar)
    mar = etree.SubElement(tblPr, qn('w:tblCellMar'))
    for edge, val in [('top', 0), ('bottom', 0), ('left', 0.19), ('right', 0.19)]:
        e = etree.SubElement(mar, qn(f'w:{edge}'))
        e.set(qn('w:w'), str(int(Cm(val))))
        e.set(qn('w:type'), 'dxa')

    # ---- 7. 边框：外粗内细 ----
    old_b = tblPr.find(qn('w:tblBorders'))
    if old_b is not None:
        tblPr.remove(old_b)
    borders = etree.SubElement(tblPr, qn('w:tblBorders'))
    for edge in ('top', 'bottom', 'left', 'right'):
        b = etree.SubElement(borders, qn(f'w:{edge}'))
        b.set(qn('w:val'), 'single')
        b.set(qn('w:sz'), '12')
        b.set(qn('w:color'), '000000')
        b.set(qn('w:space'), '0')
    for edge in ('insideV', 'insideH'):
        b = etree.SubElement(borders, qn(f'w:{edge}'))
        b.set(qn('w:val'), 'single')
        b.set(qn('w:sz'), '4')
        b.set(qn('w:color'), '000000')
        b.set(qn('w:space'), '0')

    # ---- 8. 垂直居中 ----
    for row in table.rows:
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            old = tcPr.find(qn('w:vAlign'))
            if old is not None:
                tcPr.remove(old)
            va = etree.SubElement(tcPr, qn('w:vAlign'))
            va.set(qn('w:val'), 'center')

    # ---- 9. 首行：居中、加粗、keepWithNext ----
    first_row = table.rows[0]
    for cell in first_row.cells:
        for para in cell.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                set_run_font_bold(run, TABLE_CN_FONT, TABLE_SIZE_PT)
            pPr = para._p.get_or_add_pPr()
            old = pPr.find(qn('w:keepNext'))
            if old is not None:
                pPr.remove(old)
            etree.SubElement(pPr, qn('w:keepNext'))

    # ---- 10. 数据行对齐 ----
    for row_idx in range(1, num_rows):
        for cell_idx, cell in enumerate(table.rows[row_idx].cells):
            for para in cell.paragraphs:
                text = para.text.strip()
                if cell_idx == 0:
                    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                elif is_numeric_text(text):
                    para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                else:
                    para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # ---- 11. 合计行：居中加粗 ----
    last_row = table.rows[-1]
    if last_row.cells:
        t = last_row.cells[0].text.strip()
        if t.startswith('合计'):
            for cell in last_row.cells:
                for para in cell.paragraphs:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in para.runs:
                        set_run_font_bold(run, TABLE_CN_FONT, TABLE_SIZE_PT)

    # ---- 12. 表格居中 ----
    old_jc = tblPr.find(qn('w:jc'))
    if old_jc is not None:
        tblPr.remove(old_jc)
    jc = etree.SubElement(tblPr, qn('w:jc'))
    jc.set(qn('w:val'), 'center')


# ============================================================
# 主格式化
# ============================================================

def format_docx(input_path, output_path):
    doc = Document(input_path)

    # 1. 页边距
    for section in doc.sections:
        section.top_margin = Cm(MARGIN_TOP)
        section.bottom_margin = Cm(MARGIN_BOTTOM)
        section.left_margin = Cm(MARGIN_LEFT)
        section.right_margin = Cm(MARGIN_RIGHT)

    # 2. 全文统一：仿宋三号 + 29磅行距
    all_paras = list(doc.paragraphs)
    non_empty = [p for p in all_paras if p.text.strip()]
    title_id = id(non_empty[0]) if non_empty else None

    for para in all_paras:
        pf = para.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(LINE_SPACING)
        for run in para.runs:
            set_run_font(run, DEFAULT_CN_FONT, DEFAULT_SIZE_PT)

    # 3. 标题字体覆盖
    for para in all_paras:
        text = para.text.strip()
        if id(para) == title_id:
            ptype = 'title'
        elif text:
            ptype = classify_paragraph(text)
        else:
            ptype = 'body'
        if ptype in FONT_MAP:
            cfg = FONT_MAP[ptype]
            for run in para.runs:
                set_run_font(run, cfg['cn_font'], cfg['size_pt'])

    # 4. 大标题居中，其余首行缩进2字符
    for para in all_paras:
        pf = para.paragraph_format
        if id(para) == title_id:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.first_line_indent = Pt(0)
        else:
            pf.first_line_indent = Pt(32)

    # 5. 标点替换
    replace_quotes_in_document(doc)
    replace_punctuation_in_document(doc)

    # 6. 表格
    if doc.tables:
        avail = _get_table_avail_width(doc)
        for table in doc.tables:
            process_table(table, avail)

    # 7. 保存
    doc.save(output_path)
    count = sum(1 for p in doc.paragraphs if p.text.strip())
    print(f"格式化完成，共处理 {count} 个段落")


# ============================================================
# .doc 转换 (COM，可选)
# ============================================================

def convert_doc_to_docx(doc_path):
    import tempfile
    try:
        import win32com.client
    except ImportError:
        raise RuntimeError(
            "未安装 pywin32，无法转换 .doc 文件。\n"
            "请先用 WPS/Word 将文件另存为 .docx 格式。"
        )

    for pid in ['kwps.Application', 'Kwps.Application', 'Word.Application']:
        try:
            app = win32com.client.Dispatch(pid)
            break
        except Exception:
            app = None
    if app is None:
        raise RuntimeError("未检测到 WPS/Word，无法转换 .doc 文件")

    tmp = tempfile.NamedTemporaryFile(suffix='.docx', delete=False)
    tmp_path = tmp.name
    tmp.close()

    try:
        app.Visible = False
        app.DisplayAlerts = False
        doc = app.Documents.Open(os.path.abspath(doc_path))
        doc.SaveAs2(os.path.abspath(tmp_path), FileFormat=16)
        doc.Close()
    except Exception as e:
        if os.path.exists(tmp_path):
            os.unlink(tmp_path)
        raise RuntimeError(f"转换失败：{e}")
    finally:
        try:
            app.Quit()
        except Exception:
            pass
    return tmp_path


def make_output_path(input_path):
    p = Path(input_path)
    stem = p.stem
    if stem.endswith('_已格式化'):
        return str(p.parent / f"{stem[:-5]}.docx")
    return str(p.parent / f"{stem}_已格式化.docx")


def process_file(file_path, status_callback=None):
    file_path = str(file_path).strip().strip('"').strip("'")
    if not os.path.isfile(file_path):
        return False, "文件不存在", None

    ext = os.path.splitext(file_path)[1].lower()
    if ext not in ('.docx', '.doc'):
        return False, f"不支持的文件格式：{ext}", None

    output_path = make_output_path(file_path)
    temp_docx = None

    try:
        if ext == '.doc':
            if status_callback:
                status_callback(f"转换 {os.path.basename(file_path)} ...")
            temp_docx = convert_doc_to_docx(file_path)
            work_path = temp_docx
        else:
            work_path = file_path

        if status_callback:
            status_callback(f"格式化 {os.path.basename(file_path)} ...")

        format_docx(work_path, output_path)

        if temp_docx and os.path.exists(temp_docx):
            os.unlink(temp_docx)
        return True, "格式化成功", output_path

    except Exception as e:
        if temp_docx and os.path.exists(temp_docx):
            os.unlink(temp_docx)
        return False, f"格式化失败：{e}", None


def main():
    if len(sys.argv) < 2:
        print("用法: python format_docx.py <文件或目录路径>")
        sys.exit(1)

    target = sys.argv[1]

    if os.path.isfile(target):
        success, message, output_path = process_file(target)
        if success:
            print(f"[OK] {message}: {output_path}")
        else:
            print(f"[FAIL] {message}")
            sys.exit(1)

    elif os.path.isdir(target):
        files = [
            os.path.join(target, f) for f in os.listdir(target)
            if f.lower().endswith(('.docx', '.doc')) and not f.startswith('~$')
        ]
        if not files:
            print("目录中未找到 .docx 或 .doc 文件")
            sys.exit(1)

        print(f"找到 {len(files)} 个文件")
        ok = fail = 0
        for i, f in enumerate(files, 1):
            print(f"[{i}/{len(files)}] {os.path.basename(f)} ...", end=" ")
            s, msg, out = process_file(f)
            if s:
                print(f"OK -> {os.path.basename(out)}")
                ok += 1
            else:
                print(f"FAIL: {msg}")
                fail += 1
        print(f"\n全部完成: 成功 {ok}, 失败 {fail}")

    else:
        print(f"路径不存在: {target}")
        sys.exit(1)


if __name__ == '__main__':
    main()
