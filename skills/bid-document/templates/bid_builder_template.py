# -*- coding: utf-8 -*-
"""某化工集团2027-2028评估机构备选库入围项目 服务方案 docx 构建工具库
标题使用内置 Heading 1-4 样式（导航窗格可见）；正文首行缩进2字符、1.5倍行距、两端对齐。
"""
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BODY_EAST = '宋体'
HEAD_EAST = '黑体'
LATIN = 'Times New Roman'


def _ensure_rfonts(rPr):
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    return rFonts


def _set_run(run, size=12, bold=False, east=BODY_EAST, latin=LATIN, color=None):
    run.font.name = latin
    run.font.size = Pt(size)
    run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = _ensure_rfonts(rPr)
    rFonts.set(qn('w:ascii'), latin)
    rFonts.set(qn('w:hAnsi'), latin)
    rFonts.set(qn('w:eastAsia'), east)


def set_first_line_chars(para, chars=200):
    pPr = para._p.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = OxmlElement('w:ind')
        pPr.append(ind)
    ind.set(qn('w:firstLineChars'), str(chars))
    ind.set(qn('w:firstLine'), '480')


def init_document():
    doc = Document()
    sec = doc.sections[0]
    # F1：A4 纸型（11906×16838 twips），页边距保持现有设定
    sec.page_width = Twips(11906)
    sec.page_height = Twips(16838)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(2.8)
    sec.right_margin = Cm(2.6)
    # Normal 样式
    st = doc.styles['Normal']
    st.font.name = LATIN
    st.font.size = Pt(12)
    rPr = st.element.get_or_add_rPr()
    rFonts = _ensure_rfonts(rPr)
    rFonts.set(qn('w:ascii'), LATIN)
    rFonts.set(qn('w:hAnsi'), LATIN)
    rFonts.set(qn('w:eastAsia'), BODY_EAST)
    st.paragraph_format.line_spacing = 1.5
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.space_before = Pt(0)
    # 标题样式（去掉默认蓝色与内置斜体：Heading 4 等 Word 内置样式默认带 <w:i/>，须显式关闭）
    specs = {1: (16, Pt(16), Pt(10)), 2: (14, Pt(12), Pt(6)), 3: (13, Pt(10), Pt(4)), 4: (12, Pt(8), Pt(4))}
    for lv, (size, before, after) in specs.items():
        hs = doc.styles['Heading %d' % lv]
        hs.font.name = LATIN
        hs.font.size = Pt(size)
        hs.font.bold = True
        hs.font.italic = False
        hs.font.color.rgb = RGBColor(0, 0, 0)
        hrPr = hs.element.get_or_add_rPr()
        # 显式写入 <w:i w:val="0"/> 覆盖继承的斜体；须插在正确位置（rFonts→b→bCs→i→iCs→color→sz 的 schema 顺序）
        for ital in list(hrPr.findall(qn('w:i'))) + list(hrPr.findall(qn('w:iCs'))):
            hrPr.remove(ital)
        i_el = OxmlElement('w:i'); i_el.set(qn('w:val'), '0')
        ics_el = OxmlElement('w:iCs'); ics_el.set(qn('w:val'), '0')
        anchors = [qn('w:bCs'), qn('w:b'), qn('w:rFonts')]  # 依序找最近锚点插入
        for a in anchors:
            node = hrPr.find(a)
            if node is not None:
                node.addnext(ics_el)
                node.addnext(i_el)
                break
        else:
            hrPr.append(i_el)
            hrPr.append(ics_el)
        hrFonts = _ensure_rfonts(hrPr)
        hrFonts.set(qn('w:ascii'), LATIN)
        hrFonts.set(qn('w:hAnsi'), LATIN)
        hrFonts.set(qn('w:eastAsia'), HEAD_EAST)
        hpf = hs.paragraph_format
        hpf.space_before = before
        hpf.space_after = after
        hpf.line_spacing = 1.3
        hpf.keep_with_next = True
        # 同步关闭链接的字符样式（Heading N Char）内置斜体
        try:
            cs = doc.styles['Heading %d Char' % lv]
            cs.font.italic = False
        except KeyError:
            pass
    return doc


def add_page_number(doc):
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True
    footer = sec.footer
    para = footer.paragraphs[0]
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = para.add_run()
    _set_run(run, size=9)
    fld1 = OxmlElement('w:fldChar')
    fld1.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = ' PAGE '
    fld2 = OxmlElement('w:fldChar')
    fld2.set(qn('w:fldCharType'), 'end')
    run._element.append(fld1)
    run._element.append(instr)
    run._element.append(fld2)


def h1(doc, text):
    p = doc.add_paragraph(style='Heading 1')
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    _set_run(r, size=16, bold=True, east=HEAD_EAST)
    return p


def h2(doc, text):
    p = doc.add_paragraph(style='Heading 2')
    r = p.add_run(text)
    _set_run(r, size=14, bold=True, east=HEAD_EAST)
    return p


def h3(doc, text):
    p = doc.add_paragraph(style='Heading 3')
    r = p.add_run(text)
    _set_run(r, size=13, bold=True, east=HEAD_EAST)
    return p


def h4(doc, text):
    p = doc.add_paragraph(style='Heading 4')
    r = p.add_run(text)
    _set_run(r, size=12, bold=True, east=BODY_EAST)
    return p


def p(doc, text, indent=True, size=12, bold=False, align=None, space_after=0, east=BODY_EAST):
    para = doc.add_paragraph()
    pf = para.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(space_after)
    if indent:
        set_first_line_chars(para)
    if align == 'center':
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == 'right':
        para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = para.add_run(text)
    _set_run(r, size=size, bold=bold, east=east)
    return para


def li(doc, text, size=12, level=0, indent_chars=2):
    para = doc.add_paragraph()
    pf = para.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(0)
    set_first_line_chars(para, indent_chars * 100)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = para.add_run(text)
    _set_run(r, size=size)
    return para


def blank(doc, n=1, size=12):
    for _ in range(n):
        para = doc.add_paragraph()
        para.paragraph_format.line_spacing = 1.0
        r = para.add_run('')
        _set_run(r, size=size)


def page_break(doc):
    doc.add_page_break()


def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn('w:shd')):  # 幂等：重复调用不产生多个 shd
        tcPr.remove(old)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)


def table(doc, headers, rows, col_widths=None, size=10.5, center_cols=None, header_size=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    # O5：首行设为跨页重复标题行（tblHeader）
    trPr = t.rows[0]._tr.get_or_add_trPr()
    tblHeader = OxmlElement('w:tblHeader')
    trPr.append(tblHeader)
    # R3：全部行禁止跨页断行（cantSplit），避免行内容被页边界切开
    for r_el in t._tbl.findall(qn('w:tr')):
        rpr = r_el.get_or_add_trPr()
        cant = OxmlElement('w:cantSplit')
        rpr.append(cant)
    hdr = t.rows[0].cells
    hs = header_size or size
    for i, htext in enumerate(headers):
        cell = hdr[i]
        cell.text = ''
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.line_spacing = 1.15
        para.paragraph_format.space_after = Pt(0)
        r = para.add_run(str(htext))
        _set_run(r, size=hs, bold=True, east=HEAD_EAST)
        shade(cell, 'D9D9D9')
    for row in rows:
        tr_obj = t.add_row()
        tr_el = tr_obj._tr
        rpr = tr_el.get_or_add_trPr()
        rpr.append(OxmlElement('w:cantSplit'))
        cells = tr_obj.cells
        for i, val in enumerate(row):
            cell = cells[i]
            cell.text = ''
            para = cell.paragraphs[0]
            para.paragraph_format.line_spacing = 1.15
            para.paragraph_format.space_after = Pt(0)
            if center_cols and i in center_cols:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = para.add_run(str(val))
            _set_run(r, size=size)
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)
    para = doc.add_paragraph()
    para.paragraph_format.line_spacing = 1.0
    r = para.add_run('')
    _set_run(r, size=6)
    return t


def _style_cell(cell, text='', size=8, bold=False, align='center', fill=None, valign='center'):
    """单元格统一样式：底纹、垂直居中、单倍行距、文字。合并单元格多余空段清除。"""
    if fill:
        shade(cell, fill)
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn('w:vAlign')):  # 幂等：重复调用不产生多个 vAlign
        tcPr.remove(old)
    va = OxmlElement('w:vAlign')
    va.set(qn('w:val'), valign)
    tcPr.append(va)
    # 合并单元格会残留多个空段落，仅保留第一个
    paras = cell.paragraphs
    for extra in paras[1:]:
        extra._element.getparent().remove(extra._element)
    para = cell.paragraphs[0]
    for oldrun in list(para.runs):  # 幂等：清除已有文本
        oldrun._element.getparent().remove(oldrun._element)
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER if align == 'center' else WD_ALIGN_PARAGRAPH.LEFT
    pf = para.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if text:
        r = para.add_run(text)
        _set_run(r, size=size, bold=bold, east=HEAD_EAST if bold else BODY_EAST)
    return cell


def _setup_tool_table(t, col_widths, margin_lr=0.08):
    """工具表初始化：网格线、居中、固定列宽、窄边距、行不跨页、表头重复。
    注意：tblPr 子元素须符合 OOXML schema 顺序（tblStyle→tblW→jc→tblLayout→tblCellMar→tblLook），
    不得简单 append 到尾部（否则 Word/officecli schema 校验报 unexpected child element）。"""
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = t._tbl.tblPr
    # tblLook 可能已由 python-docx 生成；先摘除，最后按正确顺序回插
    look = tblPr.find(qn('w:tblLook'))
    if look is not None:
        tblPr.remove(look)
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tblPr.append(layout)
    mar = OxmlElement('w:tblCellMar')
    for side, val in (('top', 0.02), ('left', margin_lr), ('bottom', 0.02), ('right', margin_lr)):
        el = OxmlElement('w:%s' % side)
        el.set(qn('w:w'), str(int(val * 567)))
        el.set(qn('w:type'), 'dxa')
        mar.append(el)
    tblPr.append(mar)
    if look is not None:
        tblPr.append(look)
    for i, w in enumerate(col_widths):
        for row in t.rows:
            row.cells[i].width = Cm(w)
    for r_el in t._tbl.findall(qn('w:tr')):
        rpr = r_el.get_or_add_trPr()
        rpr.append(OxmlElement('w:cantSplit'))
    return t


def _row_height(row, cm_val):
    trPr = row._tr.get_or_add_trPr()
    h = OxmlElement('w:trHeight')
    h.set(qn('w:val'), str(int(cm_val * 567)))
    h.set(qn('w:hRule'), 'atLeast')
    trPr.append(h)


def build_gantt_table(doc, font_size=7.5, header_size=7.0, mark_size=8.0):
    """项目组织实施计划表（仿标杆甘特式表格，以7天完成的项目为例、10天刻度）。

    首行跨列表题 + 列头 + 12 行工作内容，行内对应天列打■。返回表格对象。
    列宽合计 2.60+1.30+10×1.17 = 15.60cm（A4 竖版可用宽度）。
    """
    col_header = ['工作内容', '时间（天）'] + ['第%d天' % i for i in range(1, 11)]
    rows_data = [
        ('1、前期准备', '1', [1]),
        ('资产占有方填申报表', '1', [1]),
        ('2、收集核查资料', '1', [2]),
        ('现场勘察', '1', [2]),
        ('资料收集', '1', [3]),
        ('3、市场调查', '1', [3]),
        ('4、疑难问题解决', '1', [4]),
        ('评定估算', '1', [4]),
        ('初步结论', '1', [5]),
        ('5、与相关部门协调', '1', [5]),
        ('6、出具初稿', '1', [6]),
        ('7、审核出具报告', '1', [7]),
    ]
    n_cols = len(col_header)
    col_widths = [2.55, 1.45] + [1.16] * 10
    t = doc.add_table(rows=2 + len(rows_data), cols=n_cols)
    _setup_tool_table(t, col_widths)
    # 跨列表题行
    t.cell(0, 0).merge(t.cell(0, n_cols - 1))
    _style_cell(t.cell(0, 0), '项目组织实施计划表', size=9, bold=True)
    _row_height(t.rows[0], 0.62)
    # 列头行
    for i, htext in enumerate(col_header):
        _style_cell(t.rows[1].cells[i], htext, size=header_size, bold=True, fill='D9D9D9')
    _row_height(t.rows[1], 0.72)
    # 数据行
    for ri, (work, days, marks) in enumerate(rows_data, start=2):
        row = t.rows[ri]
        _style_cell(row.cells[0], work, size=font_size, align='left')
        _style_cell(row.cells[1], days, size=font_size)
        for d in range(1, 11):
            cell = row.cells[1 + d]
            if d in marks:
                _style_cell(cell, '■', size=mark_size)
            else:
                _style_cell(cell, '')
        _row_height(row, 0.58)
    # 表头行跨页重复（标题行+列头行）
    for ri in (0, 1):
        trPr = t.rows[ri]._tr.get_or_add_trPr()
        trPr.append(OxmlElement('w:tblHeader'))
    para = doc.add_paragraph()
    para.paragraph_format.line_spacing = 1.0
    r = para.add_run('')
    _set_run(r, size=6)
    return t


def build_balance_table(doc, font_size=7.5):
    """项目进度平衡表（两级表头16列：评估要点/审核进度/协作配合进度三组）。

    先完成全部单元格合并（跨列表题、组头横跨、前4列纵跨），再统一填字，
    保证合并单元格无残留空段、行高紧凑。空单元格供实际使用时逐日手填。
    """
    col_widths = [1.15, 1.15, 1.10, 1.10, 0.90, 0.85, 1.00, 0.90, 1.00,
                  0.78, 0.78, 0.78, 0.95, 0.90, 0.90, 1.26]
    n_cols = 16
    n_rows = 8  # 标题 + 2表头 + 4数据 + 1注记
    t = doc.add_table(rows=n_rows, cols=n_cols)
    _setup_tool_table(t, col_widths)
    # ---- 全部合并先行 ----
    t.cell(0, 0).merge(t.cell(0, n_cols - 1))          # 标题行
    t.cell(1, 4).merge(t.cell(1, 8))                   # 评估要点 组头
    t.cell(1, 9).merge(t.cell(1, 12))                  # 审核进度 组头
    t.cell(1, 13).merge(t.cell(1, 15))                 # 协作配合进度 组头
    for c in range(4):                                  # 前4列纵跨两行表头
        t.cell(1, c).merge(t.cell(2, c))
    t.cell(7, 0).merge(t.cell(7, 3))                   # 注记行左
    t.cell(7, 4).merge(t.cell(7, 15))                  # 注记行右
    # ---- 跨列表题 ----
    _style_cell(t.cell(0, 0), '项目进度平衡表', size=9, bold=True)
    _row_height(t.rows[0], 0.62)
    # ---- 一级表头 ----
    _style_cell(t.cell(1, 0), '项目名称', size=font_size, bold=True, fill='D9D9D9')
    _style_cell(t.cell(1, 1), '分类项目名称', size=font_size, bold=True, fill='D9D9D9')
    _style_cell(t.cell(1, 2), '提交复核日期', size=font_size, bold=True, fill='D9D9D9')
    _style_cell(t.cell(1, 3), '预计完成日期', size=font_size, bold=True, fill='D9D9D9')
    _style_cell(t.cell(1, 4), '评估要点', size=font_size, bold=True, fill='D9D9D9')
    _style_cell(t.cell(1, 9), '审核进度', size=font_size, bold=True, fill='D9D9D9')
    _style_cell(t.cell(1, 13), '协作配合进度', size=font_size, bold=True, fill='D9D9D9')
    _row_height(t.rows[1], 0.55)
    # ---- 二级表头 ----
    subs = ['评估依据', '评估原则', '评估参数选取', '报告规范', '评估方法确定',
            '初审', '复审', '终审', '出具评估报告',
            '提交复核', '交委托人', '解决反馈意见']
    for j, s in enumerate(subs):
        _style_cell(t.cell(2, 4 + j), s, size=font_size, bold=True, fill='EFEFEF')
    _row_height(t.rows[2], 1.00)
    # ---- 数据行（第3-6行）----
    data_rows = [('委托人', '建筑物'), ('委托人', '土地'), ('委托人', '设备'), ('委托人', '其他')]
    for ri, (name, cls) in enumerate(data_rows, start=3):
        _style_cell(t.cell(ri, 0), name, size=font_size)
        _style_cell(t.cell(ri, 1), cls, size=font_size)
        for c in range(2, 16):
            _style_cell(t.cell(ri, c), '')
        _row_height(t.rows[ri], 0.68)
    # ---- 注记行（第7行，合并已在前面完成）----
    _style_cell(t.cell(7, 0), '实际完成状况（逐日）', size=font_size, fill='EFEFEF')
    _style_cell(t.cell(7, 4), '由各作业组每日填报，项目组长收集汇总、两相印证，与《项目组织实施计划表》同步更新',
                size=font_size, align='left', fill='EFEFEF')
    _row_height(t.rows[7], 0.68)
    # 表头跨页重复（标题行+两行表头）
    for ri in (0, 1, 2):
        trPr = t.rows[ri]._tr.get_or_add_trPr()
        trPr.append(OxmlElement('w:tblHeader'))
    para = doc.add_paragraph()
    para.paragraph_format.line_spacing = 1.0
    r = para.add_run('')
    _set_run(r, size=6)
    return t


def picture(doc, path, max_w_cm=15.0, max_h_cm=23.0, caption=None, caption_size=10.5):
    """居中插入图片：按最大宽/高（cm）等比缩放，宽高双限取其先到者。

    图片独占一个段落（单倍行距、零间距），保证图与图紧凑排列；
    可选图注（居中、小字号）。路径无效或读取失败时抛出异常由构建脚本暴露。
    """
    from PIL import Image as _PILImage
    _w, _h = _PILImage.open(path).size
    _ratio = _h / float(_w)
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = para.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    run = para.add_run()
    if max_w_cm * _ratio <= max_h_cm:
        run.add_picture(path, width=Cm(max_w_cm))
    else:
        run.add_picture(path, height=Cm(max_h_cm))
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cpf = cp.paragraph_format
        cpf.line_spacing = 1.0
        cpf.space_before = Pt(2)
        cpf.space_after = Pt(6)
        cr = cp.add_run(caption)
        _set_run(cr, size=caption_size)
    return para


def signoff(doc, date='2026年10月20日'):
    p(doc, '某某资产评估土地房地产估价有限公司（加盖投标人公章）', indent=False, align='right')
    p(doc, date, indent=False, align='right')
