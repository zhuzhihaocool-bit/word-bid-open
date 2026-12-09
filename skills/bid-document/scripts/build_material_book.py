# -*- coding: utf-8 -*-
# 【配置区复用】生成《拟投入人员材料册》：改文件头 P 列表（姓名/性别/学历/院校专业/身份证号/年限/图片位置）与 BASE 路径；含图片扩展名自动补全（防丢图）与每人五件套固定结构。生成后必须逐人核对身份证号唯一（防deepcopy镜像值污染）。
"""生成《拟投入人员材料册.docx》：封面+目录+每人材料(身份证/学历证书/社保/承诺书/执业资格证书)"""
import os
from PIL import Image
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

PROJECT_DIR = os.environ.get('BID_PROJECT_DIR', os.path.join(os.getcwd(), 'bid_project'))
BASE = os.path.join(PROJECT_DIR, 'personnel_material')
TMP = os.path.join(PROJECT_DIR, '_tmp_img')
os.makedirs(TMP, exist_ok=True)

# 姓名, 性别, 学历, 院校专业, 身份证号, 从事评估行业年限, 身份证图, 学历图
P = [
 ('某某','男','本科','桂林电子科技大学 会计学','1305XXXXXXXXXXXX19',15,
   [('房地产估价师证书','02'),('房地产估价师证书','03')],[('学历证书','01')]),
 ('王五','男','本科','华东交通大学 经济学','4501XXXXXXXXXXXX17',10,
   [('房地产估价师证书','02'),('房地产估价师证书','03')],[('学历证书','01')]),
 ('胡厚荣','男','本科','宜春学院 资源环境与城乡规划管理','3607XXXXXXXXXXXX58',15,
   [('房地产估价师证书','02'),('资产评估师登记卡','02')],[('学历证书','01')]),
 ('某某','男','本科','吉林建筑工程学院 建筑工程（工民建）','2201XXXXXXXXXXXX72',35,
   [('房地产估价师证书','02'),('房地产估价师证书','03')],[('学历证书','01')]),
 ('某某','男','本科','中国地质大学 会计学','4201XXXXXXXXXXXX16',19,
   [('房地产估价师证书','02'),('房地产估价师证书','03')],[('学历证书','01')]),
 ('莫琼','女','本科','广西财经学院 资产评估','4527XXXXXXXXXXXX4X',9,
   [('房地产估价师证书','02'),('房地产估价师证书','03')],[('学历证书','01')]),
 ('俞媚','女','本科','广东商学院 资源环境与城乡规划管理','4414XXXXXXXXXXXX47',13,
   [('房地产估价师证书','02'),('矿业权评估师证书','04')],[('学历证书','01')]),
 ('卞婧嬏','女','本科','湖北经济学院 资产评估','1405XXXXXXXXXXXX2X',9,
   [('房地产估价师证书','02'),('房地产估价师证书','03')],[('学历证书','01')]),
 ('张三','男','硕士','厦门大学 国民经济学','6501XXXXXXXXXXXX10',19,
   [('房地产估价师证书','02'),('房地产估价师证书','03')],
   [('矿业权评估师证书','03'),('矿业权评估师证书','04')]),
]

# 每人正文起始页码（先估算，渲染后实测回填）
PAGES = {'某某':3,'王五':8,'胡厚荣':13,'某某':19,'某某':24,
         '莫琼':29,'俞媚':34,'卞婧嬏':40,'张三':46}


def shrink(fp, tag):
    im = Image.open(fp).convert('RGB')
    w, h = im.size
    if w > 1600:
        im = im.resize((1600, int(h*1600/w)))
    out = os.path.join(TMP, tag + '.jpg')
    im.save(out, 'JPEG', quality=80)
    return out


def _resolve(fp):
    if os.path.exists(fp):
        return fp
    for ext in ('.png', '.jpg', '.jpeg', '.PNG', '.JPG', '.JPEG'):
        if os.path.exists(fp + ext):
            return fp + ext
    return None


def add_img(doc, relpath, tag, maxw=14.0):
    fp = relpath if os.path.isabs(relpath) else os.path.join(BASE, relpath)
    fp = _resolve(fp)
    if not fp:
        doc.add_paragraph(f'[缺失：{relpath}]')
        return
    sp = shrink(fp, tag)
    doc.add_picture(sp, width=Cm(maxw))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER


def set_run(r, size=10.5, bold=False, font='宋体'):
    r.font.size = Pt(size); r.bold = bold; r.font.name = font
    r._element.rPr.rFonts.set(qn('w:eastAsia'), font)


def heading(doc, text, size=14, space=6):
    p = doc.add_paragraph(); p.paragraph_format.space_before=Pt(space); p.paragraph_format.space_after=Pt(4)
    set_run(p.add_run(text), size, True)
    return p


def subhead(doc, text, size=11):
    p = doc.add_paragraph(); p.paragraph_format.space_before=Pt(4); p.paragraph_format.space_after=Pt(2)
    set_run(p.add_run(text), size, True)
    return p


def body(doc, text, size=10.5, indent=True):
    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(2)
    p.paragraph_format.line_spacing = 1.5
    if indent:
        p.paragraph_format.first_line_indent = Pt(size*2)  # 首行缩进2字符
    set_run(p.add_run(text), size)


doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.left_margin = sec.right_margin = Cm(2.5)
sec.top_margin = sec.bottom_margin = Cm(2.2)

# ===== 页脚页码（封面不显示）=====
from docx.oxml import OxmlElement
sec.different_first_page_header_footer = True
_fp = sec.footer.paragraphs[0]
_fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
_r = _fp.add_run('第 '); set_run(_r, 9)
_r2 = _fp.add_run()
_f1 = OxmlElement('w:fldChar'); _f1.set(qn('w:fldCharType'), 'begin')
_it = OxmlElement('w:instrText'); _it.set(qn('xml:space'), 'preserve'); _it.text = 'PAGE'
_f2 = OxmlElement('w:fldChar'); _f2.set(qn('w:fldCharType'), 'end')
_r2._r.append(_f1); _r2._r.append(_it); _r2._r.append(_f2)
set_run(_r2, 9)
_r3 = _fp.add_run(' 页'); set_run(_r3, 9)

# ===== 封面 =====
for _ in range(4): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
set_run(p.add_run('评估机构备选库遴选项目'), 22, True)
p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
set_run(p.add_run('（招标编号：2026JYZX-GK-021）'), 12)
for _ in range(2): doc.add_paragraph()
p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
set_run(p.add_run('拟投入人员材料册'), 26, True)
for _ in range(6): doc.add_paragraph()
for line in ['投标人：某某资产评估土地房地产估价有限公司','招标人：天津南开科技创新国有资本投资运营有限公司','日期：2026年9月']:
    p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    set_run(p.add_run(line), 13)

# ===== 目录 =====
doc.add_page_break()
heading(doc, '目  录', 16, 0)
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
for i,(name,sex,edu,school,idno,years,idimgs,eduimgs) in enumerate(P,1):
    p = doc.add_paragraph(); p.paragraph_format.line_spacing=1.6
    p.paragraph_format.tab_stops.add_tab_stop(Cm(15.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    set_run(p.add_run(f'{i}. {name}（{sex}，{edu}）'), 11)
    p.add_run('\t'); set_run(p.add_run(f'第 {PAGES[name]} 页'), 11)

# ===== 每人材料 =====
for i,(name,sex,edu,school,idno,years,idimgs,eduimgs) in enumerate(P,1):
    doc.add_page_break()
    heading(doc, f'{i}. {name}', 16, 0)
    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(6)
    set_run(p.add_run(f'性别：{sex}    学历：{edu}（{school}）    身份证号：{idno}    从事评估行业年限：{years}年'), 10.5)

    # 一、身份证
    subhead(doc, '一、居民身份证')
    for k,(fold,fn) in enumerate(idimgs,1):
        add_img(doc, f'{name}/{fold}/{fn}', f'{name}_id{k}', 12.5)

    # 二、学历证书
    doc.add_page_break()
    subhead(doc, '二、学历证书')
    for k,(fold,fn) in enumerate(eduimgs,1):
        add_img(doc, f'{name}/{fold}/{fn}', f'{name}_edu{k}', 14)

    # 三、社保证明
    doc.add_page_break()
    subhead(doc, '三、2026年社会保险参保证明（个人）')
    add_img(doc, f'{name}/社会保险个人缴费明细/01.jpg', f'{name}_sb', 14)

    # 四、从业年限承诺书
    doc.add_page_break()
    subhead(doc, '四、从业年限承诺书')
    p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    set_run(p.add_run('从业年限承诺书'), 14, True)
    doc.add_paragraph()
    body(doc, '致：天津南开科技创新国有资本投资运营有限公司')
    body(doc, f'本人 {name}（身份证号码：{idno}），系某某资产评估土地房地产估价有限公司正式员工。'
              f'本人从事评估行业累计已达 {years} 年，符合本项目招标文件关于项目组成员'
              '“从事评估行业年限不低于5年”的要求。')
    body(doc, '本人承诺以上情况真实、准确，所提交的各项证明材料真实有效。如有不实，愿承担相应法律责任。')
    doc.add_paragraph()
    doc.add_paragraph()
    p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.RIGHT; p.paragraph_format.right_indent=Cm(1)
    set_run(p.add_run('单位（盖章）：某某资产评估土地房地产估价有限公司'), 11)
    p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.RIGHT; p.paragraph_format.right_indent=Cm(1)
    set_run(p.add_run('日期：2026年10月8日'), 11)

    # 五、执业资格证书（标题与两张证书同页）
    doc.add_page_break()
    subhead(doc, '五、相关执业资格证书复印件')
    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(2)
    set_run(p.add_run('（一）房地产估价师注册证书'), 10.5, True)
    add_img(doc, f'{name}/房地产估价师证书/01', f'{name}_fg', 10.5)
    p = doc.add_paragraph(); p.paragraph_format.space_before=Pt(2); p.paragraph_format.space_after=Pt(2)
    set_run(p.add_run('（二）资产评估师登记卡（会员证书）'), 10.5, True)
    add_img(doc, f'{name}/资产评估师登记卡/01', f'{name}_zp', 9.0)

# ===== 结尾说明 =====
doc.add_page_break()
heading(doc, '材料说明', 15, 0)
for line in [
 '1. 本册按招标文件要求，为每名项目组成员提供身份证、学历证书、2026年任意1个月社保证明、从业年限承诺书及相关执业资格证书复印件，均需加盖单位公章。',
 '2. 社会保险证明为“深圳市社会保险历年参保缴费明细表（个人）”，缴费期间覆盖2025年8月至2026年8月，打印日期2026年8月26日，可满足“2026年任意1个月社保证明”的要求。',
 '3. 全部9名成员均为我公司正式员工，均同时具备房地产估价师、资产评估师执业资格，学历均为本科及以上，从事评估行业年限均不低于5年，满足招标文件对项目组成员的全部资格要求。',
 '4. 学历证书均为高等教育毕业证书扫描件（张三另附硕士学位证书），相关信息可在学信网查询验证。',
]:
    p = doc.add_paragraph(); p.paragraph_format.space_after=Pt(3); p.paragraph_format.line_spacing=1.4
    set_run(p.add_run(line), 10.5)

out = os.path.join(PROJECT_DIR, '拟投入人员材料册.docx')
doc.save(out)
print('saved', out, os.path.getsize(out)//1024, 'KB')
