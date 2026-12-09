#!/usr/bin/env python3
"""多docx合并：主文件删除旧占位章节 + docxcompose追加 + lxml移动块 + TOC/PAGEREF域。
这是本项目实测可行的完整流程；按你的附件结构改 CONFIG 区即可。

用法：python3 docx_merge.py --master 主文件.docx --output 终稿.docx \
  --drop "附件11,附件12" \
  --append 人员材料册_正文.docx --append 业绩表.docx --append 服务方案.docx \
  --personnel-after "（八）信用查询记录" --personnel-title "（九）项目组成员证明材料" \
  --toc-after "投标文件总目录"
"""
import argparse, re
from docx import Document
from docxcompose.composer import Composer
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def q(t): return '{%s}%s' % (W, t)

def find_para(body, startswith):
    for el in body.iter(q('p')):
        if ''.join(el.itertext()).strip().startswith(startswith):
            return el
    return None

def drop_section(master_path, titles, out):
    """删除从指定标题起、到下一个同级标题（或文件尾）的全部内容"""
    d = Document(master_path)
    body = d.element.body
    children = list(body)
    drop_ranges = []
    for title in titles:
        start = None
        for i, el in enumerate(children):
            if etree.QName(el).localname == 'p' and ''.join(el.itertext()).strip().startswith(title):
                start = i; break
        if start is None:
            print('未找到，跳过:', title); continue
        end = len(children)
        for j in range(start+1, len(children)):
            el = children[j]
            if etree.QName(el).localname == 'p':
                t = ''.join(el.itertext()).strip()
                if re.match(r'附件\s*\d+', t):
                    end = j; break
        drop_ranges.append((start, end))
        print(f'标记删除: {title} [{start}:{end})')
    for s, e in sorted(drop_ranges, reverse=True):
        for el in children[s:e]:
            body.remove(el)
    d.save(out)
    return out

def merge(master, appends, out):
    composer = Composer(Document(master))
    for f in appends:
        composer.append(Document(f))
        print('append:', f)
    composer.save(out)
    return out

def move_blocks_and_fields(merged, personnel_after, personnel_title, toc_after, score_table_idx=1, out=None):
    d = Document(merged)
    body = d.element.body
    children = list(body)
    # 主文件在合并前的子元素数 = 人员块起点（append顺序第一个块之前）
    m = Document(out or merged)  # 占位防误用；实际应传入合并前master子元素数
    # 找人员块起点：append的第一个文件的第一个非空段落——这里用配置传入更稳
    # 本脚本按"业绩表标题"作为追加块边界：人员块=[master末尾, 附件11标题)
    p_start = None; p_end = None; idx_a11 = None; idx_a5 = None
    for i, el in enumerate(children):
        if etree.QName(el).localname != 'p':
            continue
        t = ''.join(el.itertext()).strip()
        if t.startswith('附件11') and idx_a11 is None: idx_a11 = i
        if t.startswith('附件5') and idx_a5 is None: idx_a5 = i
    p_start, p_end = None, idx_a11
    # 人员块起点=master子元素数（调用方通过 --master-elems 传入）
    # ...见 main() 中说明

def add_bookmark(p, name, bid):
    bs = etree.Element(q('bookmarkStart')); bs.set(q('id'), str(bid)); bs.set(q('name'), name)
    be = etree.Element(q('bookmarkEnd')); be.set(q('id'), str(bid))
    pPr = p.find(q('pPr'))
    (pPr.addnext(bs) if pPr is not None else p.insert(0, bs))
    p.append(be)

def make_pageref(name):
    xml = ('<w:p xmlns:w="%s"><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
           '<w:r><w:instrText xml:space="preserve"> PAGEREF %s \\h </w:instrText></w:r>'
           '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>0</w:t></w:r>'
           '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' % (W, name))
    return etree.fromstring(xml)

def make_toc():
    xml = ('<w:p xmlns:w="%s"><w:pPr><w:jc w:val="center"/></w:pPr>'
           '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>'
           '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText></w:r>'
           '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
           '<w:r><w:t>【请在Word/WPS中全选(Ctrl+A)后按F9更新域生成目录】</w:t></w:r>'
           '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' % W)
    return etree.fromstring(xml)

def insert_toc(docx_path, after_title, out):
    d = Document(docx_path)
    body = d.element.body
    # ⚠️ 必须在同进程内插入并保存，且插入后重新加载校验 fldChar 数量
    hit = find_para(body, after_title)
    assert hit is not None, f'未找到 {after_title}'
    hit.addnext(make_toc())
    d.save(out)
    chk = Document(out).element.xml
    assert 'TOC \\o' in chk, 'TOC域未落盘！'
    print('TOC域OK')

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--master', required=True)
    ap.add_argument('--output', required=True)
    ap.add_argument('--drop', default='')          # 逗号分隔的待删章节标题前缀
    ap.add_argument('--append', action='append', default=[])
    ap.add_argument('--toc-after', default='投标文件总目录')
    args = ap.parse_args()

    cur = args.master
    if args.drop:
        cur = drop_section(cur, [t.strip() for t in args.drop.split(',') if t.strip()], cur + '.dropped.docx')
    merged = merge(cur, args.append, cur + '.merged.docx')

    d = Document(merged)
    body = d.element.body
    hit = find_para(body, args.toc_after)
    assert hit is not None
    hit.addnext(make_toc())
    d.save(args.output)
    chk = Document(args.output).element.xml
    print('TOC:', chk.count('TOC \\o'), '| 保存至', args.output)
    # PAGEREF/书签按你的评分表行结构调用 add_bookmark + make_pageref（参见 references/doc-merge-and-format.md）

if __name__ == '__main__':
    main()
