# -*- coding: utf-8 -*-
# 【通用】docx结构解析：按文档序输出段落文本+图片media文件名，用于定位证书/材料位置。无需改配置。
"""解析证书docx：按文档顺序输出 段落文本 + 图片(media文件名)，用于定位人员材料"""
import zipfile, sys
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
V = '{urn:schemas-microsoft-com:vml}'


def parse(fn):
    z = zipfile.ZipFile(fn)
    # rels
    relmap = {}
    try:
        rels = ET.fromstring(z.read('word/_rels/document.xml.rels'))
        for r in rels:
            relmap[r.get('Id')] = r.get('Target').split('/')[-1]
    except KeyError:
        pass
    doc = ET.fromstring(z.read('word/document.xml'))
    body = doc.find(W + 'body')
    out = []
    for p in body.iter(W + 'p'):
        texts = []
        for t in p.iter(W + 't'):
            if t.text:
                texts.append(t.text)
        imgs = []
        for blip in p.iter(A + 'blip'):
            rid = blip.get(R + 'embed')
            imgs.append(relmap.get(rid, rid))
        for im in p.iter(V + 'imagedata'):
            rid = im.get(R + 'id')
            imgs.append(relmap.get(rid, rid))
        txt = ''.join(texts).strip()
        if txt or imgs:
            out.append((txt, imgs))
    return out


if __name__ == '__main__':
    fn = sys.argv[1]
    res = parse(fn)
    for i, (txt, imgs) in enumerate(res):
        line = f'[{i:04d}] {txt}'
        if imgs:
            line += '   <<IMG: ' + ','.join(imgs) + '>>'
        print(line)
