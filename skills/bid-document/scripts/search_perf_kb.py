# -*- coding: utf-8 -*-
# 【配置区复用】在 kb_scan/*.json 知识库清单中按关键词检索业绩底稿：改 KEYWORDS 字典（项目名/委托方/地址词）。
"""在41个知识库清单中检索9项业绩相关的文件（底稿/合同/投标文件）"""
import json, os, re

KB_DIR = os.environ.get('BID_KB_DIR', os.path.join(os.getcwd(), 'kb_scan'))

KEYWORDS = {
    '1-成都提督街(南山分局)': ['提督街', '南山分局', '青羊', '832'],
    '2-惠州鹏基万林华府(建行惠州)': ['鹏基', '万林华府'],
    '3-惠州仲恺中韩产业园(恺晟)': ['中韩产业园', '恺晟'],
    '4-某大厦(某国资单位)': ['大厦'],
    '5-大鹏商业用地(浙商银行)': ['大鹏新区', '浙商银行'],
    '6-广州南沙M9(建行自贸区)': ['南沙'],
    '7-茂名住宅用地(茂名某项目)': ['茂名'],
    '8-粤电曲界风电': ['曲界', '粤电'],
    '9-中核华建债转股': ['中核华建', '债转股'],
}

results = {}
for fn in os.listdir(KB_DIR):
    if not fn.endswith('.json'):
        continue
    kb = fn[:-5]
    try:
        items = json.load(open(os.path.join(KB_DIR, fn)))
    except Exception:
        continue
    for it in items:
        if not isinstance(it, dict):
            continue
        title = it.get('title', '')
        for proj, kws in KEYWORDS.items():
            for kw in kws:
                if kw in title:
                    results.setdefault(proj, []).append(
                        (kb, title, it.get('media_id', ''), it.get('_path_folder', ''), it.get('media_type')))
                    break

for proj, hits in results.items():
    print('=' * 20, proj, f'({len(hits)}个)')
    for kb, title, mid, path, mt in sorted(hits, key=lambda x: x[1]):
        print(f'  [{kb}] {title} | {mid} | {path} | type{mt}')
