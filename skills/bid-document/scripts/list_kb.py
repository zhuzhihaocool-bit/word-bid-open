#!/usr/bin/env python3
"""递归列出目标知识库全部文件清单，保存JSON（含folder路径）。
用法：python3 list_kb.py <knowledge_base_id> <输出.json>
"""
import sys, os, json, time, requests

CLIENT = os.environ.get('IMA_OPENAPI_CLIENTID')
KEY = os.environ.get('IMA_OPENAPI_APIKEY')
assert CLIENT and KEY, '需设置环境变量 IMA_OPENAPI_CLIENTID / IMA_OPENAPI_APIKEY'
H = {'ima-openapi-clientid': CLIENT, 'ima-openapi-apikey': KEY, 'Content-Type': 'application/json'}
URL = 'https://ima.qq.com/openapi/wiki/v1/get_knowledge_list'

def list_folder(kb, folder_id=''):
    items, cursor = [], ''
    for _ in range(40):
        body = {'cursor': cursor, 'limit': 50, 'knowledge_base_id': kb}
        if folder_id:
            body['folder_id'] = folder_id
        for attempt in range(3):
            try:
                r = requests.post(URL, headers=H, json=body, timeout=30).json()
                break
            except Exception:
                time.sleep(1)
        d = r.get('data', {}) or {}
        items += d.get('knowledge_list', []) or []
        if d.get('is_end', True):
            break
        cursor = d.get('next_cursor', '')
        if not cursor:
            break
        time.sleep(0.35)
    return items

def main():
    kb, out = sys.argv[1], sys.argv[2]
    all_items, queue, seen = [], [''], set()
    while queue:
        fid = queue.pop(0)
        for it in list_folder(kb, fid):
            it['_folder'] = fid
            all_items.append(it)
            if it.get('media_type') == 99:
                mid = it.get('media_id', '')
                if mid and mid not in seen:
                    seen.add(mid)
                    queue.append(mid)
        time.sleep(0.35)
    json.dump(all_items, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'TOTAL {len(all_items)} -> {out}')

if __name__ == '__main__':
    main()
