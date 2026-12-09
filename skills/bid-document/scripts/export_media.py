#!/usr/bin/env python3
"""从知识库导出并下载文件到本地。
用法：python3 export_media.py <media_id> <输出路径>
依赖环境变量 IMA_OPENAPI_CLIENTID / IMA_OPENAPI_APIKEY
"""
import sys, os, json, requests, subprocess

CLIENT = os.environ.get('IMA_OPENAPI_CLIENTID')
KEY = os.environ.get('IMA_OPENAPI_APIKEY')
H = {'ima-openapi-clientid': CLIENT, 'ima-openapi-apikey': KEY}

def export(mid, out):
    r = requests.post('https://ima.qq.com/openapi/wiki/v1/export_media_for_ima_sandbox',
                      headers=H, json={'media_id': mid}, timeout=60).json()
    info = (r.get('data', {}) or {}).get('media_content_url_info', {})
    url, hdrs = info.get('url'), info.get('headers') or {}
    if not url:
        print('EXPORT FAIL:', json.dumps(r, ensure_ascii=False)[:300])
        sys.exit(1)
    cmd = ['curl', '-s', '-L', '-o', out, url]
    for k, v in hdrs.items():
        cmd += ['-H', f'{k}: {v}']
    subprocess.run(cmd, timeout=600, capture_output=True)
    print(out, os.path.getsize(out), 'bytes')

if __name__ == '__main__':
    export(sys.argv[1], sys.argv[2])
