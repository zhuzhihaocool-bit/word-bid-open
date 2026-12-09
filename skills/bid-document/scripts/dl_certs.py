# -*- coding: utf-8 -*-
# 【配置区复用】按 media_id 清单批量下载证书文件：改下载清单（media_id+文件名）。依赖环境变量 IMA_OPENAPI_CLIENTID/APIKEY。
"""下载两份最新证书文件"""
import json, subprocess, os

PROJECT_DIR = os.environ.get('BID_PROJECT_DIR', os.path.join(os.getcwd(), 'bid_project'))
OUT = os.path.join(PROJECT_DIR, 'cert_docs')
os.makedirs(OUT, exist_ok=True)


def download(media_id, filename):
    r = subprocess.run(['curl', '-s', '-X', 'POST',
                        'https://ima.qq.com/openapi/wiki/v1/export_media_for_ima_sandbox',
                        '-H', f'ima-openapi-clientid: {os.environ["IMA_OPENAPI_CLIENTID"]}',
                        '-H', f'ima-openapi-apikey: {os.environ["IMA_OPENAPI_APIKEY"]}',
                        '-H', 'Content-Type: application/json',
                        '-d', json.dumps({'media_id': media_id})],
                       capture_output=True, text=True)
    d = json.loads(r.stdout)
    if d.get('code') != 0:
        print(f'  ✗ {filename}: {d.get("msg")}')
        return False
    info = d['data']['media_content_url_info']
    path = os.path.join(OUT, filename)
    cmd = ['curl', '-s', '-L', '-o', path, info['url']]
    for k, v in (info.get('headers') or {}).items():
        cmd += ['-H', f'{k}: {v}']
    subprocess.run(cmd, check=True)
    print(f'  ✓ {filename} ({os.path.getsize(path)//1024} KB)')
    return True


FILES = {
    '估价师71人.docx': 'word_ff28fce07027f4c5fa315846b8372ec1_3256ca6486e23642d26c0fdf9805f4fa7506XXXXXXXX9223',
    '评估师73人.docx': 'word_ff28fce07027f4c5fa315846b8372ec1_8295b66a143b9ac6cd77b07547bce7027XXXXXXXXXXX9223',
}
for fn, mid in FILES.items():
    download(mid, fn)
