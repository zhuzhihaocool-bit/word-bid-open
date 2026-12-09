# -*- coding: utf-8 -*-
# 【配置区复用】批量下载社保证明+OCR分类人员材料：改 TARGET 名单与 media_id 清单。
"""下载9人社保证明图片 + OCR分类所有人员材料"""
import json, subprocess, os

TARGET = ['某某','王五','胡厚荣','某某','某某','莫琼','俞媚','卞婧嬏','张三']
PROJECT_DIR = os.environ.get('BID_PROJECT_DIR', os.path.join(os.getcwd(), 'bid_project'))
OUT = os.path.join(PROJECT_DIR, 'personnel_material')


def export(media_id):
    r = subprocess.run(['curl','-s','-X','POST',
        'https://ima.qq.com/openapi/wiki/v1/export_media_for_ima_sandbox',
        '-H', f'ima-openapi-clientid: {os.environ["IMA_OPENAPI_CLIENTID"]}',
        '-H', f'ima-openapi-apikey: {os.environ["IMA_OPENAPI_APIKEY"]}',
        '-H','Content-Type: application/json',
        '-d', json.dumps({'media_id':media_id})], capture_output=True, text=True)
    d = json.loads(r.stdout)
    return d['data']['media_content_url_info'] if d.get('code')==0 else None


items = json.load(open('jgp_list.json'))
m = {i['title'].replace('0000.jpg',''): i['media_id'] for i in items}
for name in TARGET:
    mid = m[name]
    dst = os.path.join(OUT, name, '社会保险个人缴费明细')
    os.makedirs(dst, exist_ok=True)
    info = export(mid)
    path = os.path.join(dst, '01.jpg')
    cmd = ['curl','-s','-L','-o',path,info['url']]
    for k,v in (info.get('headers') or {}).items():
        cmd += ['-H', f'{k}: {v}']
    subprocess.run(cmd, check=True)
    print(f'{name} 社保 {os.path.getsize(path)//1024}KB')
print('DONE')
