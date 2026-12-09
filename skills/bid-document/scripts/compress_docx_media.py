#!/usr/bin/env python3
"""压缩 docx 内嵌图片，绕过知识库上传100MiB限制。
用法：python3 compress_docx_media.py <输入.docx> <输出.docx> [--quality 82] [--maxpx 1600]
做法：解包 → word/media 中 JPEG 重编码(q82)+超长边缩放 → 重打包 → 校验。
PNG 不动（避免透明度/文字发糊）。实测 104MB→68.8MB。
"""
import sys, os, argparse, subprocess, tempfile, shutil
from PIL import Image

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src'); ap.add_argument('dst')
    ap.add_argument('--quality', type=int, default=82)
    ap.add_argument('--maxpx', type=int, default=1600)
    args = ap.parse_args()

    tmp = tempfile.mkdtemp()
    subprocess.run(['unzip', '-o', '-q', args.src, '-d', tmp], check=True)
    media = os.path.join(tmp, 'word', 'media')
    if not os.path.isdir(media):
        print('无 media 目录，直接复制'); shutil.copy(args.src, args.dst); return

    saved = 0; done = 0
    for f in sorted(os.listdir(media)):
        ext = f.rsplit('.', 1)[-1].lower()
        if ext not in ('jpeg', 'jpg'):
            continue
        p = os.path.join(media, f)
        s = os.path.getsize(p)
        try:
            im = Image.open(p)
            if im.mode != 'RGB':
                im = im.convert('RGB')
            w, h = im.size
            if max(w, h) > args.maxpx:
                r = args.maxpx / max(w, h)
                im = im.resize((max(1, int(w*r)), max(1, int(h*r))), Image.LANCZOS)
            buf = __import__('io').BytesIO()
            im.save(buf, 'JPEG', quality=args.quality, optimize=True)
            nb = buf.getvalue()
            if len(nb) < s:
                open(p, 'wb').write(nb)
                saved += s - len(nb); done += 1
        except Exception as e:
            print('SKIP', f, e)
    print(f'压缩{done}张，省{saved/1048576:.1f}MB')

    # 重打包
    if os.path.exists(args.dst):
        os.remove(args.dst)
    base = os.path.dirname(tmp)
    subprocess.run(['zip', '-q', '-9', '-r', '-X', os.path.abspath(args.dst),
                    '[Content_Types].xml', '_rels', 'docProps', 'word', 'customXml'],
                   cwd=tmp, capture_output=True)
    # 校验
    import zipfile
    z = zipfile.ZipFile(args.dst)
    assert z.testzip() is None, 'zip损坏'
    from docx import Document
    Document(args.dst)
    print(f'OK {args.dst} {os.path.getsize(args.dst)/1048576:.1f}MB (原 {os.path.getsize(args.src)/1048576:.1f}MB)')
    shutil.rmtree(tmp)

if __name__ == '__main__':
    main()
