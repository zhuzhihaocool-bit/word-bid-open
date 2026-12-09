#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""批量上传复用底稿到指定知识库（投标项目收尾归档用）。

用法:
  python3 kb_batch_upload.py --kb-id <knowledge_base_id> --src-dir /path/to/_reusable \
      [--folder-doc folder_xxx] [--folder-md folder_xxx] \
      [--folder-py folder_xxx] [--folder-json folder_xxx] [--dry-run]

分类规则（未指定对应folder_id时该类跳过）:
  docx/xlsx/zip类成果 → --folder-doc
  md                  → --folder-md
  py（转md后）        → --folder-py
  json（转md后）      → --folder-json

依赖: ima-knowledge 技能的 upload_file.py；优先通过环境变量 `IMA_KNOWLEDGE_SCRIPTS` 指定其脚本目录。
不可直传类型自动按SOP转换：py/json → 头部加标记行的 .md；zip → 跳过并提示改用内容清单。
失败清单写入 <src-dir>/upload_failed.txt。API限速0.35s，失败重试2次。
"""
import argparse, os, sys, tempfile, time

knowledge_scripts = os.environ.get('IMA_KNOWLEDGE_SCRIPTS')
if knowledge_scripts:
    sys.path.insert(0, knowledge_scripts)
from upload_file import upload_file_to_knowledge_base

PY_MARK = "# [tool-script, packaged for reuse]\n"
JSON_MARK = "# [kb-inventory snapshot; data not natural markdown offline]\n"


def convert_py(src: str, out_dir: str) -> str:
    """py→md：头两行替换为标记（防#注释被markdown渲染成标题堆）"""
    with open(src, encoding='utf-8', errors='replace') as f:
        lines = f.readlines()
    body = lines[2:] if len(lines) >= 2 else []
    base = os.path.splitext(os.path.basename(src))[0]
    dst = os.path.join(out_dir, f"tool_{base}.md")
    with open(dst, 'w', encoding='utf-8') as f:
        f.write(PY_MARK + ''.join(body))
    return dst


def convert_json(src: str, out_dir: str) -> str:
    """json→md：行首插标记（不包装代码块，保证全文可检索）"""
    base = os.path.splitext(os.path.basename(src))[0]
    dst = os.path.join(out_dir, f"{base}.md")
    with open(src, encoding='utf-8', errors='replace') as f, \
         open(dst, 'w', encoding='utf-8') as out:
        out.write(JSON_MARK)
        out.write(f.read())
    return dst


def upload_with_retry(path, kb_id, folder_id, tag, max_retry=2):
    for attempt in range(1, max_retry + 1):
        try:
            if upload_file_to_knowledge_base(path, kb_id, None, folder_id):
                print(f"[OK] {tag}: {os.path.basename(path)}", flush=True)
                return True
        except Exception as e:
            msg = str(e)
            if 'is_repeated' in msg or 'NOT_FOUND' in msg:
                print(f"[FAIL-FATAL] {tag}: {os.path.basename(path)} -> {msg[:160]}", flush=True)
                return False
            print(f"[RETRY{attempt}] {tag}: {os.path.basename(path)} -> {msg[:160]}", flush=True)
            time.sleep(1.5 * attempt)
    print(f"[FAIL] {tag}: {os.path.basename(path)}", flush=True)
    return False


def run_group(files, folder_id, tag, failed):
    ok = 0
    for f in files:
        if upload_with_retry(f, KB_ID, folder_id, tag):
            ok += 1
        else:
            failed.append(os.path.basename(f))
        time.sleep(0.4)
    print(f"--- 组[{tag}] 成功{ok}/{len(files)}", flush=True)


KB_ID = None


def main():
    global KB_ID
    ap = argparse.ArgumentParser()
    ap.add_argument('--kb-id', required=True)
    ap.add_argument('--src-dir', required=True)
    ap.add_argument('--folder-doc'); ap.add_argument('--folder-md')
    ap.add_argument('--folder-py');  ap.add_argument('--folder-json')
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()
    KB_ID = args.kb_id
    root = os.path.abspath(args.src_dir)

    docs = sorted(os.path.join(root, f) for f in os.listdir(root)
                  if os.path.isfile(os.path.join(root, f))
                  and f.lower().endswith(('.docx', '.xlsx', '.pptx', '.pdf'))
                  and not f.endswith('.bak.tmp'))
    mds = sorted(os.path.join(root, f) for f in os.listdir(root)
                 if os.path.isfile(os.path.join(root, f)) and f.lower().endswith(('.md',)))
    py_dir = os.path.join(root, '脚本')
    pys = sorted(os.path.join(py_dir, f) for f in os.listdir(py_dir)
                 if f.endswith('.py')) if os.path.isdir(py_dir) else []
    json_dir = os.path.join(root, '知识库清盘47KB')
    jsons = sorted(os.path.join(json_dir, f) for f in os.listdir(json_dir)
                   if f.endswith('.json')) if os.path.isdir(json_dir) else []

    print(f"计划: 文档{len(docs)} md{len(mds)} py{len(pys)} json{len(jsons)}", flush=True)
    if args.dry_run:
        return

    failed = []
    with tempfile.TemporaryDirectory() as tmp:
        py_mds = [convert_py(f, tmp) for f in pys]
        json_mds = [convert_json(f, tmp) for f in jsons]
        if args.folder_doc: run_group(docs, args.folder_doc, 'doc', failed)
        if args.folder_md:  run_group(mds, args.folder_md, 'md', failed)
        if args.folder_py:  run_group(py_mds, args.folder_py, 'py', failed)
        if args.folder_json: run_group(json_mds, args.folder_json, 'json', failed)

    print(f"=== 完成: 失败{len(failed)} ===", flush=True)
    if failed:
        out = os.path.join(root, 'upload_failed.txt')
        with open(out, 'w') as fp:
            fp.write('\n'.join(failed))
        print("失败清单已写入", out, flush=True)


if __name__ == '__main__':
    main()
