#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
投标文件版本副本清理工具

用途：扫描项目目录下的过程副本，按白名单安全清理，避免误删正式文件。

用法：
    # 1. 先 dry-run（必做）
    python prune_bid_copies.py --project "D:\\工作\\某某评估\\投标\\某项目" --dry-run

    # 2. 确认清单后实删
    python prune_bid_copies.py --project "D:\\工作\\某某评估\\投标\\某项目" --apply

    # 3. 批量扫描整个投标目录，只报告不删
    python prune_bid_copies.py --scan-root "D:\\工作\\某某评估\\投标" --dry-run

安全机制：
    - 白名单：正副本 / 副本-仅封面 / 营业执照副本 等正式文件永不删除
    - 定稿门槛：项目根目录无（定稿）文件时，拒绝实删
    - 默认 dry-run，必须显式 --apply 才真删
"""

import argparse
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

WHITELIST_PATTERNS = [
    r'正副本',
    r'副本-仅封面',
    r'营业执照副本',
    r'资质证书副本',
    r'税务登记证副本',
]

COPY_PATTERNS = [
    r'_backup',
    r'_rollback',
    r'_before_',
    r'before_',
    r'backup_before',
    r'改.{0,6}前',
    r'定稿_',
    r'_cp_',
    r'备份',
    r'v\d+_backup',
    r'work_backup',
]

FINAL_PATTERNS = [
    r'（定稿）',
    r'\(定稿\)',
]

DIRS_TO_PURGE = [
    'backup',
    '04-备份',
    'analysis',
]

DOC_EXTS = {'.docx', '.doc', '.pdf', '.xlsx', '.xls', '.zip', '.pptx', '.ppt'}


def is_whitelisted(name):
    for pat in WHITELIST_PATTERNS:
        if re.search(pat, name):
            return True
    return False


def is_final(name):
    for pat in FINAL_PATTERNS:
        if re.search(pat, name):
            return True
    return False


def is_copy(name):
    if is_whitelisted(name) or is_final(name):
        return False
    for pat in COPY_PATTERNS:
        if re.search(pat, name, re.IGNORECASE):
            return True
    return False


def find_final_doc(project_root):
    finals = []
    if not project_root.exists():
        return finals
    for f in project_root.iterdir():
        if not f.is_file():
            continue
        if f.name.startswith('~$'):      # Word 临时文件不算定稿
            continue
        if f.suffix.lower() in DOC_EXTS and is_final(f.name):
            finals.append(f)
    return finals


def scan_project(project_root, verbose=False):
    result = {
        'project': str(project_root),
        'finals': [],
        'copies': [],
        'purge_dirs': [],
        'warnings': [],
    }

    if not project_root.exists():
        result['warnings'].append('项目目录不存在: %s' % project_root)
        return result

    result['finals'] = find_final_doc(project_root)

    for root, dirs, files in os.walk(project_root):
        root_path = Path(root)

        for d in list(dirs):
            if d in DIRS_TO_PURGE:
                target = root_path / d
                size = sum(f.stat().st_size for f in target.rglob('*') if f.is_file())
                count = sum(1 for f in target.rglob('*') if f.is_file())
                result['purge_dirs'].append({
                    'path': target,
                    'size': size,
                    'count': count,
                })
                dirs.remove(d)
                continue

        for fn in files:
            fp = root_path / fn
            if fp.suffix.lower() not in DOC_EXTS:
                continue
            if fn.startswith('~$'):
                continue
            if is_copy(fn):
                try:
                    size = fp.stat().st_size
                    mt = datetime.fromtimestamp(fp.stat().st_mtime)
                except OSError:
                    size = 0
                    mt = datetime.now()
                result['copies'].append({
                    'path': fp,
                    'size': size,
                    'mtime': mt,
                })

    return result


def format_size(size):
    if size >= 1024 ** 3:
        return '%.2f GB' % (size / 1024 ** 3)
    if size >= 1024 ** 2:
        return '%.1f MB' % (size / 1024 ** 2)
    return '%.0f KB' % (size / 1024)


def print_report(result, verbose=False):
    print('=' * 72)
    print('项目: %s' % result['project'])
    print('=' * 72)

    if result['finals']:
        print('\n[定稿] 找到 %d 个:' % len(result['finals']))
        for f in result['finals']:
            print('    %10s  %s' % (format_size(f.stat().st_size), f.name))
    else:
        print('\n[警告] 项目根目录未找到（定稿）文件！')
        print('       实删将被拒绝，请先补定稿。')

    if result['purge_dirs']:
        print('\n[整体清理目录] %d 个:' % len(result['purge_dirs']))
        total = 0
        for d in result['purge_dirs']:
            try:
                rel = d['path'].relative_to(Path(result['project']))
            except ValueError:
                rel = d['path']
            print('    %10s  %5d 个文件  %s' % (format_size(d['size']), d['count'], rel))
            total += d['size']
        print('    小计: %s' % format_size(total))

    if result['copies']:
        print('\n[散落副本] %d 个:' % len(result['copies']))
        sorted_copies = sorted(result['copies'], key=lambda x: -x['size'])
        show = sorted_copies if verbose else sorted_copies[:20]
        for c in show:
            try:
                rel = c['path'].relative_to(Path(result['project']))
            except ValueError:
                rel = c['path']
            print('    %10s  %s  %s' % (format_size(c['size']), c['mtime'].strftime('%m-%d'), rel))
        if not verbose and len(sorted_copies) > 20:
            print('    ... 还有 %d 个（用 --verbose 查看全部）' % (len(sorted_copies) - 20))
        total = sum(c['size'] for c in result['copies'])
        print('    小计: %s' % format_size(total))

    if result['warnings']:
        print('\n[警告]')
        for w in result['warnings']:
            print('    %s' % w)

    print()


def do_purge(result, dry_run=True):
    if not result['finals']:
        print('[拒绝] %s: 无定稿文件，跳过实删' % result['project'])
        return 0, 0, 0

    deleted = 0
    freed = 0
    failed = 0

    for d in result['purge_dirs']:
        if dry_run:
            print('  [DRY] 将删除目录: %s' % d['path'])
            freed += d['size']
            deleted += d['count']
        else:
            try:
                shutil.rmtree(str(d['path']))
                print('  [OK]  已删目录: %s' % d['path'])
                freed += d['size']
                deleted += d['count']
            except Exception as e:
                print('  [FAIL] %s: %s' % (d['path'], e))
                failed += 1

    for c in result['copies']:
        if dry_run:
            freed += c['size']
            deleted += 1
        else:
            try:
                os.chmod(str(c['path']), 0o666)
                c['path'].unlink()
                freed += c['size']
                deleted += 1
            except Exception as e:
                print('  [FAIL] %s: %s' % (c['path'], e))
                failed += 1

    return deleted, freed, failed


def main():
    parser = argparse.ArgumentParser(description='投标文件版本副本清理工具')
    parser.add_argument('--project', help='单个项目目录')
    parser.add_argument('--scan-root', help='批量扫描根目录（只报告）')
    parser.add_argument('--dry-run', action='store_true', default=True,
                        help='只报告不删除（默认）')
    parser.add_argument('--apply', action='store_true',
                        help='实际删除（必须显式指定）')
    parser.add_argument('--verbose', '-v', action='store_true',
                        help='显示全部文件')
    args = parser.parse_args()

    if not args.project and not args.scan_root:
        parser.error('必须指定 --project 或 --scan-root')

    dry_run = not args.apply

    if dry_run:
        print('\n*** DRY-RUN 模式：只报告，不删除 ***\n')

    results = []

    if args.project:
        results.append(scan_project(Path(args.project), args.verbose))

    if args.scan_root:
        root = Path(args.scan_root)
        if not root.exists():
            print('根目录不存在: %s' % root)
            sys.exit(1)
        for item in sorted(root.iterdir()):
            if item.is_dir() and not item.name.startswith('.'):
                results.append(scan_project(item, args.verbose))

    grand_total = 0
    for r in results:
        print_report(r, args.verbose)
        grand_total += sum(d['size'] for d in r['purge_dirs'])
        grand_total += sum(c['size'] for c in r['copies'])

    print('=' * 72)
    print('总计可释放: %s' % format_size(grand_total))
    print('=' * 72)

    if not dry_run:
        print('\n开始清理...\n')
        total_del = total_freed = total_fail = 0
        for r in results:
            d, f, fail = do_purge(r, dry_run=False)
            total_del += d
            total_freed += f
            total_fail += fail
        print('\n完成: 删除 %d 项，释放 %s，失败 %d' % (total_del, format_size(total_freed), total_fail))
        print('\n[提醒] 请清空回收站，否则空间不会真正释放。')


if __name__ == '__main__':
    main()
