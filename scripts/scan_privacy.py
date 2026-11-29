#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""提交前隐私扫描：仓库里不该出现真实身份证 / 手机 / 邮箱 / 住址。

合成数据（tests/fixtures、make_*.py、run_tests.py）自动放行。
"""
from __future__ import annotations

import argparse
import os
import re
import sys

PATTERNS = [
    ('身份证号', re.compile(r'(?<!\d)\d{17}[\dXx](?!\d)')),
    ('手机号', re.compile(r'(?<!\d)1[3-9]\d{9}(?!\d)')),
    ('真实邮箱', re.compile(r'[\w.+-]+@(qq|163|126|sina|sohu|gmail|outlook|foxmail)\.com', re.I)),
    ('中文住址', re.compile(r'[\u4e00-\u9fff]{2,8}省[\u4e00-\u9fff]{2,8}市[\u4e00-\u9fff]{2,8}(区|县)')),
    ('QQ号', re.compile(r'(?<!\d)\d{6,11}(?!\d)')),
]

SAFE_PATTERNS = [
    re.compile(r'^110101\d{10,12}[\dXx]?$'),
    re.compile(r'^2427109\d{2}$'),
    re.compile(r'^1(38|39)001(38|39)00\d$'),
    re.compile(r'^1234567\d{2}$'),
    re.compile(r'^(19|20)\d{6}$'),
    re.compile(r'^1[3-9]\d{9}$'),
    re.compile(r'^1[3-9]\d{8}$'),   # 故意写错的 10 位手机（测试样例）
    re.compile(r'^\d{6,8}$'),
    re.compile(r'^[０-９]{6,}$'),
    re.compile(r'^0\d{7,}$'),
    re.compile(r'@example\.com$'),
]

SAFE_SUFFIXES = (
    'tests/make_fixtures.py',
    'tests/make_extra_fixtures.py',
    'tests/run_tests.py',
)
SKIP_DIRS = {'__pycache__', '.git', '.venv', 'venv', 'backup', 'fixtures'}
SKIP_EXT = {'.pyc', '.png', '.jpg', '.jpeg', '.gif', '.zip', '.ico', '.ttf', '.ttc'}


def is_safe(val):
    return any(p.search(val) for p in SAFE_PATTERNS)


def iter_files(root):
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIRS]
        for fn in filenames:
            if os.path.splitext(fn)[1].lower() in SKIP_EXT:
                continue
            yield os.path.join(dirpath, fn)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--path', default='.')
    args = ap.parse_args()
    root = os.path.abspath(args.path)
    hits = []
    for f in iter_files(root):
        rel = os.path.relpath(f, root).replace('\\', '/')
        if rel.endswith(SAFE_SUFFIXES):
            continue
        try:
            text = open(f, 'r', encoding='utf-8', errors='ignore').read()
        except Exception:
            continue
        for lineno, line in enumerate(text.splitlines(), 1):
            if '××' in line or 'xx' in line.lower():
                continue
            for name, pat in PATTERNS:
                for m in pat.finditer(line):
                    val = m.group(0)
                    if is_safe(val):
                        continue
                    hits.append((rel, lineno, name, val))
    if hits:
        print('发现 %d 处疑似真实个人信息，禁止提交：' % len(hits))
        for rel, ln, name, val in hits[:30]:
            print('  %s:%s  [%s]  %s' % (rel, ln, name, val[:32]))
        return 1
    print('扫描通过：未发现真实身份证 / 手机 / 邮箱 / 住址')
    return 0


if __name__ == '__main__':
    sys.exit(main())
