#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""回归测试：生成样例 → 跑检查 → 断言典型问题能被抓到。"""
import io
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import check_docx as CD
import make_fixtures

def _force_utf8_stdio():
    """Windows 上 stdout 默认是 cp1252/cp936，打印中文会崩，这里强制 UTF-8。"""
    for name in ("stdout", "stderr"):
        stream = getattr(sys, name, None)
        if stream is None:
            continue
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
            continue
        except Exception:
            pass
        try:
            setattr(sys, name, io.TextIOWrapper(
                stream.buffer, encoding="utf-8", errors="replace", line_buffering=True))
        except Exception:
            pass


_force_utf8_stdio()


CASES = [
    ('ok_notice.docx', 'placeholders', 'pass'),
    ('ok_notice.docx', 'dates', 'pass'),
    ('ok_notice.docx', 'marks', 'pass'),
    ('bad_placeholder.docx', 'placeholders', 'fail'),
    ('bad_marks.docx', 'marks', 'fail'),
    ('bad_dates.docx', 'dates', 'fail'),
    ('mixed_layout.docx', 'layout', 'warn'),
]


def status_of(rep, key):
    for r in rep['results']:
        if r['key'] == key:
            return r['status']
    return 'missing'


def main():
    fixtures = os.path.join(HERE, 'fixtures')
    names = [c[0] for c in CASES]
    if not all(os.path.exists(os.path.join(fixtures, n)) for n in names):
        make_fixtures.main()      # 只在缺失时重建，避免每次改动二进制
    ok = 0
    bad = []
    for name, key, want in CASES:
        path = os.path.join(fixtures, name)
        rep = CD.review(path, [], locate=False)
        got = status_of(rep, key)
        good = (got == want)
        if good:
            ok += 1
        else:
            bad.append('%s / %s：期望 %s，实际 %s' % (name, key, want, got))
        print('%s %-22s %-12s %s' % ('[OK]' if good else '[X]', name, key, got))
    print('')
    print('通过 %d/%d' % (ok, len(CASES)))
    for b in bad:
        print('  失败：' + b)
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(main())
