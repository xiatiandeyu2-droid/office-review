#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""跑两套单测：Word（docx）与 Excel（xlsx）。"""
from __future__ import annotations

import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SUITES = [
    ('Word', os.path.join(HERE, 'docx', 'tests', 'run_tests.py')),
    ('Excel', os.path.join(HERE, 'xlsx', 'tests', 'run_tests.py')),
]


def main():
    failed = 0
    for name, script in SUITES:
        print('=' * 60)
        print('[%s] %s' % (name, script))
        print('=' * 60)
        rc = subprocess.call([sys.executable, script])
        if rc != 0:
            failed += 1
    print()
    if failed:
        print('%d 套测试未通过' % failed)
        return 1
    print('全部测试通过')
    return 0


if __name__ == '__main__':
    sys.exit(main())
