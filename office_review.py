#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""office-review 统一入口：把子命令转给 docx / xlsx 两个工具。"""
from __future__ import annotations

import io
import os
import subprocess
import sys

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


HERE = os.path.dirname(os.path.abspath(__file__))

ROUTES = {
    'docx-check': os.path.join(HERE, 'docx', 'check_docx.py'),
    'docx-format': os.path.join(HERE, 'docx', 'format_docx.py'),
    'docx-gui': os.path.join(HERE, 'docx', 'gui_server.py'),
    'xlsx-check': os.path.join(HERE, 'xlsx', 'check_xlsx.py'),
}

USAGE = """office-review <子命令> [参数…]

子命令：
  docx-check    校验 Word：占位符/姓名/字体/版式/字数/日期/标点
  docx-format   按模板改 Word 格式（不改文字）
  docx-gui      打开本地网页界面
  xlsx-check    校验 Excel：逐格检查 + 自动修正 + 合并 + 清单

示例：
  office-review docx-check 文稿.docx
  office-review xlsx-check 表.xlsx --fix 修正版.xlsx --people 清单.xlsx
"""


def main():
    if len(sys.argv) < 2 or sys.argv[1] in ("-h", "--help", "help"):
        print(USAGE)
        return 0
    cmd = sys.argv[1]
    if cmd not in ROUTES:
        print('未知子命令: %s\n' % cmd)
        print(USAGE)
        return 2
    return subprocess.call([sys.executable, ROUTES[cmd]] + sys.argv[2:])


if __name__ == '__main__':
    sys.exit(main())
