# -*- coding: utf-8 -*-
"""通用表格校验：不依赖固定模板，按列类型自动推断后检查。"""
import re
from datetime import date, datetime

import openpyxl
from openpyxl.utils import get_column_letter

CJK = re.compile('[\u4e00-\u9fff]')
FULLWIDTH = re.compile('[\uff10-\uff19\uff21-\uff3a\uff41-\uff5a]')
DATE_PATS = [
    (re.compile(r'^\d{4}-\d{2}-\d{2}$'), 'YYYY-MM-DD'),
    (re.compile(r'^\d{4}/\d{2}/\d{2}$'), 'YYYY/MM/DD'),
    (re.compile(r'^\d{4}/\d{1,2}/\d{1,2}$'), 'YYYY/M/D'),
    (re.compile(r'^\d{4}\.\d{1,2}\.\d{1,2}$'), 'YYYY.M.D'),
    (re.compile(r'^\d{8}$'), 'YYYYMMDD'),
    (re.compile(r'^\d{4}年\d{1,2}月\d{1,2}日$'), '中文日期'),
]
NUM_RE = re.compile(r'^-?\d+(\.\d+)?$')
PHONE_RE = re.compile(r'^1[3-9]\d{9}$')
EMAIL_RE = re.compile(r'^[\w.+-]+@[\w-]+(\.[\w-]+)+$')
ID_RE = re.compile(r'^\d{17}[\dXx]$')
MONEY_HINT = re.compile(r'[¥￥$]\s*|元$')
PERCENT_HINT = re.compile(r'%$')


def sval(v):
    return '' if v is None else str(v)


def date_kind(v):
    t = sval(v).strip()
    if not t:
        return None
    if isinstance(v, (datetime, date)):
        return 'DATE_OBJ'
    for pat, name in DATE_PATS:
        if pat.match(t):
            return name
    return None


def infer_type(vals):
    """根据样本值推断列类型。"""
    vals = [v for v in vals if sval(v).strip()]
    if not vals:
        return 'empty'
    n = len(vals)
    def ratio(fn):
        return sum(1 for v in vals if fn(v)) / float(n)
    if ratio(lambda v: bool(ID_RE.match(sval(v).strip()))) > 0.8:
        return 'idcard'
    if ratio(lambda v: bool(PHONE_RE.match(sval(v).strip()))) > 0.8:
        return 'phone'
    if ratio(lambda v: bool(EMAIL_RE.match(sval(v).strip()))) > 0.8:
        return 'email'
    if ratio(lambda v: date_kind(v) is not None) > 0.8:
        return 'date'
    if ratio(lambda v: isinstance(v, (int, float))) > 0.8:
        return 'number'
    if ratio(lambda v: bool(PERCENT_HINT.search(sval(v).strip()))) > 0.5:
        return 'percent'
    if ratio(lambda v: bool(MONEY_HINT.search(sval(v).strip()))) > 0.5:
        return 'money'
    if ratio(lambda v: bool(CJK.search(sval(v)))) > 0.5:
        return 'text'
    return 'mixed'


ERROR_VALUES = ('#REF!', '#DIV/0!', '#VALUE!', '#N/A', '#NAME?', '#NULL!', '#NUM!')


def check_generic(ws, add, sheet_name, head_row=None, max_scan=500):
    """通用检查。add(row, col, kind, cur, expect, sev) 由调用方提供。"""
    # 1) 找表头行：前 10 行里非空单元格最多的一行
    if head_row is None:
        best, best_n = 1, -1
        for r in range(1, min(ws.max_row, 10) + 1):
            n = sum(1 for c in range(1, ws.max_column + 1)
                    if sval(ws.cell(row=r, column=c).value).strip())
            if n > best_n:
                best, best_n = r, n
        head_row = best

    heads = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=head_row, column=c).value
        t = sval(v)
        if not t.strip():
            continue
        if t != t.strip():
            add(head_row, c, '表头有空格', t, '去掉首尾空格', 'warn')
        heads[c] = t.strip()

    # 2) 表头重复 / 空列
    seen = {}
    for c, h in heads.items():
        if h in seen:
            add(head_row, c, '表头重复', h, '与 %s 列表头相同' % get_column_letter(seen[h]), 'error')
        else:
            seen[h] = c
    empty_cols = [c for c in range(1, ws.max_column + 1) if c not in heads]
    for c in empty_cols:
        # 只有该列有数据才报
        has = any(sval(ws.cell(row=r, column=c).value).strip()
                  for r in range(head_row + 1, min(ws.max_row, head_row + max_scan) + 1))
        if has:
            add(head_row, c, '缺表头', '', '这一列有数据但没有列名', 'error')

    first = head_row + 1
    last = min(ws.max_row, first + max_scan - 1)

    # 3) 逐列推断类型 + 列内一致性
    col_types = {}
    for c in range(1, ws.max_column + 1):
        vals = [ws.cell(row=r, column=c).value for r in range(first, last + 1)]
        col_types[c] = infer_type(vals)

    for c in range(1, ws.max_column + 1):
        ctype = col_types[c]
        if ctype == 'empty':
            continue
        dates_seen = {}
        money_style, percent_style = set(), set()
        for r in range(first, last + 1):
            raw = ws.cell(row=r, column=c).value
            t = sval(raw)
            if not sval(t).strip():
                continue

            # 首尾/全角空格
            if t != t.strip() or '\u3000' in t:
                add(r, c, '含多余空格', t, '去掉首尾及全角空格', 'warn')
            # 公式错误值
            if t.strip() in ERROR_VALUES:
                add(r, c, '公式错误值', t.strip(), '公式没算出结果，需检查引用', 'error')
            # 全角数字/字母
            if FULLWIDTH.search(t):
                add(r, c, '全角字符', t, '数字/字母应用半角', 'warn')

            # 日期写法混用
            if ctype == 'date':
                dk = date_kind(raw)
                if dk:
                    dates_seen.setdefault(dk, []).append(r)
            # 数值列混文本
            if ctype == 'number':
                if isinstance(raw, str) and not NUM_RE.match(t.strip()):
                    add(r, c, '数值列含文本', t, '这一列应为数字', 'error')
            # 金额/百分比写法
            if ctype == 'money':
                if MONEY_HINT.search(t):
                    money_style.add('带符号')
                else:
                    money_style.add('纯数字')
            if ctype == 'percent':
                percent_style.add('带%' if PERCENT_HINT.search(t) else '小数')

        if ctype == 'date' and len(dates_seen) > 1:
            detail = '、'.join('%s %d 处' % (k, len(v)) for k, v in dates_seen.items())
            r0 = min(min(v) for v in dates_seen.values())
            add(r0, c, '日期写法不统一', detail, '同一列统一用 YYYY-MM-DD', 'warn')
        if ctype == 'money' and len(money_style) > 1:
            add(first, c, '金额写法不统一', '、'.join(sorted(money_style)), '统一带不带货币符号', 'warn')
        if ctype == 'percent' and len(percent_style) > 1:
            add(first, c, '百分比写法不统一', '、'.join(sorted(percent_style)), '统一用 95% 或 0.95', 'warn')

    # 4) 整行重复
    seen_rows = {}
    for r in range(first, last + 1):
        key = tuple(sval(ws.cell(row=r, column=c).value).strip()
                    for c in range(1, ws.max_column + 1))
        if not any(key):
            continue
        if key in seen_rows:
            add(r, 1, '整行重复', '', '与第 %d 行完全相同' % seen_rows[key], 'warn')
        else:
            seen_rows[key] = r

    # 5) 主键重复：列名像编号，且值不重复率高
    KEY_HINT = re.compile('(学号|工号|编号|身份证|序号|单号|账号|ID|id|No|no)')
    for c, h in heads.items():
        if not KEY_HINT.search(h):
            continue
        seen = {}
        dup = 0
        for r in range(first, last + 1):
            v = sval(ws.cell(row=r, column=c).value).strip()
            if not v:
                continue
            if v in seen:
                dup += 1
                if dup <= 20:
                    add(r, c, '主键重复', v, '与第 %d 行重复' % seen[v], 'error')
            else:
                seen[v] = r

    # 6) 断行：中间空行（提示可能漏填）
    blanks = []
    for r in range(first, last + 1):
        if not any(sval(ws.cell(row=r, column=c).value).strip()
                   for c in range(1, ws.max_column + 1)):
            blanks.append(r)
    if blanks and len(blanks) < (last - first + 1):
        add(blanks[0], 1, '中间有空行', '空行 %d 处' % len(blanks),
            '空行可能切断数据，建议删除', 'warn')

    # 7) 合并单元格（会影响排序/筛选）
    if ws.merged_cells.ranges:
        n = len(ws.merged_cells.ranges)
        first_m = str(list(ws.merged_cells.ranges)[0])
        add(head_row, 1, '存在合并单元格', '%d 处（如 %s）' % (n, first_m),
            '合并单元格会影响排序筛选，必要时取消', 'warn')

    # 7.5) 列内空格：整列大部分有值、只有少数空 → 可能是漏填
    OPTIONAL_WORDS = re.compile('(备注|说明|建议|描述|原因|意见|其它|其他)')
    for c, h in heads.items():
        if OPTIONAL_WORDS.search(h):
            continue
        filled = blank_rows = 0
        for r in range(first, last + 1):
            row_has = any(sval(ws.cell(row=r, column=k).value).strip()
                          for k in range(1, ws.max_column + 1))
            if not row_has:
                continue
            if sval(ws.cell(row=r, column=c).value).strip():
                filled += 1
            else:
                blank_rows += 1
                if blank_rows == 1:
                    first_blank = r
        if filled and blank_rows and blank_rows <= max(3, int(filled * 0.3)):
            add(first_blank, c, '该列有空单元格', '空 %d 处' % blank_rows,
                '这一列多数已填，这几格可能漏填', 'warn')

    # 8) 按列名识别语义，做针对性校验（不同类型表格都适用）
    SEM = [
        ('phone', re.compile('(手机|电话|联系方式|contact|tel)', re.I)),
        ('idcard', re.compile('(身份证|证件号)', re.I)),
        ('email', re.compile('(邮箱|电子邮件|email|mail)', re.I)),
        ('money', re.compile('(金额|工资|薪资|价格|单价|费用|收入|支出|合计|实发|应发|成本)', re.I)),
        ('qty', re.compile('(数量|库存|件数|个数|人数)', re.I)),
        ('score', re.compile('(评分|得分|成绩|分数|满意度)', re.I)),
        ('time', re.compile('(时间|时段)', re.I)),
    ]

    def sem_of(name):
        for key, pat in SEM:
            if pat.search(name):
                return key
        return None

    IDW = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
    IDC = '10X98765432'
    TIME_PAIR = re.compile(r'^(\d{1,2})[:：](\d{2})\s*[-~—到]\s*(\d{1,2})[:：](\d{2})$')
    TIME_ONE = re.compile(r'^\d{1,2}[:：]\d{2}$')

    for c, h in heads.items():
        kind = sem_of(h)
        if not kind:
            continue
        time_pats = set()
        for r in range(first, last + 1):
            raw = ws.cell(row=r, column=c).value
            t = sval(raw).strip()
            if not t:
                continue
            if kind == 'phone':
                core = re.sub(r'[\s\-()]', '', t)
                if not PHONE_RE.match(core):
                    add(r, c, '手机号格式', t, '11 位手机号，1 开头第二位 3-9', 'error')
            elif kind == 'idcard':
                up = t.upper()
                if not ID_RE.match(up):
                    add(r, c, '身份证位数不对', t, '应为 18 位', 'error')
                elif IDC[sum(int(up[i]) * IDW[i] for i in range(17)) % 11] != up[17]:
                    add(r, c, '身份证校验位错', t, '校验位不对，请核对', 'error')
            elif kind == 'email':
                if not EMAIL_RE.match(t):
                    add(r, c, '邮箱格式', t, '标准邮箱，@ 与 . 用半角', 'error')
            elif kind in ('money', 'qty', 'score'):
                if t.endswith('%'):
                    continue                      # 百分比列允许带 %
                cleaned = t
                for ch in (',', '，', '¥', '￥', '元'):
                    cleaned = cleaned.replace(ch, '')
                if not NUM_RE.match(cleaned):
                    add(r, c, '应为数字', t, '这一列是数值，不要带单位或符号', 'error')
            elif kind == 'time':
                m = TIME_PAIR.match(t)
                if m:
                    time_pats.add('零填充' if len(m.group(1)) == 2 else '不补零')
                elif TIME_ONE.match(t):
                    time_pats.add('单点时间')

        if kind == 'time' and len(time_pats) > 1:
            add(first, c, '时间写法不统一', '、'.join(sorted(time_pats)), '统一用 08:00-08:45', 'warn')

    return head_row, col_types
