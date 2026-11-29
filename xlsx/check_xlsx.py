# -*- coding: utf-8 -*-
"""xlsx-review —— 学生信息表（及同类表格）逐单元格校验。

用法：
  python check_xlsx.py 表.xlsx
  python check_xlsx.py 表1.xlsx 表2.xlsx --summary 汇总.md
  python check_xlsx.py 表.xlsx --md 报告.md --mark 标红版.xlsx --json out.json
  python check_xlsx.py 表.xlsx -p profiles/学生信息.json
"""

from __future__ import annotations

__version__ = '0.1.0'

import argparse
import calendar
import io
import json
import os
import re
import sys
import zipfile
from datetime import date

def _force_utf8():
    """只在当前 stdout 不是 utf-8 时才包装，避免重复包装导致关闭。"""
    try:
        enc = (getattr(sys.stdout, 'encoding', '') or '').lower().replace('-', '')
        if enc == 'utf8':
            return
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
    except Exception:
        pass


_force_utf8()

import openpyxl
from openpyxl.styles import PatternFill, Font

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import generic as G
import fixer as FX
import addr as AD
import cross_checks as CC
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
CJK = '[\u4e00-\u9fff]'

# 纯格式类问题：能自动改的直接改，不进人工清单
# 对外清单只给"问题 + 怎么办"，不回显用户填的内容（隐私）
KIND_ADVICE = {
    '必填未填': '请补填',
    '地址没写到门牌号': '请补到「××路××号××室」',
    '地址过短': '请补全到门牌号',
    '层级不全': '请补到「省/市/区」三级',
    '不在字典范围': '请按模板允许的取值填写',
    '邮箱格式': '请填有效邮箱，如 123456@example.com',
    'QQ号格式': '只填 QQ 号码，如 12345678',
    '身份证有误': '请核对身份证号（18 位、末位可能是大写 X）',
    '与身份证不一致': '请与身份证核对后统一',
    '与户口地不同': '请确认生源地与户口所在地是否一致',
    '重复': '请核对是否与同学号/同身份证重复',
    '手机号格式': '请填 11 位手机号',
    '学制格式': '请填数字（本科为 4）',
    '姓名格式': '请填真实姓名（汉字 2-5 个）',
    '应留空': '没有就留空，不要写「无」',
    '日期有误': '请按「年-月-日」填写，月日补零',
    '末位 X 应大写': '末位 X 请大写',
    '时间写法不统一': '请统一写法',
}


FORMAT_KINDS = {'用空格', '含多余空格', '表头有空格', '全角字符',
                '日期写法不统一', '时间写法不统一', '金额写法不统一', '百分比写法不统一'}

FILL_ERR = PatternFill('solid', fgColor='FFC7CE')
FILL_WARN = PatternFill('solid', fgColor='FFEB9C')
FONT_ERR = Font(color='9C0006')
FONT_WARN = Font(color='9C6500')


def load_json(p):
    with open(p, encoding='utf-8') as fh:
        return json.load(fh)


def load_rules(path=None):
    return load_json(path or os.path.join(HERE, 'rules.json'))


def load_profile(path=None):
    if path in (None, 'auto', 'AUTO', ''):
        return None
    if path is None:
        path = os.path.join(HERE, 'profiles', '学生信息.json')
    if not os.path.isabs(path) and not os.path.exists(path):
        cand = os.path.join(HERE, 'profiles', path if path.endswith('.json') else path + '.json')
        if os.path.exists(cand):
            path = cand
    return load_json(path)


# ---------------------------------------------------------------- 字典

def has_dict(wb, prof):
    """表里有没有字典表（可选；没有就跳过字典类校验）。"""
    try:
        return bool(prof) and prof.get('dict_sheet') in wb.sheetnames
    except Exception:
        return False


def notice_no_dict(wb, prof):
    """字典表缺失时提示一次，避免用户以为字典校验没生效。"""
    if prof and not has_dict(wb, prof):
        print('[i] 未找到「%s」工作表，跳过字典类校验（只做格式/逻辑检查）' % prof.get('dict_sheet'))


def build_dict(wb, profile):
    """从字典表构建 列名 -> 允许值集合。"""
    name = profile.get('dict_sheet')
    if not name or name not in wb.sheetnames:
        return {}, {}
    ws = wb[name]
    out, raw_count = {}, {}
    for c in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=c).value
        if not header:
            continue
        vals = set()
        for r in range(2, ws.max_row + 1):
            v = ws.cell(row=r, column=c).value
            if v is None:
                continue
            t = str(v).strip()
            if t:
                vals.add(t)
        key = str(header).strip()
        out[key] = vals
        raw_count[key] = len(vals)
    # 地区写法不统一（有的带前导斜杠），统一归一化
    for col in profile.get('region_cols', []):
        if col in out:
            out[col] = {'/' + v.strip().strip('/') for v in out[col]}
    return out, raw_count


# ---------------------------------------------------------------- 工具

def sval(v):
    return '' if v is None else str(v)


def segs(v):
    return [x for x in sval(v).strip().strip('/').split('/') if x]


def id_check(x):
    """返回 (是否合法, 说明)。"""
    if not re.fullmatch(r'\d{17}[\dX]', x):
        return False, '应为 18 位（前 17 位数字，末位数字或大写 X）'
    w = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
    chk = '10X98765432'
    if chk[sum(int(x[i]) * w[i] for i in range(17)) % 11] != x[17]:
        return False, '校验位不对'
    return True, ''


PLACEHOLDER_WORDS = {'无', '没有', '-', 'N/A', '暂无', '／', '/'}


def email_check(v):
    """邮箱严格校验：结构、字符、域名、TLD。"""
    t = v.strip()
    if t in PLACEHOLDER_WORDS:
        return False, '填了「%s」，应填真实邮箱' % t
    if re.search(r'[\u4e00-\u9fff]', t):
        return False, '邮箱里不能有汉字'
    if t.count('@') != 1:
        return False, '必须且只能有一个半角 @'
    local, _, domain = t.partition('@')
    if not local:
        return False, '@ 前面缺少用户名'
    if len(local) > 64:
        return False, '@ 前用户名过长（应 ≤64 字符）'
    if not re.fullmatch(r"[A-Za-z0-9!#$%&'*+/=?^_\`{|}~.-]+", local):
        return False, '用户名含不允许的字符'
    if local.startswith('.') or local.endswith('.') or '..' in local:
        return False, '用户名里点号位置不对（不能开头/结尾/连续）'
    if not domain:
        return False, '@ 后面缺少域名'
    if '.' not in domain:
        return False, '域名缺少「.」，如 qq.com'
    if '..' in domain or domain.startswith('.') or domain.endswith('.'):
        return False, '域名点号位置不对'
    labels = domain.split('.')
    for lab in labels:
        if not lab or len(lab) > 63:
            return False, '域名分段长度不对'
        if not re.fullmatch(r'[A-Za-z0-9-]+', lab):
            return False, '域名含不允许的字符'
        if lab.startswith('-') or lab.endswith('-'):
            return False, '域名分段不能以横线开头或结尾'
    tld = labels[-1]
    if not re.fullmatch(r'[A-Za-z]{2,}', tld):
        return False, '顶级域名应为 2 位以上字母，如 com / cn'
    return True, ''


def date_valid(v):
    if not re.fullmatch(r'\d{4}-\d{2}-\d{2}', v):
        return False, '格式应为 年-月-日，月日补零'
    y, m, d = (int(x) for x in v.split('-'))
    if not (1900 <= y <= 2100 and 1 <= m <= 12):
        return False, '年份或月份不合理'
    if d < 1 or d > calendar.monthrange(y, m)[1]:
        return False, '这个日期不存在'
    return True, ''


# ---------------------------------------------------------------- 列头识别

def find_header_row(ws, profile):
    row = profile.get('header_row', 1)
    if row and row <= ws.max_row:
        heads = [ws.cell(row=row, column=c).value for c in range(1, ws.max_column + 1)]
        if any(h is not None for h in heads):
            return row
    # 兜底：找非空单元格最多的一行
    best, best_n = 1, -1
    for r in range(1, min(ws.max_row, 10) + 1):
        n = sum(1 for c in range(1, ws.max_column + 1) if ws.cell(row=r, column=c).value is not None)
        if n > best_n:
            best, best_n = r, n
    return best


def build_head(ws, header_row):
    head = {}
    for c in range(1, ws.max_column + 1):
        h = ws.cell(row=header_row, column=c).value
        if h is not None and str(h).strip():
            head[str(h).strip()] = c
    return head


# ---------------------------------------------------------------- 校验主体

class Result(object):
    def __init__(self):
        self.items = []
        self.files = []

    def add(self, sev, cell, row, field, kind, cur, expect, sheet=''):
        self.items.append({'sev': sev, 'cell': cell, 'row': row, 'field': field,
                           'kind': kind, 'cur': cur, 'expect': expect, 'sheet': sheet})


def check_sheet(ws, profile, rules, dic, head, res, sheet_name, dict_norm=True):
    first = profile.get('first_data_row', 1)
    note_rows = set(profile.get('note_rows', []))
    sev_map = rules.get('severity', {})

    def sev(kind):
        return sev_map.get(kind, 'warn')

    def cell_of(r, col):
        return '%s%d' % (get_column_letter(col), r)

    def get(r, name):
        c = head.get(name)
        return None if c is None else ws.cell(row=r, column=c).value

    def add(r, name, kind, cur, expect, force_sev=None):
        c = head.get(name)
        if c is None:
            return
        res.add(force_sev or sev(kind), cell_of(r, c), r, name, kind, sval(cur), expect, sheet_name)

    for r in range(first, ws.max_row + 1):
        if r in note_rows:
            continue
        vals = {n: get(r, n) for n in head}
        if not any(sval(v).strip() for v in vals.values()):
            continue                                   # 整行空白

        # 空格
        if 'whitespace' in profile['checks']:
            for n, c in head.items():
                v = sval(vals.get(n))
                if v != v.strip() or '\u3000' in v:
                    res.add(sev('whitespace'), cell_of(r, c), r, n, '用空格', v,
                            '去掉首尾空格与全角空格', sheet_name)

        # 必填
        if 'required' in profile['checks']:
            for n in profile.get('required', []):
                if n in head and not sval(get(r, n)).strip():
                    add(r, n, '必填未填', '', '不能为空')

        # 枚举
        if 'enum' in profile['checks']:
            for col, dkey in (profile.get('dict_map') or {}).items():
                v = sval(get(r, col)).strip()
                if not v or dkey not in dic:
                    continue
                if col in profile.get('region_cols', []):
                    continue                            # 地区单独查
                if v not in dic[dkey]:
                    sample = '、'.join(sorted(dic[dkey])[:3])
                    add(r, col, '不在字典范围', v, '应为字典里的值（如 %s）' % sample)

        # 学号
        if 'sno' in profile['checks'] and '学号' in head:
            v = sval(get(r, '学号')).strip()
            pat = rules['学号']['pattern']
            if v and not re.fullmatch(pat, v):
                add(r, '学号', '学号格式', v, rules['学号']['msg'])

        # 出生日期
        if 'birth' in profile['checks'] and '出生日期' in head:
            v = sval(get(r, '出生日期')).strip()
            if v:
                ok, why = date_valid(v)
                if not ok:
                    add(r, '出生日期', '日期有误', v, why)

        # 身份证
        idv = ''
        if 'idcard' in profile['checks'] and '身份证件号' in head:
            v = sval(get(r, '身份证件号')).strip()
            idv = v
            if v:
                ok, why = id_check(v)
                if not ok:
                    tip = why + '（校验位错时末位常为 X，注意大写）' if why == '校验位不对' else why
                    add(r, '身份证件号', '身份证有误', v, tip)
                up = v.upper()
                if v != up:
                    add(r, '身份证件号', '末位 X 应大写', v, up)

        # 出生日期 / 性别 与身份证交叉
        if idv and re.fullmatch(r'\d{17}[\dX]', idv.upper()):
            up = idv.upper()
            if 'birth_vs_id' in profile['checks'] and '出生日期' in head:
                id_date = '%s-%s-%s' % (up[6:10], up[10:12], up[12:14])
                bd = sval(get(r, '出生日期')).strip()
                if re.fullmatch(r'\d{4}-\d{2}-\d{2}', bd) and bd != id_date:
                    add(r, '出生日期', '与身份证不一致', bd, '身份证显示 %s' % id_date)
            if 'sex_vs_id' in profile['checks'] and profile.get('gender_col'):
                sex = '男' if int(up[16]) % 2 == 1 else '女'
                g = sval(get(r, profile['gender_col'])).strip()
                if g in ('男', '女') and g != sex:
                    add(r, profile['gender_col'], '与身份证不一致', g, '身份证显示 %s' % sex)

        # 地区
        if 'region' in profile['checks']:
            bad_seps = rules.get('region_separator_bad', [])
            for col in profile.get('region_cols', []):
                if col not in head:
                    continue
                v = sval(get(r, col)).strip()
                if not v:
                    continue
                if any(b in v for b in bad_seps):
                    add(r, col, '斜杠写法', v, '只能用英文半角 /')
                    continue
                norm = '/' + v.strip().strip('/')
                if dict_norm and col in dic and norm not in dic[col]:
                    add(r, col, '不在字典范围', v, '字典表里没有这个地区')
                    continue
                need = (profile.get('region_min_depth') or {}).get(col)
                if need and len(segs(v)) < need:
                    add(r, col, '层级不全', v, '要写到区县，如 /省/市/区')

        # 社交账号
        if 'social' in profile['checks']:
            hold = rules.get('social_placeholder', [])
            for col in profile.get('social_cols', []):
                if col not in head:
                    continue
                v = sval(get(r, col)).strip()
                if v in hold:
                    add(r, col, '应留空', v, '没有就留空，不要写“无”')

        # 电话
        if 'phone' in profile['checks']:
            rule = rules.get('联系电话', {})
            for col in profile.get('phone_cols', []):
                if col not in head:
                    continue
                v = sval(get(r, col)).strip()
                if v and not re.fullmatch(rule.get('pattern', r'1[3-9]\d{9}'), v):
                    add(r, col, '手机号格式', v, rule.get('msg', '11 位手机号'))

        # 邮箱（严格校验）
        if 'email' in profile['checks'] and '电子信箱' in head:
            v = sval(get(r, '电子信箱')).strip()
            if v:
                ok, why = email_check(v)
                if not ok:
                    add(r, '电子信箱', '邮箱格式', v, why)

        # QQ / 学制 / 年级
        for col, key in (('QQ号', 'qq'), ('学制', 'xuezhi'), ('现在年级', 'grade')):
            if key not in profile['checks'] or col not in head:
                continue
            v = sval(get(r, col)).strip()
            rule = rules.get(col, {})
            if v and not re.fullmatch(rule.get('pattern', r'\d+'), v):
                add(r, col, '%s格式' % col, v, rule.get('msg', '格式不对'))

        # 姓名
        if 'name' in profile['checks'] and profile.get('name_col'):
            col = profile['name_col']
            v = sval(get(r, col))
            t = v.strip()
            nr = rules.get('姓名', {})
            if t:
                ok = (re.fullmatch(nr.get('cn', CJK + '{2,5}'), t)
                      or re.fullmatch(nr.get('minority', CJK + '{1,15}(·' + CJK + '{1,15})+'), t)
                      or (re.fullmatch(nr.get('foreign', r"[A-Za-z][A-Za-z .'-]{1,40}"), t)
                          and not re.search(CJK, t)))
                if not ok:
                    if re.search(r'[A-Za-z0-9]', t) and re.search(CJK, t):
                        why = '姓名中不能混用汉字与字母/数字'
                    elif ' ' in t or '\u3000' in t:
                        why = '中文姓名不能有空格（外国人需全英文姓名）'
                    elif len(t) < 2:
                        why = '姓名至少 2 个字'
                    elif len(t) > 5:
                        why = '中文姓名一般 2-5 字；少数民族可用「·」，外国人用英文'
                    elif re.search(r'\d', t):
                        why = '姓名不能含数字'
                    else:
                        why = '格式不对：2-5 个汉字 / 「·」分隔的少数民族姓名 / 英文姓名'
                    add(r, col, '姓名格式', v, why)

    # 跨字段/跨行交叉校验
    try:
        _rows = []
        for r in range(first, ws.max_row + 1):
            if r in note_rows:
                continue
            d = {n: sval(get(r, n)).strip() for n in head}
            if any(d.values()):
                _rows.append((r, d))

        def _add_raw(r, field, kind, cur, why, sev_='error'):
            if r == 0:
                res.add(sev_, '%s:%s' % (sheet_name, field), 0, field, kind, sval(cur), why, sheet_name)
            else:
                add(r, field, kind, cur, why, None if sev_ == 'error' else sev_)

        CC.run(_rows, list(head.keys()), _add_raw)
    except Exception as _e:
        pass

    # 户口所在地必须 省/市/区 三级；生源地至少 省/市
    if '户口所在地' in head:
        for r in range(first, ws.max_row + 1):
            if r in note_rows:
                continue
            v = sval(get(r, '户口所在地')).strip()
            if v:
                ok, why = AD.check_region_level(v)
                if not ok:
                    add(r, '户口所在地', '层级不全' if '只有' in why else '层级过多', v, why)
    if '生源地' in head:
        for r in range(first, ws.max_row + 1):
            if r in note_rows:
                continue
            v = sval(get(r, '生源地')).strip()
            if v:
                ok, why = AD.check_source_level(v)
                if not ok:
                    add(r, '生源地', '层级不全', v, why)

    # 地址类：结构 + 门牌号
    addr_cols = profile.get('address_cols') or []
    min_len = profile.get('address_min_len', 10)
    for col in addr_cols:
        if col not in head:
            continue
        for r in range(first, ws.max_row + 1):
            if r in note_rows:
                continue
            v = sval(get(r, col)).strip()
            if not v:
                continue
            probs = AD.check_home_addr(v)
            for _sev, _kind, _why in probs:
                if _sev == 'error':
                    add(r, col, _kind, v, _why)
                else:
                    add(r, col, _kind, v, _why, 'warn')
            if not probs and len(v) < min_len:
                add(r, col, '地址过短', v, '地址太短，请补全到门牌号')
            # 与户口所在地的区县是否一致（可能搬家，只提示）
            hk = sval(get(r, '户口所在地')).strip() if '户口所在地' in head else ''
            if hk and not AD.same_county(v, hk):
                add(r, col, '与户口所在地区县不同', v,
                    '家庭地址的区县和户口所在地不一致，请确认是否填错', 'warn')

    # 生源地与户口地
    if 'region_vs_src' in profile['checks'] and all(
            c in head for c in ('户口所在地', '生源地')):
        for r in range(first, ws.max_row + 1):
            if r in note_rows:
                continue
            a = segs(get(r, '户口所在地'))
            b = segs(get(r, '生源地'))
            if not a or not b:
                continue
            rawh = sval(get(r, '户口所在地')).strip()
            if any(x in rawh for x in rules.get('region_separator_bad', [])) or len(a) < 2:
                continue                                  # 户口地自身不合规，不连带报
            n = min(len(a), len(b))
            if a[:n] != b[:n]:
                add(r, '生源地', '与户口地不同', sval(get(r, '生源地')).strip(),
                    '户口地是 %s；生源地可只写到省或市，但不能跨地区' % '/'.join(a))

    # 重复
    if 'duplicate' in profile['checks']:
        for col in profile.get('unique_cols', []):
            if col not in head:
                continue
            seen = {}
            for r in range(first, ws.max_row + 1):
                if r in note_rows:
                    continue
                v = sval(get(r, col)).strip()
                if not v:
                    continue
                if v in seen:
                    add(r, col, '重复', v, '与第 %d 行重复' % seen[v])
                else:
                    seen[v] = r


# ---------------------------------------------------------------- 输出

SEV_ORDER = {'error': 0, 'warn': 1, 'info': 2}
SEV_MARK = {'error': '[X]', 'warn': '[!]', 'info': '[i]'}
SEV_CN = {'error': '错误', 'warn': '提示', 'info': '信息'}


def advice_of(x):
    """给出对外展示的处理建议，绝不回显用户填写的内容。"""
    return KIND_ADVICE.get(x['kind'], x['kind'])


def sort_items(items):
    return sorted(items, key=lambda x: (SEV_ORDER.get(x['sev'], 9), x['row'], x['cell']))


def render_console(name, items, quiet=False):
    errs = [x for x in items if x['sev'] == 'error']
    warns = [x for x in items if x['sev'] == 'warn']
    print('=' * 78)
    print('文件: %s' % name)
    print('结论: %s' % ('通过' if not errs and not warns
                       else '错误 %d 处、提示 %d 处' % (len(errs), len(warns))))
    print('=' * 78)
    if quiet:
        return
    if not items:
        print('  未发现问题')
        return
    print('%-7s %-6s %-12s %-16s %-24s %s' %
          ('单元格', '行', '字段', '问题', '当前值', '应该怎样'))
    print('-' * 110)
    for x in sort_items(items):
        print('%-7s %-6d %-12s %-16s %-24s %s' % (
            x['cell'], x['row'], x['field'], x['kind'],
            (x['cur'][:22] or '(空)'), x['expect'][:46]))


def render_md(path, results):
    with open(path, 'w', encoding='utf-8') as fh:
        total_e = sum(len([x for x in r['items'] if x['sev'] == 'error']) for r in results)
        total_w = sum(len([x for x in r['items'] if x['sev'] == 'warn']) for r in results)
        fh.write('# 表格校验报告\n\n')
        fh.write('共 %d 个文件，错误 %d 处、提示 %d 处。\n\n' % (len(results), total_e, total_w))
        for r in results:
            items = sort_items(r['items'])
            e = len([x for x in items if x['sev'] == 'error'])
            w = len([x for x in items if x['sev'] == 'warn'])
            fh.write('## %s\n\n' % r['name'])
            fh.write('结论：%s（错误 %d、提示 %d）\n\n' % (
                '通过' if not items else ('有错误' if e else '仅提示'), e, w))
            if not items:
                fh.write('未发现问题。\n\n')
                continue
            fh.write('| 单元格 | 行 | 字段 | 问题 | 处理建议 |\n')
            fh.write('|---|---|---|---|---|\n')
            for x in items:
                fh.write('| %s | %d | %s | %s | %s |\n' % (
                    x['cell'], x['row'], x['field'], x['kind'],
                    advice_of(x).replace('|', '/')[:60]))
            fh.write('\n')
    print('Markdown 报告已写:', path)


def render_people(path, result, profile, src_path):
    """按人汇总：谁缺哪些信息、谁哪些信息错了。"""
    items = result['items']
    wb0 = openpyxl.load_workbook(src_path, data_only=True)
    ws0 = wb0[wb0.sheetnames[0]]
    head_row = 1
    heads = {}
    for c in range(1, ws0.max_column + 1):
        v = sval(ws0.cell(row=head_row, column=c).value).strip()
        if v:
            heads[v] = c

    sno_col = heads.get('学号')
    name_col = heads.get('姓名')

    fmt_skipped = 0
    human = []
    for x in items:
        if x['kind'] in FORMAT_KINDS:
            fmt_skipped += 1
            continue
        human.append(x)
    items = human

    by_row = {}
    for x in items:
        by_row.setdefault(x['row'], []).append(x)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '按人汇总'
    ws.append(['行号', '学号', '姓名', '缺填项数', '缺填字段', '错误项数', '错误字段', '结论'])
    for r in sorted(by_row):
        xs = by_row[r]
        MISS_KINDS = ('必填未填', '层级不全', '地址没写到门牌号', '地址过短')
        miss = [x for x in xs if x['kind'] in MISS_KINDS]
        errs = [x for x in xs if x['kind'] not in MISS_KINDS]
        sno = sval(ws0.cell(row=r, column=sno_col).value).strip() if sno_col else ''
        nm = sval(ws0.cell(row=r, column=name_col).value).strip() if name_col else ''
        verdict = '需本人补填' if miss else ('需核对改正' if errs else '其他提示')
        miss = [x for x in miss if x['kind'] == '必填未填'] or miss
        ws.append([r, sno, nm, len(miss), '、'.join(x['field'] for x in miss),
                   len(errs), '、'.join(dict.fromkeys(x['field'] for x in errs)), verdict])

    ws2 = wb.create_sheet('问题明细')
    ws2.append(['行号', '学号', '姓名', '单元格', '字段', '问题', '处理建议'])
    for x in sort_items(items):
        r = x['row']
        sno = sval(ws0.cell(row=r, column=sno_col).value).strip() if sno_col else ''
        nm = sval(ws0.cell(row=r, column=name_col).value).strip() if name_col else ''
        ws2.append([r, sno, nm, x['cell'], x['field'], x['kind'], advice_of(x)])

    ws3 = wb.create_sheet('缺填字段统计')
    ws3.append(['字段', '缺失人数'])
    cnt = {}
    for x in items:
        if x['kind'] == '必填未填':
            cnt[x['field']] = cnt.get(x['field'], 0) + 1
    for k, v in sorted(cnt.items(), key=lambda y: -y[1]):
        ws3.append([k, v])

    # 第四张子表：通知文本（一人一段，可直接复制）
    ws4 = wb.create_sheet('通知文本')
    ws4.append(['学号', '姓名', '需处理项数', '通知内容（可直接复制发送）'])
    for r in sorted(by_row):
        xs = by_row[r]
        sno = sval(ws0.cell(row=r, column=sno_col).value).strip() if sno_col else ''
        nm = sval(ws0.cell(row=r, column=name_col).value).strip() if name_col else ''
        seen, parts = set(), []
        for x in xs:
            key = (x['field'], x['kind'])
            if key in seen:
                continue
            seen.add(key)
            adv = KIND_ADVICE.get(x['kind'], x['kind'])
            if x['kind'] == '必填未填':
                parts.append('%s未填' % x['field'])
            else:
                parts.append('%s：%s' % (x['field'], x['kind']))
        body = '；'.join(parts)
        text = '%s同学你好，你的学生信息表还有 %d 项需要处理：%s。具体要求见「问题明细」页，麻烦尽快修改，谢谢！' % (
            nm or '同学', len(parts), body)
        ws4.append([sno, nm, len(parts), text])

    for sheet, widths in ((ws, [6, 14, 10, 10, 46, 10, 34, 14]),
                          (ws2, [6, 14, 10, 8, 14, 18, 40]),
                          (ws3, [16, 10]),
                          (ws4, [14, 10, 12, 110])):
        for i, w in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(i)].width = w
        for c in sheet[1]:
            c.font = Font(bold=True)
        sheet.freeze_panes = 'A2'
    path = safe_save(wb, path)
    if fmt_skipped:
        print('另有 %d 处纯格式问题已自动修正，未列入清单' % fmt_skipped)
    print('按人问题清单已写:', path)


def render_notice(path, result, src_path):
    """生成"发通知给学生"的表：一人一行 + 一段可直接复制的话（不含任何填写内容）。"""
    items = [x for x in result['items'] if x['kind'] not in FORMAT_KINDS]
    wb0 = openpyxl.load_workbook(src_path, data_only=True)
    ws0 = wb0[wb0.sheetnames[0]]
    heads = {}
    for c2 in range(1, ws0.max_column + 1):
        v = sval(ws0.cell(row=1, column=c2).value).strip()
        if v:
            heads[v] = c2
    sno_col = heads.get('学号')
    name_col = heads.get('姓名')

    by_row = {}
    for x in items:
        by_row.setdefault(x['row'], []).append(x)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '通知（发学生）'
    ws.append(['学号', '姓名', '需处理项数', '通知内容（可直接复制发送）'])
    rows = []
    for r in sorted(by_row):
        xs = by_row[r]
        sno = sval(ws0.cell(row=r, column=sno_col).value).strip() if sno_col else ''
        nm = sval(ws0.cell(row=r, column=name_col).value).strip() if name_col else ''
        seen, parts = set(), []
        for x in xs:
            key = (x['field'], x['kind'])
            if key in seen:
                continue
            seen.add(key)
            tgt = x['field']
            adv = KIND_ADVICE.get(x['kind'], x['kind'])
            if x['kind'] == '必填未填':
                parts.append('%s未填（%s）' % (tgt, adv))
            else:
                parts.append('%s：%s（%s）' % (tgt, x['kind'], adv))
        body = '；'.join(parts)
        text = '%s同学你好，你的学生信息表还有 %d 项需要处理：%s。麻烦尽快修改，谢谢！' % (
            nm or '同学', len(parts), body)
        rows.append({'sno': sno, 'nm': nm, 'n': len(parts), 'text': text})
        ws.append([sno, nm, len(parts), text])
    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 12
    ws.column_dimensions['D'].width = 100
    for cc in ws[1]:
        cc.font = Font(bold=True)
    ws.freeze_panes = 'A2'
    ws2 = wb.create_sheet('纯文本（群发用）')
    ws2.append(['通知文本'])
    for r in rows:
        ws2.append([r['text']])
    ws2.column_dimensions['A'].width = 120
    path = safe_save(wb, path)
    print('通知版已写:', path, '（%d 人）' % len(rows))


def render_xlsx_list(path, results):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '错误清单'
    ws.append(['文件', '工作表', '单元格', '行', '字段', '级别', '问题', '处理建议'])
    for r in results:
        for x in sort_items(r['items']):
            ws.append([r['name'], x.get('sheet', ''), x['cell'], x['row'], x['field'],
                       SEV_CN.get(x['sev'], x['sev']), x['kind'], advice_of(x)])
    widths = [24, 10, 10, 6, 14, 8, 18, 40]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'
    for c in ws[1]:
        c.font = Font(bold=True)
    path = safe_save(wb, path)
    print('错误清单 Excel 已写:', path)


def render_marked(src, dst, items):
    """在原表上把出错单元格标红/标黄并加批注，另存一份。"""
    wb = openpyxl.load_workbook(src)
    ws = wb[wb.sheetnames[0]] if wb.sheetnames else wb.active
    by_cell = {}
    for x in items:
        by_cell.setdefault(x['cell'], []).append(x)
    for cell, xs in by_cell.items():
        try:
            c = ws[cell]
        except Exception:
            continue
        first = xs[0]
        if first['sev'] == 'error':
            c.fill = FILL_ERR
            c.font = FONT_ERR
        else:
            c.fill = FILL_WARN
            c.font = FONT_WARN
        note = '\n'.join('%s：原来「%s」，%s' % (x['kind'], x['cur'] or '空', x['expect'])
                         for x in xs[:4])
        try:
            c.comment = Comment(note, 'xlsx-review')
        except Exception:
            pass
    wb.save(dst)
    print('标红版已写:', dst)


def render_summary(path, rows):
    with open(path, 'w', encoding='utf-8') as fh:
        fh.write('# 多份表格校验汇总\n\n')
        fh.write('| 文件 | 数据行 | 错误 | 提示 | 结论 |\n|---|---|---|---|---|\n')
        for r in rows:
            e = len([x for x in r['items'] if x['sev'] == 'error'])
            w = len([x for x in r['items'] if x['sev'] == 'warn'])
            fh.write('| %s | %d | %d | %d | %s |\n' % (
                r['name'], r.get('data_rows', 0), e, w,
                '通过' if not e and not w else ('有错误' if e else '仅提示')))
        te = sum(len([x for x in r['items'] if x['sev'] == 'error']) for r in rows)
        tw = sum(len([x for x in r['items'] if x['sev'] == 'warn']) for r in rows)
        fh.write('\n合计：%d 个文件，错误 %d 处、提示 %d 处。\n' % (len(rows), te, tw))
    print('汇总表已写:', path)


# ---------------------------------------------------------------- 单文件

def dedupe_items(items):
    """同一单元格只保留最具体的一条问题（如“数值列含文本”优先于“应为数字”）。"""
    PRIORITY = {
        '公式错误值': 0, '必填未填': 0, '主键重复': 0, '重复': 0,
        '身份证校验位错': 0, '身份证位数不对': 0, '手机号格式': 0, '邮箱格式': 0,
        '数值列含文本': 1, '应为数字': 2, '日期写法不统一': 2, '时间写法不统一': 2,
        '百分比写法不统一': 2, '金额写法不统一': 2, '全角字符': 3, '含多余空格': 3,
    }
    groups = {}
    for x in items:
        key = (x.get('sheet'), x['cell'])
        groups.setdefault(key, []).append(x)
    out = []
    for key, xs in groups.items():
        uniq, seen = [], set()
        for x in xs:
            k = (x['kind'], x['cur'])
            if k in seen:
                continue
            seen.add(k)
            uniq.append(x)
        ranked = [x for x in uniq if x['kind'] in PRIORITY]
        if ranked:
            ranked.sort(key=lambda v: PRIORITY[v['kind']])
            out.append(ranked[0])
        for x in uniq:
            if x['kind'] not in PRIORITY:
                out.append(x)
    return out


def pick_profile(wb, ws):
    """自动判断：表头同时有「学号」「身份证件号」→ 用学生信息画像，否则通用模式。"""
    try:
        head = build_head(ws, find_header_row(ws, {'header_row': 1}))
    except Exception:
        return None
    if '学号' in head and ('身份证件号' in head or '身份证号' in head):
        try:
            return load_profile(os.path.join(HERE, 'profiles', '学生信息.json'))
        except Exception:
            return None
    return None


def pick_profile(wb, ws):
    """自动判断：表头同时有「学号」「身份证件号」→ 用学生信息画像，否则通用模式。"""
    try:
        head = build_head(ws, find_header_row(ws, {'header_row': 1}))
    except Exception:
        return None
    if '学号' in head and ('身份证件号' in head or '身份证号' in head):
        try:
            return load_profile(os.path.join(HERE, 'profiles', '学生信息.json'))
        except Exception:
            return None
    return None


def review_file(path, profile, rules, want_dict=True):
    """profile=None 时走通用模式（自动推断列类型，逐 sheet 检查）。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    auto = profile is None
    sheet_names = wb.sheetnames if auto else [None]

    all_items, head_names, data_rows = [], [], 0
    for sname in sheet_names:
        ws = wb[wb.sheetnames[0]] if sname is None else wb[sname]
        # 字典/说明类工作表不是数据表，跳过
        if auto and re.search(r'(字典|下拉|选项|说明|参数|dictionary|dict)', str(sname), re.I):
            continue
        prof = pick_profile(wb, ws) if auto else profile
        if auto and prof is not None and sname == prof.get('dict_sheet'):
            continue

        if prof is None:
            res = Result()
            holder = {'row': 1}

            def add_g(row, col, kind, cur, expect, sev, _ws=ws, _res=res, _h=holder):
                from openpyxl.utils import get_column_letter as gl
                fld = G.sval(_ws.cell(row=_h['row'], column=col).value).strip() or '—'
                _res.add(sev, '%s%d' % (gl(col), row), row, fld, kind, cur, expect, _ws.title)

            head_row, _ = G.check_generic(ws, add_g, ws.title)
            holder['row'] = head_row
            all_items.extend(res.items)
            for c in range(1, ws.max_column + 1):
                v = G.sval(ws.cell(row=head_row, column=c).value).strip()
                if v and v not in head_names:
                    head_names.append(v)
            for r in range(head_row + 1, ws.max_row + 1):
                if any(sval(ws.cell(row=r, column=c).value).strip()
                       for c in range(1, ws.max_column + 1)):
                    data_rows += 1
            continue

        header_row = find_header_row(ws, prof)
        head = build_head(ws, header_row)
        if want_dict:
            notice_no_dict(wb, prof)
        dic = {} if not want_dict else build_dict(wb, prof)[0]
        res = Result()
        check_sheet(ws, prof, rules, dic, head, res, ws.title)
        all_items.extend(res.items)
        for h in head:
            if h not in head_names:
                head_names.append(h)
        first = prof.get('first_data_row', header_row + 1)
        for r in range(first, ws.max_row + 1):
            if any(sval(ws.cell(row=r, column=c).value).strip()
                   for c in range(1, ws.max_column + 1)):
                data_rows += 1

    all_items = dedupe_items(all_items)
    return {'name': os.path.basename(path), 'path': path, 'items': all_items,
            'data_rows': data_rows, 'head': head_names, 'dict_counts': {},
            'header_row': 1, 'sheet': '+'.join(wb.sheetnames) if auto else wb.sheetnames[0]}


def safe_save(wb, path):
    """保存；若被占用（如开着 WPS/Excel），自动改存带时间戳的名字。"""
    try:
        wb.save(path)
        return path
    except PermissionError:
        import time
        base, ext = os.path.splitext(path)
        alt = '%s_%s%s' % (base, time.strftime('%H%M%S'), ext)
        wb.save(alt)
        print('[!] 目标文件被占用（可能开着 WPS/Excel），已改存: %s' % os.path.basename(alt))
        return alt


def unprotect(wb):
    """去掉工作表保护，保证用户能正常编辑。"""
    n = 0
    for ws in wb.worksheets:
        try:
            if ws.protection.sheet:
                ws.protection.sheet = False
                n += 1
        except Exception:
            pass
    return n


def _load_sheet(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]
    head = {}
    for c2 in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c2).value
        if v:
            head[str(v).strip()] = c2
    return ws, head


def _val(ws, r, c):
    v = ws.cell(row=r, column=c).value
    return '' if v is None else str(v).strip()


def merge_versions(target, orig, base, out):
    """三方合并：以 base（我改好的）为底，把 target 相对 orig 的改动合进来。"""
    wt, ht = _load_sheet(target)
    wo, ho = _load_sheet(orig)
    wb_, hb = _load_sheet(base)
    head = {k: v for k, v in hb.items()}
    taken = kept = 0
    for r in range(3, wb_.max_row + 1):
        if not _val(wb_, r, head['学号']):
            continue
        for name, col in head.items():
            if name not in ht or name not in ho:
                continue
            a = _val(wo, r, ho[name])
            m = _val(wb_, r, col)
            t = _val(wt, r, ht[name])
            if t != a:                       # 他们改过 → 用他们的
                if t != m:
                    wb_.cell(row=r, column=col).value = wt.cell(row=r, column=ht[name]).value
                    taken += 1
            elif m != a:                     # 他们没动 → 保住我的
                kept += 1
    for w in wb_.parent.worksheets:
        try:
            w.protection.sheet = False
        except Exception:
            pass
    wb_.parent.save(out)
    print('三方合并完成：采用他们 %d 格，保住我的修正 %d 格 → %s' % (taken, kept, out))
    return taken, kept


def diff_report(old_path, new_path, out_md):
    """版本对比：新增 / 已修复 / 仍存在。"""
    old = review_file(old_path, load_profile(), load_rules())
    new = review_file(new_path, load_profile(), load_rules())
    key = lambda x: (x['row'], x['field'], x['kind'])
    o = {key(x) for x in old['items']}
    n = {key(x) for x in new['items']}
    fixed = sorted(o - n)
    added = sorted(n - o)
    still = sorted(o & n)
    with open(out_md, 'w', encoding='utf-8') as fh:
        fh.write('# 版本对比\n\n')
        fh.write('| 项目 | 数量 |\n|---|---|\n')
        fh.write('| 上一版问题 | %d |\n' % len(o))
        fh.write('| 这一版问题 | %d |\n' % len(n))
        fh.write('| **已修复** | **%d** |\n' % len(fixed))
        fh.write('| **新增** | **%d** |\n' % len(added))
        fh.write('| 仍存在 | %d |\n\n' % len(still))
        for title, rows_ in (('已修复', fixed), ('新增', added)):
            fh.write('## %s（%d）\n\n' % (title, len(rows_)))
            if rows_:
                fh.write('| 行号 | 字段 | 问题 |\n|---|---|---|\n')
                for r, f, k in rows_[:80]:
                    fh.write('| %d | %s | %s |\n' % (r, f, k))
            fh.write('\n')
    print('版本对比：已修复 %d，新增 %d，仍存在 %d → %s' % (len(fixed), len(added), len(still), out_md))
    return len(fixed), len(added), len(still)


def apply_fixes(src, dst, profile, rules, log):
    """按规则修正能确定的格式问题，转成新文件；返回 (改动数, 未能自动修的问题数)。"""
    wb = openpyxl.load_workbook(src)
    auto = profile is None
    changed = 0

    targets = []
    for sname in wb.sheetnames:
        ws = wb[sname]
        if auto and re.search(r'(字典|下拉|选项|说明|参数|dictionary|dict)', str(sname), re.I):
            continue
        prof = pick_profile(wb, ws) if auto else profile
        if auto and prof is not None and sname == prof.get('dict_sheet'):
            continue
        targets.append((ws, prof))

    for ws, prof in targets:
        # 表头行
        if prof is not None:
            head_row = find_header_row(ws, prof)
        else:
            head_row = 1
            best = -1
            for r in range(1, min(ws.max_row, 10) + 1):
                n = sum(1 for c in range(1, ws.max_column + 1)
                        if sval(ws.cell(row=r, column=c).value).strip())
                if n > best:
                    best, head_row = n, r
        heads = {}
        for c in range(1, ws.max_column + 1):
            v = sval(ws.cell(row=head_row, column=c).value).strip()
            if v:
                heads[c] = v
        first = prof.get('first_data_row', head_row + 1) if prof else head_row + 1

        dic = {}
        if prof is not None:
            try:
                notice_no_dict(wb, prof)
                dic = build_dict(wb, prof)[0]
            except Exception:
                dic = {}

        # 百分比列统一方向：看列内多数
        pct_target = {}
        for c, h in heads.items():
            if not re.search('(率|占比|百分比|满意)', h):
                continue
            with_pct = sum(1 for r in range(first, ws.max_row + 1)
                           if sval(ws.cell(row=r, column=c).value).strip().endswith('%'))
            total = sum(1 for r in range(first, ws.max_row + 1)
                        if sval(ws.cell(row=r, column=c).value).strip())
            if total:
                pct_target[c] = '带%' if with_pct * 2 >= total else '小数'

        for r in range(first, ws.max_row + 1):
            for c, h in heads.items():
                cell = ws.cell(row=r, column=c)
                raw = cell.value
                if raw is None or (isinstance(raw, str) and not raw.strip()):
                    continue
                new, rule = None, None

                def try_one(fn, *a):
                    nonlocal new, rule
                    if new is not None:
                        return
                    v, why = fn(raw, *a)
                    if v is not None:
                        new, rule = v, why

                # 通用文本清理
                try_one(FX.fix_generic_text)
                # 语义列
                if re.search('(手机|电话|联系方式)', h):
                    try_one(FX.fix_phone)
                if re.search('(身份证|证件号)', h):
                    try_one(FX.fix_idcard)
                if re.search('(日期|生日|出生|入库|报名|签订|到期)', h):
                    try_one(FX.fix_date_cn)
                    try_one(FX.fix_date)
                if re.search('(时间|时段)', h):
                    try_one(FX.fix_time)
                if '学制' in h:
                    try_one(FX.fix_xuezhi)
                if '信箱' in h or 'email' in h.lower() or '邮箱' in h:
                    try_one(FX.fix_qq_email)
                if '年级' in h:
                    try_one(FX.fix_grade)
                if h == '生源地' and '户口所在地' in heads:
                    _hk = sval(ws.cell(row=r, column=heads['户口所在地']).value).strip()
                    if _hk:
                        try_one(FX.fix_source_from_hukou, _hk)
                if '户口类别' in h:
                    try_one(FX.fix_hukou_leibie)
                if re.search('(金额|工资|薪资|价格|单价|费用|收入|支出|合计|实发|应发|成本|数量|库存|件数|个数)', h):
                    try_one(FX.fix_number)
                if c in pct_target:
                    try_one(FX.fix_percent, pct_target[c])
                if '地址' in h or (prof and h in (prof.get('address_cols') or [])):
                    try_one(FX.fix_addr_clean)
                try_one(FX.fix_column_alias, h)
                try_one(FX.fix_placeholder_clear, h, rules.get('social_placeholder', []),
                        (prof.get('required') if prof else ()) or ())
                if prof is not None:
                    holders = rules.get('social_placeholder', [])
                    if h in prof.get('social_cols', []):
                        try_one(FX.fix_social, holders)
                    dkey = (prof.get('dict_map') or {}).get(h)
                    if dkey and dkey in dic:
                        # 地区：内容对但没写斜杠 → 补成 /省/市/区
                        if h in prof.get('region_cols', []):
                            try_one(FX.fix_region_no_leading)
                            try_one(FX.fix_region, dic[dkey])
                            try_one(FX.fix_region_loose, dic[dkey])
                            try_one(FX.fix_region_prefix, dic[dkey])
                            try_one(FX.fix_region_contains, dic[dkey])
                        # 其它枚举：别名 / 去分隔符 / 唯一包含匹配
                        try_one(FX.fix_by_content, dic[dkey], dkey)
                        try_one(FX.fix_strip_suffix, dic[dkey], ('专业', '本科', '专科'))
                        try_one(FX.fix_edit1, dic[dkey], dkey)
                        try_one(FX.fix_enum, dic[dkey])

                if new is not None and str(new) != str(raw):
                    cell.value = new
                    changed += 1
                    log.append({'sheet': ws.title, 'cell': cell.coordinate, 'row': r,
                                'field': h, 'old': sval(raw), 'new': sval(new), 'rule': rule or ''})

    unprotect(wb)
    wb.save(dst)
    return changed


def main():
    ap = argparse.ArgumentParser(description='表格逐单元格校验')
    ap.add_argument('files', nargs='+')
    ap.add_argument('-p', '--profile', default='auto',
                    help="模板画像：auto=自动（默认，通用检查）；也可填 学生信息 或 JSON 路径")
    ap.add_argument('-r', '--rules', default=None, help='规则 JSON（默认 rules.json）')
    ap.add_argument('--md', help='Markdown 报告输出路径')
    ap.add_argument('--xlsx', dest='xlsx_out', help='错误清单 Excel 输出路径')
    ap.add_argument('--mark', help='标红版输出路径（仅单文件时有效）')
    ap.add_argument('--summary', help='多文件汇总表输出路径')
    ap.add_argument('--json', dest='json_out', help='结果写入 JSON')
    ap.add_argument('--no-dict', action='store_true', help='不读字典表，只查格式类规则')
    ap.add_argument('--fix', help='自动修正能确定的格式问题，另存到该路径（原文件不动）')
    ap.add_argument('--fix-log', help='修正明细（Markdown）输出路径')
    ap.add_argument('--people', help='按人汇总的问题清单（Excel，脱敏）输出路径')
    ap.add_argument('--notice', help='发通知学生的表（Excel，一人一段话，脱敏）输出路径')
    ap.add_argument('--merge-base', help='三方合并的基准（我上次改好的文件）')
    ap.add_argument('--merge-orig', help='三方合并的起点（对方上一版原件）')
    ap.add_argument('--merge-out', help='三方合并输出路径')
    ap.add_argument('--diff-old', help='版本对比：上一版文件路径')
    ap.add_argument('--diff-md', help='版本对比输出（Markdown）')
    ap.add_argument('--detail-values', action='store_true', help='明细里保留原值（仅内部用）')
    ap.add_argument('--quiet', action='store_true', help='只输出一行结论')
    args = ap.parse_args()

    profile = load_profile(args.profile)   # auto → None → 通用模式
    rules = load_rules(args.rules)

    # 支持直接传文件夹：自动收集里面的 .xlsx（跳过 ~ 开头的临时文件）
    paths = []
    for p in args.files:
        if os.path.isdir(p):
            for fn in sorted(os.listdir(p)):
                if fn.lower().endswith(('.xlsx', '.xlsm')) and not fn.startswith('~'):
                    paths.append(os.path.join(p, fn))
        else:
            paths.append(p)

    results = []
    for p in paths:
        if not os.path.isfile(p):
            print('[X] 找不到文件: %s' % p)
            continue
        if not zipfile.is_zipfile(p):
            print('[X] 不是有效的 .xlsx（可能被加密或只是改了扩展名）: %s' % os.path.basename(p))
            continue
        try:
            r = review_file(p, profile, rules, want_dict=not args.no_dict)
        except Exception as e:
            print('[X] 打不开 %s: %s' % (os.path.basename(p), e))
            continue
        results.append(r)
        render_console(r['name'], r['items'], quiet=args.quiet)

    if not results:
        return 2

    if args.md:
        render_md(args.md, results)
    if args.xlsx_out:
        render_xlsx_list(args.xlsx_out, results)
    if args.mark:
        if len(results) != 1:
            print('[!] --mark 只支持单文件，已跳过')
        else:
            render_marked(results[0]['path'], args.mark, results[0]['items'])
    if args.summary:
        render_summary(args.summary, results)
    if args.json_out:
        with open(args.json_out, 'w', encoding='utf-8') as fh:
            json.dump(results, fh, ensure_ascii=False, indent=1)
        print('JSON 已写:', args.json_out)

    if args.merge_base and args.merge_orig and args.merge_out:
        merge_versions(results[0]['path'], args.merge_orig, args.merge_base, args.merge_out)

    if args.diff_old and args.diff_md:
        diff_report(args.diff_old, results[0]['path'], args.diff_md)

    if args.notice and len(results) == 1:
        render_notice(args.notice, results[0], results[0]['path'])

    if args.people and len(results) == 1:
        render_people(args.people, results[0], profile or load_profile('学生信息'),
                      results[0]['path'])

    if args.fix:
        if len(results) != 1:
            print('[!] --fix 只支持单文件，已跳过')
        else:
            log = []
            n = apply_fixes(results[0]['path'], args.fix, profile, rules, log)
            # 二次修正：把第一遍没改干净的格式问题再修一遍（最多 2 轮）
            for _ in range(2):
                try:
                    mid = args.fix + '.tmp.xlsx'
                    n2 = apply_fixes(args.fix, mid, profile, rules, log)
                    if n2 == 0:
                        try:
                            os.remove(mid)
                        except OSError:
                            pass
                        break
                    os.replace(mid, args.fix)
                    n += n2
                except Exception:
                    break
            try:
                re_rep = review_file(args.fix, load_profile(args.profile), rules)
                still = len([x for x in re_rep['items'] if x['sev'] == 'error'])
            except Exception:
                still = -1
            print('自动修正 %d 处 → %s' % (n, args.fix))
            if still >= 0:
                print('还原后复查：仍有 %d 处错误需人工处理（重复/校验位等无法自动推断）' % still)
            if args.fix_log:
                with open(args.fix_log, 'w', encoding='utf-8') as fh:
                    fh.write('# 自动修正明细\n\n共修正 %d 处。\n\n' % n)
                    fh.write('| 工作表 | 单元格 | 字段 | 原值 | 改为 | 规则 |\n|---|---|---|---|---|---|\n')
                    for x in log:
                        fh.write('| %s | %s | %s | %s | %s | %s |\n' % (
                            x['sheet'], x['cell'], x['field'],
                            x['old'].replace('|', '/'), x['new'].replace('|', '/'), x['rule']))
                print('修正明细已写:', args.fix_log)

    total_err = sum(len([x for x in r['items'] if x['sev'] == 'error']) for r in results)
    return 1 if total_err else 0


if __name__ == '__main__':
    sys.exit(main())
