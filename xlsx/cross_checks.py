# -*- coding: utf-8 -*-
"""跨字段 / 跨行的交叉校验（一个人内部、多个人之间）。"""
import re
from collections import defaultdict


def run(rows, head_names, add_raw):
    """rows: [(row_index, {字段: 值})]；add_raw(row, 字段, 问题, 值, 说明, 级别)。"""
    def g(d, k):
        return (d.get(k) or '').strip()

    # 1) 邮箱是 QQ 邮箱时，号码应与 QQ 号一致
    for r, d in rows:
        mail, qq = g(d, '电子信箱'), g(d, 'QQ号')
        m = re.match(r'^(\d{5,12})@qq\.com$', mail, re.I)
        if not m:
            continue
        num = m.group(1)
        if qq and num != qq:
            add_raw(r, '电子信箱', '邮箱与QQ号不一致', mail,
                    '邮箱里的 QQ 号是 %s，QQ 号栏填的是 %s，请统一' % (num, qq))
        elif not qq:
            add_raw(r, 'QQ号', '有QQ邮箱但QQ号为空', '', '可填 %s' % num, 'warn')

    # 2) 联系电话 = 家庭电话（家庭电话应是家长手机）
    for r, d in rows:
        a, b = g(d, '联系电话'), g(d, '家庭电话')
        if a and a == b:
            add_raw(r, '家庭电话', '与本人电话相同', b,
                    '家庭电话应填家长号码，不是本人手机', 'warn')

    # 3) 学制 与 学生类别 是否匹配
    expect = {'本科': '4', '专科': '3', '专升本': '2', '专科一体培养': '3'}
    for r, d in rows:
        xz, lb = g(d, '学制'), g(d, '学生类别')
        exp = expect.get(lb)
        if xz and exp and xz != exp:
            add_raw(r, '学制', '学制与类别不符', xz,
                    '「%s」一般为 %s 年制' % (lb, exp))

    # 4) 多人共用同一地址（可能是同宿舍/代填）
    by_addr = defaultdict(list)
    for r, d in rows:
        v = g(d, '家庭地址')
        if len(v) >= 8:
            by_addr[v].append(g(d, '姓名'))
    for v, names in by_addr.items():
        if len(names) > 1:
            add_raw(0, '家庭地址', '多人同地址', v,
                    '%d 人填写完全相同的家庭地址（%s），请确认' % (len(names), '、'.join(names)), 'warn')

    # 5) 跨人重复的联系方式
    for col in ('身份证件号', '联系电话', '家庭电话', '电子信箱', 'QQ号', '微信号'):
        seen = defaultdict(list)
        for r, d in rows:
            v = g(d, col)
            if v:
                seen[v].append((r, g(d, '姓名')))
        for v, who in seen.items():
            if len(who) > 1:
                # 身份证重复是硬错误；其它联系方式重复只提示（可能是共用/代填）
                lv = 'error' if col == '身份证件号' else 'warn'
                for r, nm in who:
                    add_raw(r, col, '重复（多人相同）', v,
                            '同一值出现在 %d 人：%s' % (len(who), '、'.join(n for _, n in who)), lv)
