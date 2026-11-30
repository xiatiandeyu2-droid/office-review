# -*- coding: utf-8 -*-
"""回归测试：每条规则都必须报在预期单元格上；该放行的一条都不能报。"""
import io, os, sys
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import check_xlsx as X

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
FIX = os.path.join(HERE, 'fixtures')
PROFILE = X.load_profile()
RULES = X.load_rules()

def run(name, auto=False):
    prof = None if auto else PROFILE
    r = X.review_file(os.path.join(FIX, name), prof, RULES)
    return r['items']

def has(items, cell, kind=None):
    return any(x['cell'] == cell and (kind is None or x['kind'] == kind) for x in items)

CASES = [
    ('good.xlsx', [], '完全正确的表不应报错'),
    ('name_ok.xlsx', [], '少数民族/外国人姓名应放行'),
    ('bad_enum.xlsx', [('C3', '不在字典范围')], '性别填“男生”'),
    ('bad_name.xlsx', [('B3', '姓名格式')], '姓名混字母'),
    ('bad_id.xlsx', [('F3', '身份证有误')], '身份证校验位错'),
    ('bad_id_x.xlsx', [('F3', '末位 X 应大写')], '末位 x 小写'),
    ('bad_birth.xlsx', [('D3', '与身份证不一致')], '出生日期与身份证不符'),
    ('bad_region.xlsx', [('I3', '不在字典范围')], '户口地缺斜杠'),
    ('bad_src.xlsx', [('K3', '与户口地不同')], '生源地跨地区'),
    ('bad_social.xlsx', [('M3', '应留空')], '社交账号写“无”'),
    ('bad_phone.xlsx', [('W3', '手机号格式')], '手机号 10 位'),
    ('bad_email.xlsx', [('X3', '邮箱格式')], '邮箱全角＠'),
    ('bad_required.xlsx', [('G3', '必填未填')], '政治面貌为空'),
    ('bad_dup.xlsx', [('A5', '重复')], '学号重复'),
]

ok = fail = 0
for name, expects, desc in CASES:
    items = run(name)
    problems = []
    if not expects:
        # 只断言“无错误级问题”；并列重复、地址提示这类 warn 不算错
        errs = [x for x in items if x['sev'] == 'error']
        if errs:
            problems.append('应无错误，实际报 %d 条：%s' % (
                len(errs), '；'.join('%s %s' % (x['cell'], x['kind']) for x in errs[:4])))
    else:
        for cell, kind in expects:
            if not has(items, cell, kind):
                problems.append('未报出 %s %s（实际：%s）' % (
                    cell, kind, '；'.join('%s %s' % (x['cell'], x['kind']) for x in items[:5]) or '无'))
    if problems:
        fail += 1
        print('[X] %-22s %s' % (name, desc))
        for p in problems:
            print('      %s' % p)
    else:
        ok += 1
        print('[OK] %-22s %s' % (name, desc))

# ---- 通用模式（不依赖模板）----
GEN_CASES = [
    ('generic_报名表.xlsx', [('E3', '手机号格式'), ('D4', '身份证位数不对'),
                          ('A8', '主键重复'), ('F4', '邮箱格式')], '报名表：手机/身份证/邮箱/序号重复'),
    ('generic_库存表.xlsx', [('D3', '数值列含文本'), ('F2', '日期写法不统一')], '库存表：数量带单位、日期混写法'),
    ('generic_课程表.xlsx', [('B2', '时间写法不统一'), ('D5', '该列有空单元格')], '课程表：时间写法不一、教师空缺'),
]
for name, expects, desc in GEN_CASES:
    items = run(name, auto=True)
    problems = []
    for cell, kind in expects:
        if not has(cell, kind) if False else not has(items, cell, kind):
            problems.append('未报出 %s %s' % (cell, kind))
    if problems:
        fail += 1
        print('[X] %-22s %s' % (name, desc))
        for p in problems:
            print('      %s' % p)
    else:
        ok += 1
        print('[OK] %-22s %s（通用模式）' % (name, desc))

# ---- 自动修正的边界：只改写法，绝不补写 ----
import openpyxl as _ox

def _run_fix(src_name):
    src = os.path.join(FIX, src_name)
    dst = os.path.join(FIX, '_fixed_' + src_name)
    log = []
    n = X.apply_fixes(src, dst, X.load_profile(), RULES, log)
    return src, dst, n, log

src, dst, n, log = _run_fix('nonstandard.xlsx')
changed_cells = {(x['cell'], x['new']) for x in log}
checks = [
    ('A3', '242710900', '学号去空格'),
    ('D3', '2000-01-01', '中文日期转标准'),
    ('I3', '北京市/市辖区/东城区', '地区补斜杠（无前导斜杠）'),
    ('K3', '北京市/市辖区/东城区', '生源地补全到区县（无前导斜杠）'),
    ('U3', '本科', '本科在读→本科'),
]
missing = [c for c, want, _ in checks if (c, want) not in changed_cells]
if missing:
    fail += 1
    print('[X] %-22s 还原：%s 未按预期改写' % ('nonstandard.xlsx', '、'.join(missing)))
else:
    ok += 1
    print('[OK] %-22s 还原：写法统一（%d 处）' % ('nonstandard.xlsx', n))

# 关键边界：信息不全时不得补写
src, dst, n, log = _run_fix('incomplete.xlsx')
wa = _ox.load_workbook(src)['sheet']
wbx = _ox.load_workbook(dst)['sheet']
filled = []
for r in range(1, wa.max_row + 1):
    for c in range(1, wa.max_column + 1):
        before = wa.cell(row=r, column=c).value
        after = wbx.cell(row=r, column=c).value
        if (before is None or str(before).strip() == '') and after not in (None, ''):
            filled.append(wbx.cell(row=r, column=c).coordinate)
unchanged = []
for coord, expect in (('D3', '2000-01'), ('F3', '110101 2000 0101'), ('W3', '138-0013-800')):
    if str(wbx[coord].value) != expect:
        unchanged.append(coord)
if filled:
    fail += 1
    print('[X] %-22s 边界：竟然补写了空格！%s' % ('incomplete.xlsx', '、'.join(filled[:6])))
elif unchanged:
    fail += 1
    print('[X] %-22s 边界：缺内容的值被擅自改动了 %s' % ('incomplete.xlsx', '、'.join(unchanged)))
else:
    ok += 1
    print('[OK] %-22s 边界：信息不全只改写法、不补内容（改 %d 处）' % ('incomplete.xlsx', n))


# ---- 地址规则单元测试（回归本次踩的坑）----
import addr as AD

ADDR_CASES = [
    # (地址, 期望命中的问题类型集合, 说明)
    ('河南省新乡市长垣市恼里镇碱厂社区B排105号', set(), '「新乡市」不能被误判成重复字'),
    ('河南省辉县市百泉镇南关村456号', set(), '「辉县市」是县级市，不能误判重复字'),
    ('河南省市正阳县汝南埠镇岳城村曹埠村17-1',
     {'地址有重复字', '地址缺地级市', '地址没写到门牌号'}, '「河南省市」应报重复字（另缺市、无号）'),
    ('河南省鲁山县余堂村018号', {'地址缺地级市'}, '省后直接跟县 → 缺地级市'),
    ('北京市朝阳区建国路88号', set(), '直辖市不应要求地级市'),
    ('上海市浦东新区世纪大道1号', set(), '直辖市不应要求地级市'),
    ('鹿邑县太清宫镇徐小集', {'地址缺省份', '地址没写到门牌号'}, '缺省且无号'),
    ('河南省南阳市社旗县大冯营乡前赵庄1号\n', {'地址含换行/制表符'}, '含换行'),
    ('河南省南阳市唐河县昝岗乡白岗村顾庄三号', {'门牌号用中文数字'}, '中文数字门牌'),
]
for addr, expect, desc in ADDR_CASES:
    got = {k for _, k, _ in AD.check_home_addr(addr)}
    if got == expect:
        ok += 1
        print('[OK] 地址：%s' % desc)
    else:
        fail += 1
        print('[X] 地址：%s\n      %r 期望 %s 实际 %s' % (desc, addr, expect, got))

LEVEL_CASES = [
    ('河南省/开封市/通许县', True, '三级合规'),
    ('河南省/开封市', False, '两级 → 层级不全'),
    ('河南省', False, '一级 → 层级不全'),
    ('河南省/正阳县/慎水乡/王牌村陈岗10号', False, '四级 → 层级过多'),
]
for v, good, desc in LEVEL_CASES:
    got, _ = AD.check_region_level(v)
    if got == good:
        ok += 1
        print('[OK] 户口地层级：%s' % desc)
    else:
        fail += 1
        print('[X] 户口地层级：%s  实际 %s' % (desc, got))

# 清理临时产物（避免被误提交）
for _f in os.listdir(FIX):
    if _f.startswith('_fixed_') or _f.endswith('.tmp.xlsx'):
        try:
            os.remove(os.path.join(FIX, _f))
        except OSError:
            pass
print('清理临时文件完成')

print('\n通过 %d/%d' % (ok, ok + fail))
sys.exit(0 if fail == 0 else 1)
