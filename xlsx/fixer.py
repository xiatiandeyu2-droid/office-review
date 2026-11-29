# -*- coding: utf-8 -*-
"""自动修正：只改「有唯一正确答案」的格式问题，改不动的留给人工。"""
import re
from datetime import datetime, date

CJK = re.compile('[\u4e00-\u9fff]')
FULL = str.maketrans('０１２３４５６７８９ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ'
                     'ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ＠．，－（）　',
                     '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ'
                     'abcdefghijklmnopqrstuvwxyz@.,-() ')
UNIT = '个|件|台|套|箱|只|片|根|米|吨|千克|公斤|克|升|毫升|包|盒|卷|张|把|支|块'
PHONE = re.compile(r'^1[3-9]\d{9}$')


def to_half(v):
    if not isinstance(v, str):
        return v
    return v.translate(FULL)


def clean_text(v):
    if not isinstance(v, str):
        return v
    t = v.replace('\u3000', ' ')
    return t.strip()


def fix_phone(v):
    """手机号：去空格/横线/括号、全角转半角，能凑成 11 位就修，否则不动。"""
    if v is None:
        return None, None
    t = re.sub(r'[\s\-()（）]', '', to_half(str(v)))
    if t.isdigit() and PHONE.match(t):
        if str(v) != t:
            return t, '手机号规整'
    return None, None


def fix_idcard(v):
    if v is None:
        return None, None
    t = re.sub(r'[\s\-]', '', to_half(str(v)))
    if re.fullmatch(r'\d{17}[\dXx]', t):
        t2 = t.upper()
        if str(v) != t2:
            return t2, '身份证去空格/末位大写'
    return None, None


def parse_date(v):
    """把各种写法解析成 date，失败返回 None。"""
    if isinstance(v, (datetime, date)):
        return v.date() if isinstance(v, datetime) else v
    if v is None:
        return None
    t = clean_text(to_half(str(v)))
    pats = [
        (r'^(\d{4})-(\d{1,2})-(\d{1,2})$', 3),
        (r'^(\d{4})/(\d{1,2})/(\d{1,2})$', 3),
        (r'^(\d{4})\.(\d{1,2})\.(\d{1,2})$', 3),
        (r'^(\d{4})年(\d{1,2})月(\d{1,2})日$', 3),
        (r'^(\d{4})(\d{2})(\d{2})$', 3),
    ]
    for pat, n in pats:
        m = re.match(pat, t)
        if m:
            try:
                y, mo, d = (int(x) for x in m.groups())
                return date(y, mo, d)
            except ValueError:
                return None
    return None


def fix_date(v):
    d = parse_date(v)
    if d is None:
        return None, None
    target = d.strftime('%Y-%m-%d')
    if str(v).strip() != target:
        return target, '日期统一为 YYYY-MM-DD'
    return None, None


def fix_time(v):
    if v is None:
        return None, None
    t = clean_text(to_half(str(v)))
    t = t.replace('~', '-').replace('—', '-').replace('到', '-')
    m = re.match(r'^(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})$', t)
    if m:
        h1, m1, h2, m2 = m.groups()
        new = '%02d:%s-%02d:%s' % (int(h1), m1, int(h2), m2)
        if str(v).strip() != new:
            return new, '时间补零、分隔符统一'
    return None, None


def fix_number(v, allow_unit=True):
    """金额/数量：去 ¥￥元、千分位逗号、单位，转成数字。"""
    if v is None or isinstance(v, (int, float)):
        return None, None
    t = clean_text(to_half(str(v)))
    t2 = t.replace(',', '').replace('，', '')
    t2 = re.sub(r'[¥￥]', '', t2)
    t2 = re.sub(r'\s*元\s*$', '', t2)
    if allow_unit:
        t2 = re.sub(r'\s*(?:%s)\s*$' % UNIT, '', t2)
    t2 = t2.strip()
    if re.fullmatch(r'-?\d+(\.\d+)?', t2):
        num = float(t2) if '.' in t2 else int(t2)
        if str(v).strip() != str(num):
            return num, '转成数字（去符号/单位/千分位）'
    return None, None


def fix_percent(v, target):
    """百分比统一：target='带%' 或 '小数'。"""
    if v is None:
        return None, None
    t = clean_text(to_half(str(v)))
    if target == '带%':
        if t.endswith('%'):
            return None, None
        if re.fullmatch(r'0?\.\d+', t):
            return '%.0f%%' % (float(t) * 100) if float(t) * 100 == int(float(t) * 100) \
                else '%s%%' % round(float(t) * 100, 2), '小数转百分比'
        if re.fullmatch(r'\d+(\.\d+)?', t):
            return t + '%', '补百分号'
    else:
        if t.endswith('%'):
            body = t[:-1]
            if re.fullmatch(r'\d+(\.\d+)?', body):
                val = float(body) / 100.0
                return (int(val) if val == int(val) else round(val, 4)), '百分比转小数'
    return None, None


def fix_enum(v, allowed):
    """枚举补全：值唯一前缀匹配字典项时才改（如 汉→汉族、男生→男）。"""
    if v is None or not isinstance(v, str):
        return None, None
    t = clean_text(to_half(str(v)))
    if t in allowed:
        return None, None
    cand = [a for a in allowed if a.startswith(t) and t]
    if len(cand) == 1:
        return cand[0], '补全为「%s」' % cand[0]
    return None, None


def fix_social(v, holders):
    if v is None:
        return None, None
    if clean_text(str(v)) in holders:
        return '', '清空（无账号应留空）'
    return None, None


def fix_generic_text(v):
    """通用：全角转半角、去首尾空格。"""
    if not isinstance(v, str):
        return None, None
    t = to_half(v)
    t = t.replace('\u3000', ' ')
    t2 = t.strip()
    t2 = re.sub(r'[ ]{2,}', ' ', t2)
    if t2 != v:
        return t2, '全角转半角/去多余空格'
    return None, None


SEP = re.compile(r'[\s/\\\-—_·,，、]+')
SUFFIX = ['专业', '在读', '在校', '年级', '类', '生']
ALIAS = {
    '政治面貌': {'团员': '共青团员', '党员': '中共党员', '预备党员': '中共预备党员',
                '群众': '群众', '无': '群众'},
    '宗教信仰': {'无': '无宗教信仰', '没有': '无宗教信仰', '不信教': '无宗教信仰'},
    '学生类别': {'本科': '本科', '专科': '专科', '专升本': '专升本', '中专': '中专'},
    '户口类别': {'城': '城镇', '乡': '农村', '农': '农村', '城镇户口': '城镇', '农村户口': '农村'},
    '性别': {'男生': '男', '女性': '女', '男孩': '男', '女孩': '女', 'm': '男', 'f': '女',
            'M': '男', 'F': '女'},
}


def norm_key(v):
    """把值压成"只剩内容"的形式，用于比对：去分隔符、空格、后缀词。"""
    t = clean_text(to_half(str(v)))
    t = SEP.sub('', t)
    for suf in SUFFIX:
        if t.endswith(suf) and len(t) > len(suf):
            t = t[:-len(suf)]
    return t


def build_index(allowed):
    """字典项 → 归一化索引（一个 key 可能对应多个值）。"""
    idx = {}
    for a in allowed:
        k = norm_key(a)
        idx.setdefault(k, []).append(a)
    return idx


def fix_by_content(v, allowed, label=''):
    """内容对、写法不规范时还原成标准值：
    ① 别名表直接映射 ② 去分隔符/后缀后与字典项完全一致 ③ 唯一包含匹配。
    """
    if v is None or not isinstance(v, str):
        return None, None
    t = clean_text(to_half(v))
    if t in allowed:
        return None, None
    alias = ALIAS.get(label, {})
    if t in alias and alias[t] in allowed:
        return alias[t], '别名还原为「%s」' % alias[t]
    key = norm_key(t)
    if not key:
        return None, None
    idx = build_index(allowed)
    if key in idx and len(idx[key]) == 1:
        target = idx[key][0]
        return target, '去掉分隔符/后缀，还原为「%s」' % target
    # 唯一包含匹配（如 "东校区" → "示例大学东校区"）
    cand = [a for a in allowed if norm_key(a).endswith(key) or norm_key(a).startswith(key)]
    if len(cand) == 1:
        return cand[0], '唯一匹配，还原为「%s」' % cand[0]
    return None, None


def fix_region(v, allowed):
    """地区：内容对但没写斜杠/写错分隔符时，还原成 /省/市/区。"""
    if v is None or not isinstance(v, str):
        return None, None
    t = clean_text(to_half(v))
    if not t:
        return None, None
    if t.startswith('/') and t in allowed:
        return None, None
    key = SEP.sub('', t)
    best = None
    for a in allowed:
        if SEP.sub('', a) == key:
            best = a
            break
    if best:
        return best.lstrip('/'), '地区补全分隔符为「%s」' % best.lstrip('/')
    # 只写到市/省：找唯一以它开头的字典项
    cand = [a for a in allowed if SEP.sub('', a).startswith(key)]
    if len(set(SEP.sub('', x) for x in cand)) == 1 and cand:
        return cand[0], '地区补全为「%s」' % cand[0]
    return None, None


ADMIN_SUFFIX = re.compile('(特别行政区|自治区|自治州|自治县|省|市|区|县|旗|盟)$')


def loose_key(v):
    """更宽松的键：去分隔符 + 逐级去掉行政后缀（河南南阳 ≡ 河南省/南阳市）。"""
    t = SEP.sub('', clean_text(to_half(str(v))))
    # 行政后缀出现在中间也要去掉：河南省南阳市 ≡ 河南南阳
    return re.sub('(特别行政区|自治区|自治州|自治县|省|市|区|县|旗|盟|街道|镇|乡)', '', t)


def fix_region_loose(v, allowed):
    """地区内容对、只是省/市/区后缀没写全时还原。"""
    if v is None or not isinstance(v, str):
        return None, None
    t = clean_text(to_half(v))
    if not t or (t.startswith('/') and t in allowed):
        return None, None
    key = loose_key(t)
    cand = [a for a in allowed if loose_key(a) == key]
    if len(cand) == 1:
        return cand[0].lstrip('/'), '地区按内容还原为「%s」' % cand[0].lstrip('/')
    # 前缀式：只写到市，找唯一更深一级
    cand2 = [a for a in allowed if loose_key(a).startswith(key)]
    if cand2 and len(set(loose_key(x) for x in cand2)) == 1:
        return cand2[0].lstrip('/'), '地区补全为「%s」' % cand2[0].lstrip('/')
    return None, None


# 个别列有固定的标准取值，内容对但写法不同就还原
COLUMN_ALIAS = {
    '既往病史': {'没有': '无', '无病史': '无', '否': '无', '没': '无', 'NONE': '无',
              '无。': '无', '无 ': '无'},
    '户口类别': {'城镇户口': '城镇', '农村户口': '农村'},
}


def fix_column_alias(v, field):
    if v is None or not isinstance(v, str):
        return None, None
    t = clean_text(to_half(v))
    m = COLUMN_ALIAS.get(field, {})
    if t in m:
        return m[t], '按标准填写为「%s」' % m[t]
    return None, None


def fix_region_prefix(v, allowed):
    """地址后面多写了门牌号/村组时，截到行政区（取最长且唯一的匹配）。"""
    if v is None or not isinstance(v, str):
        return None, None
    t = clean_text(to_half(v))
    if not t:
        return None, None
    if t.startswith('/') and t in allowed:
        return None, None
    key = SEP.sub('', t)
    cands = []
    for a in allowed:
        ak = SEP.sub('', a)
        if ak and key.startswith(ak):
            cands.append(a)
    if not cands:
        return None, None
    cands.sort(key=lambda x: -len(SEP.sub('', x)))
    best = cands[0]
    # 最长的不能有并列（避免 河南省/许昌市 vs 河南省/许昌市/魏都区 混淆时选错）
    if len(cands) > 1 and len(SEP.sub('', cands[1])) == len(SEP.sub('', best)):
        return None, None
    # 关键：原文 3 级以上时不能砍成 1-2 级（那是丢信息，不是规范化）
    orig_levels = len([p for p in t.split('/') if p.strip()])
    best_levels = len([p for p in best.split('/') if p.strip()])
    if orig_levels >= 3 and best_levels < 3:
        return None, None
    return best.lstrip('/'), '地址截到行政区「%s」' % best.lstrip('/')


PLACEHOLDER_COLS = ('电子信箱', 'QQ号', '微信号', '家庭电话')


def fix_placeholder_clear(v, field, holders, required=()):
    """非必填列写“无”时应留空；必填列不能清（清了就成缺填）。"""
    if v is None or not isinstance(v, str) or field not in PLACEHOLDER_COLS:
        return None, None
    if field in required:
        return None, None
    if clean_text(to_half(v)) in holders:
        return '', '非必填项写“无”应留空'
    return None, None


CN_NUM = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9, '十': 10}


def fix_xuezhi(v):
    """学制：4年 / 4年制 / 四 / 肆 → 4"""
    if v is None:
        return None, None
    t = clean_text(to_half(str(v)))
    m = re.match(r'^([四五六])(年|年制)?$', t)
    if m:
        return str(CN_NUM[m.group(1)]), '学制转数字'
    m = re.match(r'^(\d+)\s*年(制)?$', t)
    if m:
        return m.group(1), '学制转数字（去年/年制）'
    return None, None


def fix_date_cn(v):
    """2005年3月3号 → 2005-03-03（“号”当“日”）"""
    if not isinstance(v, str):
        return None, None
    t = clean_text(to_half(v))
    t2 = t.replace('号', '日')
    if t2 == t:
        return None, None
    d = parse_date(t2)
    if d is None:
        return None, None
    return d.strftime('%Y-%m-%d'), '日期“号”改“日”并统一'


def fix_edit1(v, allowed, label=''):
    """与字典项只差一个字（如 共青团团员→共青团员）时更正。"""
    if v is None or not isinstance(v, str):
        return None, None
    t = clean_text(to_half(v))
    if not t or t in allowed:
        return None, None
    near = []
    for a in allowed:
        if abs(len(a) - len(t)) > 1:
            continue
        if len(a) == len(t):
            if sum(1 for x, y in zip(a, t) if x != y) == 1:
                near.append(a)
        else:
            short, long_ = (t, a) if len(t) < len(a) else (a, t)
            for i in range(len(long_)):
                if long_[:i] + long_[i + 1:] == short:
                    near.append(a)
                    break
    if len(near) == 1:
        return near[0], '错一个字，按字典更正'
    return None, None


def fix_region_contains(v, allowed):
    """地区只写了市/区名（如 洛阳、卧龙区永安村）时，按唯一包含匹配还原。"""
    if v is None or not isinstance(v, str):
        return None, None
    t = clean_text(to_half(v))
    if not t:
        return None, None
    if t.startswith('/') and t in allowed:
        return None, None
    key = SEP.sub('', t)
    cands = [a for a in allowed if key and (key in SEP.sub('', a) or SEP.sub('', a) in key)]
    if not cands:
        return None, None
    # 取最长的字典项；必须唯一长度
    cands.sort(key=lambda x: -len(SEP.sub('', x)))
    best = cands[0]
    if len(cands) > 1 and len(SEP.sub('', cands[1])) == len(SEP.sub('', best)):
        return None, None
    if len(SEP.sub('', best)) <= 2:
        return None, None      # 太短的匹配不可靠
    # 原文 3 级以上（含村/组/号）时，不允许还原成 1-2 级（那是丢信息）
    orig_levels = len([p for p in t.split('/') if p.strip()])
    best_levels = len([p for p in best.split('/') if p.strip()])
    if orig_levels >= 3 and best_levels < 3:
        return None, None
    return best.lstrip('/'), '地区按内容还原为「%s」' % best.lstrip('/')


def fix_hukou_leibie(v):
    """户口类别：城市→城镇、乡村→农村"""
    if v is None or not isinstance(v, str):
        return None, None
    m = {'城市': '城镇', '城镇户口': '城镇', '非农': '城镇', '乡村': '农村',
         '农业户口': '农村', '农业': '农村'}
    t = clean_text(to_half(v))
    if t in m:
        return m[t], '户口类别归位'
    return None, None


def fix_grade(v):
    """现在年级：2024级 / 24级 → 2024。2404、大三 不动（需确认）。"""
    if v is None:
        return None, None
    t = clean_text(to_half(str(v)))
    m = re.match(r'^(20\d{2})\s*级$', t)
    if m:
        return m.group(1), '年级去「级」'
    m = re.match(r'^(\d{2})\s*级$', t)
    if m:
        return '20' + m.group(1), '年级补全为 20XX'
    return None, None


def edit1(a, b):
    """编辑距离是否为 1（多/少/错一个字）。"""
    if a == b or abs(len(a) - len(b)) > 1:
        return False
    if len(a) == len(b):
        return sum(1 for x, y in zip(a, b) if x != y) == 1
    short, long_ = (a, b) if len(a) < len(b) else (b, a)
    for i in range(len(long_)):
        if long_[:i] + long_[i + 1:] == short:
            return True
    return False


def fix_strip_suffix(v, allowed, suffixes=('专业',)):
    """去掉「专业/本科/专科」等后缀后再按内容匹配字典。"""
    if v is None or not isinstance(v, str):
        return None, None
    t = clean_text(to_half(v))
    if not t or t in allowed:
        return None, None
    for suf in suffixes:
        if t.endswith(suf) and len(t) > len(suf):
            base = t[:-len(suf)]
            if base in allowed:
                return base, '去掉后缀「%s」' % suf
            near = [a for a in allowed if edit1(t, a)]
            near2 = [a for a in allowed if edit1(base, a)]
            if len(near2) == 1:
                return near2[0], '去后缀后按字典更正'
            if len(near) == 1:
                return near[0], '按字典更正'
    return None, None


QQ_MAIL = re.compile(r'^(\d{5,12})\s*(?:@?q{2}(?:\.com)?|@q{2}\.)?$')


def fix_qq_email(v):
    """邮箱：只填了 QQ 号 / 缺 @ / 缺 .com 的，补成 ××××@example.com。"""
    if v is None:
        return None, None
    t = clean_text(to_half(str(v)))
    if not t or '@' in t and t.lower().endswith('@qq.com'):
        return None, None
    m = QQ_MAIL.match(t)
    if m:
        new = m.group(1) + '@qq.com'
        if new != t:
            return new, '补全为 %s' % new
    # 纯 QQ 号 + @qq（缺 .com）
    m = re.match(r'^(\d{5,12})@qq$', t, re.I)
    if m:
        return m.group(1) + '@qq.com', '补全 .com'
    return None, None


def fix_region_no_leading(v):
    """地区不要前导斜杠：/河南省/南阳市 → 河南省/南阳市"""
    if v is None or not isinstance(v, str):
        return None, None
    t = clean_text(to_half(v))
    if t.startswith('/'):
        new = t.lstrip('/')
        if new:
            return new, '去掉前导斜杠'
    return None, None


def fix_addr_clean(v):
    """家庭地址：去换行/制表符、合并空格、修「河南省市」这类重复字。"""
    if v is None or not isinstance(v, str):
        return None, None
    t = v
    t2 = re.sub(r'[\r\n\t]+', '', t)
    t2 = re.sub(r'[ ]{2,}', ' ', t2)
    t2 = re.sub('省市', '省', t2)
    t2 = t2.replace('/', '').replace('／', '')
    t2 = t2.strip()
    if t2 and t2 != t:
        return t2, '地址清理（换行/空格/重复字）'
    return None, None


def fix_source_from_hukou(v, hukou):
    """生源地填到县/区且与户口所在地一致时，直接用户口所在地的值覆盖。"""
    if not v or not hukou:
        return None, None
    t = clean_text(to_half(str(v)))
    h = clean_text(to_half(str(hukou)))
    levels = len([p for p in re.split(r'[/／]', t) if p.strip()])
    if levels < 3:
        return None, None
    if SEP.sub('', t) == SEP.sub('', h):
        if t != h:
            return h, '生源地与户口地相同，改为户口地写法'
        return None, None
    return None, None
