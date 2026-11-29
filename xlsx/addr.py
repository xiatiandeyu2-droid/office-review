# -*- coding: utf-8 -*-
"""地址格式校验：户口所在地 / 生源地 / 家庭地址。"""
import re

PROVINCES = ('北京', '天津', '上海', '重庆', '河北', '山西', '辽宁', '吉林', '黑龙江',
             '江苏', '浙江', '安徽', '福建', '江西', '山东', '河南', '湖北', '湖南',
             '广东', '海南', '四川', '贵州', '云南', '陕西', '甘肃', '青海', '台湾',
             '内蒙古', '广西', '西藏', '宁夏', '新疆', '香港', '澳门')

# 省直管县级市（可不带地级市）
MUNICIPALITY = ('北京', '上海', '天津', '重庆', '香港', '澳门')

DIRECT_COUNTY = ('济源', '巩义', '兰考', '汝州', '滑县', '长垣', '邓州', '永城',
                 '固始', '鹿邑', '新蔡')

CN_NUM_TAIL = re.compile(r'[一二三四五六七八九十]+号$')
CITY_HEAD = re.compile(r'^[\u4e00-\u9fff]{2,8}?(市|自治州|地区|盟)')


def has_province(t):
    return any(t.startswith(p) for p in PROVINCES)


def no_ws(t):
    return re.sub(r'\s+', '', t)


def seg_count(t):
    return len([s for s in re.split(r'[/／]', t) if s.strip()])


def check_region_level(t, need=3):
    """户口所在地：应为 省/市/区 三级。"""
    n = seg_count(t)
    if n == need:
        return True, ''
    if n < need:
        return False, '只有 %d 级，应为省/市/区三级' % n
    return False, '有 %d 级，多了（户口所在地只写到区县）' % n


def check_source_level(t):
    """生源地：至少 省/市 两级。"""
    n = seg_count(t)
    if n >= 2:
        return True, ''
    return False, '只有 %d 级，至少要写到市（省/市）' % n


def check_home_addr(raw):
    """家庭地址：返回 [(级别, 问题, 说明)]。"""
    out = []
    if re.search(r'[\r\n\t]', raw):
        out.append(('error', '地址含换行/制表符', '应写成一行'))
    t = no_ws(raw)
    if re.search('省(?=市)', t):
        out.append(('error', '地址有重复字', '如「河南省市」多了个「市」，应为「河南省××市」'))
    if '/' in t or '／' in t:
        out.append(('error', '地址用了斜杠分隔', '家庭地址应写成连续地址，不用「/」'))
    if not has_province(t):
        out.append(('error', '地址缺省份', '要以省开头，如「河南省……」'))
    muni = any(t.startswith(m) for m in MUNICIPALITY)
    direct = muni or any(d in t for d in DIRECT_COUNTY)
    if has_province(t) and not direct:
        body = t
        for p in PROVINCES:
            if body.startswith(p):
                body = body[len(p):]
                break
        if body[:1] in ('省', '市'):
            body = body[1:]
        if not CITY_HEAD.match(body):
            out.append(('warn', '地址缺地级市',
                        '应写成「省+市+县/区+……」，如「河南省××市××县……」'))
    if '号' not in t:
        out.append(('error', '地址没写到门牌号', '要写到「××路××号××室」'))
    elif CN_NUM_TAIL.search(t):
        out.append(('warn', '门牌号用中文数字', '建议改成阿拉伯数字，如「7号」'))
    return out


def same_county(home, hukou):
    """家庭地址的区县 与 户口所在地的区县 是否一致。"""
    if not home or not hukou:
        return True
    parts = [s for s in re.split(r'[/／]', hukou) if s.strip()]
    if len(parts) < 2:
        return True
    county = parts[-1]
    core = re.sub(r'(区|县|市|旗)$', '', county)
    return core in home if core else True
