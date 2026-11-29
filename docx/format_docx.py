#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""format_docx —— 按模板批量改 .docx 格式（字体/字号/行距/缩进/对齐/段距/页边距）

只动格式，不动一个字。默认另存新文件，原文件保留。

用法:
  python format_docx.py 文件.docx --profile profiles/公文常用.json
  python format_docx.py 文件.docx -p profiles/公文常用.json --out 新.docx
  python format_docx.py 文件.docx -p profiles/公文常用.json --only font,size,line
  python format_docx.py 文件.docx -p profiles/公文常用.json --dry-run
  python format_docx.py 文件.docx -p profiles/公文常用.json --inplace   # 先备份 .bak

--only 可选：font,size,line,indent,align,bold,space,margins,color
"""
import argparse
import json
import os
import re
import shutil
import sys
import zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

def q(tag):
    return '{%s}%s' % (W, tag)

PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl',
             'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens',
             'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN',
             'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing',
             'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
             'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange']

RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike',
             'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish',
             'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight',
             'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang',
             'eastAsianLayout', 'specVanish', 'oMath']


def ordered_set(parent, tag, attrs, order):
    """按 OOXML 顺序插入/更新子元素，避免 Word 报错。"""
    name = tag
    for child in parent.findall(q(name)):
        parent.remove(child)
    el = etree.Element(q(name))
    for k, v in attrs.items():
        el.set(q(k) if not k.startswith('{') else k, str(v))
    idx = order.index(name) if name in order else len(order)
    pos = len(parent)
    for i, child in enumerate(parent):
        cname = child.tag.split('}')[-1]
        if cname in order and order.index(cname) > idx:
            pos = i
            break
    parent.insert(pos, el)
    return el


def ensure(parent, tag, order):
    el = parent.find(q(tag))
    if el is None:
        el = ordered_set(parent, tag, {}, order)
    return el


def pt2twip(pt):
    return int(round(float(pt) * 20))


def cm2twip(cm):
    return int(round(float(cm) / 2.54 * 1440))


HEADING_ROLES = ('h1', 'h2', 'h3', 'title')


def _looks_heading(t):
    """模板规则命中的标题角色再校验一次：像正文的句子不算标题。"""
    if len(t) > 40 or t.endswith('。') or t.endswith('；'):
        return False
    if '，' in t or '。' in t:
        return False
    return True


def role_of(text, rules, default='body'):
    t = text.strip()
    for r in rules:
        if re.search(r['match'], t):
            role = r['role']
            if role in HEADING_ROLES and not _looks_heading(t):
                continue
            return role
    return default


def is_fahao(t):
    return bool(re.match(r'^[\u4e00-\u9fa5]{1,12}[〔\[（(]\s*20\d{2}\s*[〕\]）)]\s*\d+\s*号\s*$', t))


def is_zhusong(t):
    if not t.endswith('：') or len(t) > 80:
        return False
    if t.startswith(('附件', '抄送', '主题词')):
        return False
    return '：' not in t[:4]


def is_title(t):
    if len(t) > 80 or len(t) < 4:
        return False
    core = re.sub(r'[（(][^）)]{1,12}[）)]\s*$', '', t)
    if re.search(r'(通知|通报|请示|报告|批复|意见|决定|办法|函|纪要|总结|方案|计划|要点|安排|规划|细则|规定|制度)\s*$', core):
        return True
    # 论文/研究类题目：主标题或“主标题——副标题”
    tail = re.split(r'——|--|—', core)[-1]
    if re.search(r'(研究|设计|分析|系统|方法|应用|实践|对策|路径|机制|评价|模型|算法|实现|探讨|调查)\s*$', tail.strip()):
        return True
    if '——' in t and len(t) <= 50:
        return True
    return t.startswith('关于') and len(t) <= 80


def is_attachment_line(t):
    return bool(re.match(r'^附件\s*\d*\s*[：:]?', t)) and len(t) < 40


def is_chaosong(t):
    return bool(re.match(r'^(抄送|抄报)[：:]', t))


def toc_paragraphs(doc_root):
    """返回目录域内段落的序号集合（1 起）。

    注意：lxml 每次遍历都会生成新的代理对象，id() 不稳定，必须用序号定位。
    """
    out = set()
    body = doc_root.find(q('body'))
    if body is None:
        return out
    depth, in_toc = 0, False
    for i, p in enumerate(body.iter(q('p')), 1):
        instr = ''.join(x.text or '' for x in p.iter(q('instrText')))
        kinds = [f.get(q('fldCharType')) for f in p.iter(q('fldChar'))]
        if instr.strip().upper().startswith('TOC'):
            in_toc = True
        if in_toc:
            out.add(i)
        for k in kinds:
            if k == 'begin':
                depth += 1
            elif k == 'end':
                depth -= 1
        if in_toc and depth <= 0 and 'end' in kinds:
            in_toc = False
    return out


def classify(paras, profile, toc_idx=None):
    """先按模板 rules，再叠加公文要素识别（红头/发文字号/标题/主送/附件/抄送）。"""
    rules = profile.get('rules', [])
    roles = profile['roles']
    out, title_done, seen_nonempty = [], False, 0
    toc_idx = toc_idx or set()
    for _n, p in enumerate(paras, 1):
        text = ''.join(t.text or '' for t in p.iter(q('t')))
        t = text.strip()
        if _n in toc_idx:
            out.append((p, 'toc', text))     # 目录项保持原样，不按标题改
            continue
        role = role_of(text, rules, 'body')
        if role == 'label' and len(t) >= 40:
            role = 'body'

        in_table = p.getparent().tag == q('tc')
        has_field = p.find('.//' + q('instrText')) is not None or p.find('.//' + q('fldChar')) is not None
        if t and not in_table and not has_field and role == 'body':
            if seen_nonempty == 0 and t.endswith('文件') and len(t) <= 24:
                role = 'hongtou'
            elif is_fahao(t):
                role = 'fahao'
            elif is_chaosong(t):
                role = 'chaosong'
            elif is_attachment_line(t) and role == 'body':
                role = 'attachment'
            elif (not title_done and seen_nonempty <= 3 and 4 <= len(t) <= 40
                  and re.search(r'(记录|纪要|简报|报告|总结|方案|意见|通知|请示|函|安排|计划|要点|论文|设计|研究|分析|系统|实现|应用)\s*$', t)):
                role = 'title'
                title_done = True
            elif (not title_done and seen_nonempty <= 2 and len(t) <= 8 and 'h1' in roles
                  and p.find(q('pPr')) is not None
                  and p.find(q('pPr')).find(q('jc')) is not None
                  and p.find(q('pPr')).find(q('jc')).get(q('val')) == 'center'):
                role = 'h1'          # 封面首行（校名/机构名），居中短行
            elif (not title_done and seen_nonempty <= 3 and 8 <= len(t) <= 40
                  and (p.find(q('pPr')) is not None and p.find(q('pPr')).find(q('jc')) is not None
                       and p.find(q('pPr')).find(q('jc')).get(q('val')) == 'center')):
                role = 'title'
                title_done = True
            elif is_title(t) and not title_done:
                role = 'title'
                title_done = True
            elif is_zhusong(t) and role == 'body' and title_done:
                role = 'zhusong'
            seen_nonempty += 1

        if in_table:
            role = 'body'          # 表格内一律按正文处理，避免版记/标题角色把单元格字号改乱
        if role not in roles:
            role = 'body'
        out.append((p, role, text))
    return out


def apply_run(run, conf, only):
    rpr = run.find(q('rPr'))
    if rpr is None:
        rpr = etree.Element(q('rPr'))
        run.insert(0, rpr)
    if 'font' in only:
        ordered_set(rpr, 'rFonts', {
            'ascii': conf.get('font_ascii') or conf.get('font', ''),
            'hAnsi': conf.get('font_ascii') or conf.get('font', ''),
            'eastAsia': conf.get('font', ''),
            'cs': conf.get('font_ascii') or conf.get('font', ''),
            'hint': 'eastAsia'}, RPR_ORDER)
    if 'size' in only and conf.get('size_pt'):
        v = int(round(float(conf['size_pt']) * 2))
        ordered_set(rpr, 'sz', {'val': v}, RPR_ORDER)
        ordered_set(rpr, 'szCs', {'val': v}, RPR_ORDER)
    if 'bold' in only:
        for tag in ('b', 'bCs'):
            for el in rpr.findall(q(tag)):
                rpr.remove(el)
        if conf.get('bold'):
            ordered_set(rpr, 'b', {}, RPR_ORDER)
            ordered_set(rpr, 'bCs', {}, RPR_ORDER)
    if 'color' in only and conf.get('color'):
        ordered_set(rpr, 'color', {'val': conf['color']}, RPR_ORDER)


def apply_para(p, conf, only, options):
    ppr = p.find(q('pPr'))
    if ppr is None:
        ppr = etree.Element(q('pPr'))
        p.insert(0, ppr)

    if 'line' in only or 'space' in only:
        attrs = {}
        sp = ppr.find(q('spacing'))
        if sp is not None:
            attrs = dict((k.split('}')[-1], v) for k, v in sp.attrib.items())
        line = conf.get('line') or {}
        if 'line' in only:
            lpt = line.get('pt')
            ltw = line.get('line')
            if lpt:
                attrs['line'] = pt2twip(lpt)
                attrs['lineRule'] = line.get('rule', 'exact')
            elif ltw:
                attrs['line'] = int(round(float(ltw)))
                attrs['lineRule'] = line.get('rule', 'auto')
        if 'space' in only:
            attrs['before'] = pt2twip(conf.get('space_before_pt', 0))
            attrs['after'] = pt2twip(conf.get('space_after_pt', 0))
            for k in ('beforeLines', 'afterLines', 'beforeAutospacing', 'afterAutospacing'):
                attrs.pop(k, None)
        if attrs:
            ordered_set(ppr, 'spacing', attrs, PPR_ORDER)

    if 'indent' in only:
        chars = conf.get('first_line_chars')
        if chars is None:
            chars = 2
        size = float(conf.get('size_pt') or 16)
        attrs = {}
        old = ppr.find(q('ind'))
        if old is not None:
            attrs = dict((k.split('}')[-1], v) for k, v in old.attrib.items())
        for k in ('firstLine', 'firstLineChars', 'hanging', 'hangingChars'):
            attrs.pop(k, None)
        if options.get('clear_left_indent'):
            for k in ('left', 'leftChars'):
                attrs.pop(k, None)
        if float(chars) > 0:
            attrs['firstLineChars'] = int(round(float(chars) * 100))
            attrs['firstLine'] = int(round(float(chars) * size * 20))
        else:
            attrs['firstLine'] = 0
            attrs['firstLineChars'] = 0
        ordered_set(ppr, 'ind', attrs, PPR_ORDER)

    if 'align' in only and conf.get('align'):
        ordered_set(ppr, 'jc', {'val': conf['align']}, PPR_ORDER)

    if options.get('clear_highlight'):
        for el in ppr.findall(q('rPr')):
            for h in el.findall(q('highlight')):
                el.remove(h)


def apply_doc(doc_root, profile, only, options):
    body = doc_root.find(q('body'))
    counts = {}
    toc_idx = toc_paragraphs(doc_root)
    for p, role, text in classify(body.iter(q('p')), profile, toc_idx):
        if role == 'toc':
            continue
        if not options.get('apply_to_tables', True):
            anc = p.getparent()
            while anc is not None and anc.tag != q('tbl'):
                anc = anc.getparent()
            if anc is not None:
                continue
        conf = profile['roles'][role]
        in_table = False
        anc = p.getparent()
        while anc is not None and anc.tag not in (q('tc'), q('body')):
            anc = anc.getparent()
        if anc is not None and anc.tag == q('tc'):
            in_table = True
        # 表格内：只统一字体字号，不动缩进对齐（单元格缩进会错位）
        run_only = only if not in_table else (only - {'bold', 'align', 'indent'})
        apply_para(p, conf, only if not in_table else (only & {'color'}), options)
        for run in p.iter(q('r')):
            if run.find(q('t')) is None:
                continue
            apply_run(run, conf, run_only)
        counts[role] = counts.get(role, 0) + 1

    page = profile.get('page')
    if page and 'margins' in only:
        for sect in body.iter(q('sectPr')):
            if page.get('width_twips') and page.get('height_twips'):
                ordered_set(sect, 'pgSz', {'w': page['width_twips'], 'h': page['height_twips'],
                                           'orient': 'portrait'}, ['footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar'])
            if page.get('margins_twips'):
                m = page['margins_twips']
                ordered_set(sect, 'pgMar', {
                    'top': m.get('top', 1440), 'right': m.get('right', 1800),
                    'bottom': m.get('bottom', 1440), 'left': m.get('left', 1800),
                    'header': m.get('header', 851), 'footer': m.get('footer', 992),
                    'gutter': 0}, ['footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar'])
    return counts


PUNCT_MAP = {',': '，', ';': '；', ':': '：', '?': '？', '!': '！',
             '(': '（', ')': '）'}


def fix_punct(root):
    """中文语境下的英文标点换成全角，合并连续标点。返回改动处数。"""
    n = 0
    for t in root.iter(q('t')):
        if not t.text:
            continue
        old = t.text
        new = old
        # 汉字之间的英文标点
        for a, b in PUNCT_MAP.items():
            new = re.sub(r'(?<=[\u4e00-\u9fff])' + re.escape(a) + r'(?=[\u4e00-\u9fff])', b, new)
        # 汉字后紧跟英文逗号/句点再接汉字
        new = re.sub(r'(?<=[\u4e00-\u9fff])\.(?=[\u4e00-\u9fff])', '。', new)
        # 连续标点合并
        new = re.sub(r'([，。；：])\1+', r'\1', new)
        new = re.sub(r'[，]{2,}', '，', new)
        if new != old:
            t.text = new
            n += 1
    return n


def normalize_tables(root, profile):
    """表格规范化：宽度 100%、表头加粗、表内字号统一。"""
    body_size = profile.get('roles', {}).get('body', {}).get('size_pt', 16)
    count = 0
    for tbl in root.iter(q('tbl')):
        tblpr = tbl.find(q('tblPr'))
        if tblpr is None:
            tblpr = etree.Element(q('tblPr'))
            tbl.insert(0, tblpr)
        ordered_set(tblpr, 'tblW', {'w': 5000, 'type': 'pct'},
                    ['tblStyle', 'tblpPr', 'tblOverlap', 'bidiVisual', 'tblStyleRowBandSize',
                     'tblStyleColBandSize', 'tblW', 'jc', 'tblCellSpacing', 'tblInd', 'tblBorders',
                     'shd', 'tblLayout', 'tblCellMar', 'tblLook'])
        for ri, tr in enumerate(tbl.findall(q('tr'))):
            for r in tr.iter(q('r')):
                rpr = r.find(q('rPr'))
                if rpr is None:
                    rpr = etree.Element(q('rPr'))
                    r.insert(0, rpr)
                v = int(round(float(body_size) * 2))
                ordered_set(rpr, 'sz', {'val': v}, RPR_ORDER)
                ordered_set(rpr, 'szCs', {'val': v}, RPR_ORDER)
                if ri == 0:
                    ordered_set(rpr, 'b', {}, RPR_ORDER)
                    ordered_set(rpr, 'bCs', {}, RPR_ORDER)
        count += 1
    return count


FOOTER_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml'
FOOTER_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

# 让 lxml 用 r: 前缀输出关系属性（Word 更认这个写法）
for _p, _u in (('r', R_NS), ('w', W if 'W' in globals() else 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')):
    try:
        etree.register_namespace(_p, _u)
    except Exception:
        pass


# Windows/Office 自带、没必要内嵌的通用字体（嵌了只会把文档撑大）
COMMON_FONTS = {
    '宋体', 'SimSun', '新宋体', 'NSimSun', '黑体', 'SimHei', '微软雅黑', 'Microsoft YaHei',
    '仿宋', 'FangSong', '楷体', 'KaiTi', '等线', 'DengXian', '宋体-简', '黑体-简',
    'Times New Roman', 'Calibri', 'Arial', 'Cambria', 'Consolas', 'Courier New',
    'Symbol', 'Wingdings', 'Segoe UI', 'Verdana', 'Georgia',
}

FONT_CT = 'application/vnd.openxmlformats-officedocument.obfuscatedFont'
FONT_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font'


def _font_key(guid_hex):
    return bytes.fromhex(guid_hex.replace('-', ''))[::-1]


def _obfuscate(ttf, guid_hex):
    key = _font_key(guid_hex)
    head = bytearray(ttf[:32])
    for i in range(32):
        head[i] ^= key[i % 16]
    return bytes(head) + ttf[32:]


def _ttc_first_face(data):
    """从 .ttc 字体集合里取出第一个字体，拼成独立 .ttf（Word 只认单字体）。"""
    import struct
    if data[:4] != b'ttcf':
        return data
    try:
        num = struct.unpack('>I', data[8:12])[0]
        if num < 1:
            return data
        off = struct.unpack('>I', data[12:16])[0]
        num_tables = struct.unpack('>H', data[off + 4:off + 6])[0]
        records = []
        for i in range(num_tables):
            p0 = off + 12 + i * 16
            tag, chk, toff, tlen = struct.unpack('>4sIII', data[p0:p0 + 16])
            records.append((tag, chk, toff, tlen))
        head = data[off:off + 12]
        out = bytearray(head)
        data_start = 12 + num_tables * 16
        body = bytearray()
        for tag, chk, toff, tlen in records:
            pad = (-len(body)) % 4
            body += b'\x00' * pad
            out += struct.pack('>4sIII', tag, chk, data_start + len(body), tlen)
            body += data[toff:toff + tlen]
        return bytes(out) + bytes(body)
    except Exception:
        return data


def _cmap_codepoints(ttf):
    """解析 cmap，返回字体覆盖的码位集合（支持 format 4 / 12）。"""
    import struct
    ttf = _ttc_first_face(ttf)
    try:
        num = struct.unpack('>H', ttf[4:6])[0]
        cmap_off = None
        for i in range(num):
            off = 12 + i * 16
            if ttf[off:off + 4] == b'cmap':
                cmap_off = struct.unpack('>I', ttf[off + 8:off + 12])[0]
                break
        if cmap_off is None:
            return None
        n = struct.unpack('>H', ttf[cmap_off + 2:cmap_off + 4])[0]
        cps = set()
        for i in range(n):
            rec = cmap_off + 4 + i * 8
            pid, eid, sub = struct.unpack('>HHI', ttf[rec:rec + 8])
            if pid not in (0, 3):
                continue
            base = cmap_off + sub
            fmt = struct.unpack('>H', ttf[base:base + 2])[0]
            if fmt == 4:
                segx2 = struct.unpack('>H', ttf[base + 6:base + 8])[0]
                seg = segx2 // 2
                ends = base + 14
                starts = ends + segx2 + 2
                for k in range(seg):
                    e = struct.unpack('>H', ttf[ends + k * 2:ends + k * 2 + 2])[0]
                    s0 = struct.unpack('>H', ttf[starts + k * 2:starts + k * 2 + 2])[0]
                    if s0 == 0xFFFF:
                        continue
                    for cp in range(s0, min(e, 0xFFFE) + 1):
                        cps.add(cp)
            elif fmt == 12:
                ngroups = struct.unpack('>I', ttf[base + 12:base + 16])[0]
                for k in range(ngroups):
                    g = base + 16 + k * 12
                    s0, e, _g = struct.unpack('>III', ttf[g:g + 12])
                    for cp in range(s0, min(e, 0x10FFFF) + 1):
                        cps.add(cp)
        return cps
    except Exception:
        return None


def _missing_chars(ttf, text):
    cps = _cmap_codepoints(ttf)
    if cps is None:
        return None
    need = set(ord(c) for c in text if not c.isspace())
    return sorted(need - cps)


def substitute_fonts(root, data, mapping):
    """按 OLD=NEW 替换字体名：直接改 root 里的 rFonts，并替换其他部件里的字符串。"""
    if not mapping:
        return 0
    n = 0
    for rf in root.iter(q('rFonts')):
        for k in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
            v = rf.get(q(k))
            if v in mapping:
                rf.set(q(k), mapping[v])
                n += 1
    for name in list(data.keys()):
        if name == 'word/document.xml':
            continue
        if not (name.startswith('word/') and name.endswith('.xml')):
            continue
        raw = data[name].decode('utf-8', 'ignore')
        m2 = 0
        for old, new in mapping.items():
            if old in raw:
                m2 += raw.count(old)
                raw = raw.replace(old, new)
        if m2:
            data[name] = raw.encode('utf-8')
            n += m2
    return n


def embed_fonts(data, font_dir, embed_all=False):
    """把文档用到的字体真正内嵌（生成 odttf），返回 (成功数, 跳过原因)。"""
    import uuid
    if not os.path.isdir(font_dir):
        return 0, '没有字体缓存目录：%s' % font_dir
    root = etree.fromstring(data['word/document.xml'])
    # 按字体分别收集它实际要渲染的文字（英文字体不该被要求覆盖中文）
    font_text = {}
    for r in root.iter(q('r')):
        rpr = r.find(q('rPr'))
        if rpr is None:
            continue
        rf = rpr.find(q('rFonts'))
        if rf is None:
            continue
        txt = ''.join(t.text or '' for t in r.iter(q('t')))
        if not txt.strip():
            continue
        latin = ''.join(c for c in txt if ord(c) < 0x2E80)
        for k in ('ascii', 'hAnsi', 'cs'):
            name = rf.get(q(k))
            if name and latin:
                font_text[name] = font_text.get(name, '') + latin
        name = rf.get(q('eastAsia'))
        if name:
            font_text[name] = font_text.get(name, '') + txt
    for part in list(data.keys()):
        if re.match(r'^word/(header|footer)\d*\.xml$', part):
            try:
                hf = etree.fromstring(data[part])
            except Exception:
                continue
            for r in hf.iter(q('r')):
                rpr = r.find(q('rPr'))
                if rpr is None:
                    continue
                rf = rpr.find(q('rFonts'))
                if rf is None:
                    continue
                txt = ''.join(t.text or '' for t in r.iter(q('t')))
                if not txt.strip():
                    continue
                latin = ''.join(c for c in txt if ord(c) < 0x2E80)
                for k in ('ascii', 'hAnsi', 'cs'):
                    name = rf.get(k and q(k))
                    if name and latin:
                        font_text[name] = font_text.get(name, '') + latin
                name = rf.get(q('eastAsia'))
                if name:
                    font_text[name] = font_text.get(name, '') + txt
    used = set()
    for rf in root.iter(q('rFonts')):
        for k in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
            v = rf.get(q(k))
            if v:
                used.add(v)
    if not used:
        return 0, '文档没有显式指定字体'

    # 现有 fontTable
    ft_name = 'word/fontTable.xml'
    if ft_name in data:
        ft = etree.fromstring(data[ft_name])
    else:
        ft = etree.Element(q('fonts'), nsmap={'w': W})
    embedded = set()
    for f in ft.findall(q('font')):
        for ch in f:
            if ch.tag.split('}')[-1].startswith('embed'):
                embedded.add(f.get(q('name')))

    rels_name = 'word/_rels/fontTable.xml.rels'
    rels = data.get(rels_name, b'').decode('utf-8')
    if not rels:
        rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '</Relationships>')

    ct = data['[Content_Types].xml'].decode('utf-8')
    done, skipped, total = 0, [], 0
    idx = 0
    skipped_common = []
    for name in sorted(used):
        if name in embedded:
            continue
        if not embed_all and name in COMMON_FONTS:
            skipped_common.append(name)
            continue
        path_ttf = None
        for ext in ('.ttf', '.otf', '.ttc'):
            cand = os.path.join(font_dir, name + ext)
            if os.path.isfile(cand):
                path_ttf = cand
                break
        if path_ttf is None:
            skipped.append(name)
            continue
        with open(path_ttf, 'rb') as fh:
            ttf = _ttc_first_face(fh.read())
        missing = _missing_chars(ttf, font_text.get(name, ''))
        if missing:
            skipped.append('%s（缺 %d 字，疑为子集字体）' % (name, len(missing)))
            continue
        guid = str(uuid.uuid4()).upper()
        blob = _obfuscate(ttf, guid)
        idx += 1
        part = 'word/fonts/font%d.odttf' % idx
        data[part] = blob
        total += len(blob)

        # fontTable 条目
        node = None
        for f in ft.findall(q('font')):
            if f.get(q('name')) == name:
                node = f
                break
        if node is None:
            node = etree.SubElement(ft, q('font'))
            node.set(q('name'), name)
        used_ids = set(re.findall(r'Id="rId(\d+)"', rels))
        nxt = 1
        while str(nxt) in used_ids:
            nxt += 1
        rid = 'rId%d' % nxt
        reg = etree.SubElement(node, q('embedRegular'))
        reg.set(q('fontKey'), '{%s}' % guid)
        reg.set('{%s}id' % R_NS, rid)
        rels = rels.replace('</Relationships>',
                            '<Relationship Id="%s" Type="%s" Target="fonts/font%d.odttf"/></Relationships>'
                            % (rid, FONT_REL, idx))
        if part not in ct:
            ct = ct.replace('</Types>',
                            '<Override PartName="/%s" ContentType="%s"/></Types>' % (part, FONT_CT))
        done += 1

    data[ft_name] = etree.tostring(ft, xml_declaration=True, encoding='UTF-8', standalone=True)
    data[rels_name] = rels.encode('utf-8')
    data['[Content_Types].xml'] = ct.encode('utf-8')

    # settings.xml 打开“嵌入 TrueType 字体”
    sn = 'word/settings.xml'
    if sn in data:
        st = data[sn].decode('utf-8')
        if 'embedTrueTypeFonts' not in st:
            st = st.replace('</w:settings>', '<w:embedTrueTypeFonts/></w:settings>')
            data[sn] = st.encode('utf-8')
    total_mb = total / 1024.0 / 1024.0
    notes = []
    if skipped_common:
        notes.append('通用字体未内嵌（系统自带，嵌了只会变大）：' + '、'.join(skipped_common))
    if skipped:
        notes.append('缺字体文件：' + '、'.join(skipped))
    if total_mb > 15:
        notes.append('内嵌后体积约 %.1f MB，偏大（可只嵌必需字体，或去掉 --embed-fonts）' % total_mb)
    return done, '；'.join(notes)


def set_doc_defaults(data, profile, only):
    """把模板正文的字体字号写进 styles.xml 的 docDefaults，避免新建段落回退。"""
    if not ({'font', 'size'} & set(only)):
        return False
    name = 'word/styles.xml'
    if name not in data:
        return False
    body = profile.get('roles', {}).get('body', {})
    font = body.get('font')
    size = body.get('size_pt')
    root = etree.fromstring(data[name])
    ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    def qq(t):
        return '{%s}%s' % (ns, t)
    dd = root.find(qq('docDefaults'))
    if dd is None:
        dd = etree.SubElement(root, qq('docDefaults'))
        root.remove(dd)
        root.insert(0, dd)
    rprd = dd.find(qq('rPrDefault'))
    if rprd is None:
        rprd = etree.SubElement(dd, qq('rPrDefault'))
    rpr = rprd.find(qq('rPr'))
    if rpr is None:
        rpr = etree.SubElement(rprd, qq('rPr'))
    if font:
        for tag in ('rFonts',):
            for el in rpr.findall(qq(tag)):
                rpr.remove(el)
        el = etree.Element(qq('rFonts'))
        ascii_font = body.get('font_ascii') or font
        for k, v in (('ascii', ascii_font), ('hAnsi', ascii_font), ('eastAsia', font), ('cs', ascii_font)):
            el.set(qq(k), v)
        rpr.insert(0, el)
    if size:
        v = int(round(float(size) * 2))
        for tag in ('sz', 'szCs'):
            for e2 in rpr.findall(qq(tag)):
                rpr.remove(e2)
            e3 = etree.Element(qq(tag))
            e3.set(qq('val'), str(v))
            rpr.append(e3)
    data[name] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    return True


def add_page_number(root, data, conf):
    """在页脚插入 PAGE 域（公文页码）。已有页脚则追加一段，不覆盖原内容。"""
    ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    align = conf.get('align', 'center')
    size = int(round(float(conf.get('size_pt', 14)) * 2))
    font = conf.get('font', '宋体')

    para = ('<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="%s"/></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:ascii="%s" w:eastAsia="%s"/><w:sz w:val="%d"/></w:rPr>'
            '<w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:r><w:t>1</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>') % (align, font, font, size)

    existing = [n for n in data if n.startswith('word/footer') and n.endswith('.xml')]
    if existing:
        name = existing[0]
        raw = data[name].decode('utf-8')
        if 'PAGE' in raw:
            return False                      # 已有页码，不重复加
        if '</w:ftr>' in raw:
            raw = raw.replace('</w:ftr>', para + '</w:ftr>')
        else:
            raw = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<w:ftr xmlns:w="%s">%s</w:ftr>' % (ns, para))
        data[name] = raw.encode('utf-8')
    else:
        name = 'word/footer1.xml'
        data[name] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                      '<w:ftr xmlns:w="%s">%s</w:ftr>' % (ns, para)).encode('utf-8')

    rels_name = 'word/_rels/document.xml.rels'
    rels = data.get(rels_name, b'').decode('utf-8')
    if not rels:
        rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '</Relationships>')
    target = name.split('/')[-1]

    # 优先沿用正文里已引用的 rId（避免引用了不存在的 rId 时把文档弄坏）
    rid = None
    for sect in root.iter(q('sectPr')):
        ref = sect.find(q('footerReference'))
        if ref is not None:
            rid = ref.get('{%s}id' % R_NS)
            break
    if rid and ('Id="%s"' % rid) in rels:
        pass
    elif rid:
        rels = rels.replace('</Relationships>',
                            '<Relationship Id="%s" Type="%s" Target="%s"/></Relationships>'
                            % (rid, FOOTER_REL, target))
    else:
        m = re.search(r'Id="(rId\d+)"[^>]*Target="%s"' % re.escape(target), rels)
        if m:
            rid = m.group(1)
        else:
            used = set(re.findall(r'Id="rId(\d+)"', rels))
            n = 1
            while str(n) in used:
                n += 1
            rid = 'rId%d' % n
            rels = rels.replace('</Relationships>',
                                '<Relationship Id="%s" Type="%s" Target="%s"/></Relationships>'
                                % (rid, FOOTER_REL, target))
    data[rels_name] = rels.encode('utf-8')

    ct = data['[Content_Types].xml'].decode('utf-8')
    if '/word/footer' not in ct or 'footer+xml' not in ct:
        ct = ct.replace('</Types>',
                        '<Override PartName="/%s" ContentType="%s"/></Types>' % (name, FOOTER_CT))
        data['[Content_Types].xml'] = ct.encode('utf-8')

    for sect in root.iter(q('sectPr')):
        if sect.find(q('footerReference')) is None:
            ref = etree.Element(q('footerReference'))
            ref.set(q('type'), 'default')
            ref.set('{%s}id' % R_NS, rid)
            sect.insert(0, ref)
    return True


def _convert_legacy_doc(src):
    """老 .doc 先临时转 .docx 再套版；返回 (可处理路径, 说明)。"""
    try:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import check_docx as CD
        new_path, note = CD.convert_doc_to_docx(src)
        if new_path:
            return new_path, note
        return None, note
    except Exception as e:
        return None, '转换失败：%s' % e


def main():
    ap = argparse.ArgumentParser(description='按模板改 .docx 格式（不改文字）')
    ap.add_argument('files', nargs='+')
    ap.add_argument('-p', '--profile', required=True, help='格式模板 JSON')
    ap.add_argument('-o', '--out', help='输出文件（单个输入时可用）')
    ap.add_argument('--inplace', action='store_true', help='原地修改（自动备份 .bak）')
    ap.add_argument('--only', default='font,size,line,indent,align,bold,space,margins,color',
                    help='只改这些方面，逗号分隔')
    ap.add_argument('--dry-run', action='store_true', help='只显示会怎么改，不写文件')
    ap.add_argument('--embed-all', action='store_true', help='通用字体也内嵌（文件会很大）')
    ap.add_argument('--force', action='store_true', help='允许覆盖已存在的输出文件')
    ap.add_argument('--add-page-number', action='store_true', help='顺带在页脚加居中页码（PAGE 域）')
    ap.add_argument('--embed-fonts', action='store_true', help='把用到的字体真正内嵌进文档（odttf）')
    ap.add_argument('--font-substitute', action='append', default=[],
                    help='字体替换，如 仿宋_GB2312=仿宋（可重复），常用于把缺失字体换成可内嵌的系统字体')
    ap.add_argument('--font-dir', default=os.path.join(os.path.dirname(os.path.abspath(__file__)), 'fonts_cache'),
                    help='字体缓存目录（默认脚本旁 fonts_cache）')
    ap.add_argument('--fix-punct', action='store_true', help='中文里的英文标点转全角、合并连续标点')
    ap.add_argument('--normalize-tables', action='store_true', help='表格宽度 100%%、表头加粗、表内字号统一')
    ap.add_argument('--clear-highlight', action='store_true', help='顺带清掉底纹')
    ap.add_argument('--no-tables', action='store_true', help='不改表格里的段落')
    args = ap.parse_args()

    only = set(x.strip() for x in args.only.split(',') if x.strip())
    with open(args.profile, encoding='utf-8') as fh:
        profile = json.load(fh)
    options = dict(profile.get('options', {}))
    if args.clear_highlight:
        options['clear_highlight'] = True
    options['apply_to_tables'] = not args.no_tables

    for src in args.files:
        try:
            with open(src, 'rb') as _h:
                _head = _h.read(8)
        except Exception:
            _head = b''
        if _head[:4] == b'\xd0\xcf\x11\xe0' and not src.lower().endswith('.doc'):
            print('打不开 %s：这个文件设了打开密码（加密），请先用 Word 打开、另存为不加密的 .docx' % src)
            return 2

        if src.lower().endswith('.doc'):
            converted, why = _convert_legacy_doc(src)
            if not converted:
                print('打不开 %s：%s' % (src, why))
                return 2
            if args.inplace:
                print('[X] %s 是老式 .doc，不支持原地修改（会改到临时文件）；'
                      '请去掉 --inplace，用 -o 指定输出的 .docx' % os.path.basename(src))
                continue
            print('已临时转换为 .docx（原 .doc 未改动）：%s' % os.path.basename(converted))
            src = converted

        if not os.path.isfile(src):
            print('[X] 找不到: %s' % src)
            continue
        if not src.lower().endswith('.docx'):
            print('[X] 修改功能只处理 .docx（.doc 请先另存）: %s' % os.path.basename(src))
            continue
        with zipfile.ZipFile(src) as z:
            items = [(i, z.read(i.filename)) for i in z.infolist()]
        data = dict((i.filename, d) for i, d in items)
        root = etree.fromstring(data['word/document.xml'])
        counts = apply_doc(root, profile, only, options)
        summary = '、'.join('%s %d 段' % (k, v) for k, v in sorted(counts.items()))

        if set_doc_defaults(data, profile, only):
            print('已把正文字体字号写入文档默认样式')
        if args.font_substitute:
            mapping = {}
            for item in args.font_substitute:
                if '=' in item:
                    a2, b2 = item.split('=', 1)
                    mapping[a2.strip()] = b2.strip()
            n_sub = substitute_fonts(root, data, mapping)
            print('字体替换：%d 处 %s' % (n_sub, '、'.join('%s→%s' % kv for kv in mapping.items())))
        if args.fix_punct:
            n_punct = fix_punct(root)
            print('标点修复：%d 处' % n_punct)
        if args.normalize_tables:
            n_tbl = normalize_tables(root, profile)
            print('表格规范化：%d 张' % n_tbl)

        page_conf = profile.get('page_number') or {}
        if args.add_page_number or page_conf.get('enable'):
            add_page_number(root, data, page_conf if isinstance(page_conf, dict) else {})

        if args.dry_run:
            print('[dry-run] %s：按「%s」将改成 %s（未写盘）' % (os.path.basename(src), profile['name'], summary))
            continue

        data['word/document.xml'] = etree.tostring(root, xml_declaration=True,
                                                   encoding='UTF-8', standalone=True)
        if args.embed_fonts and not args.dry_run:
            n_font, why = embed_fonts(data, args.font_dir, embed_all=args.embed_all)
            print('字体内嵌：%d 个%s' % (n_font, ('（' + why + '）') if why else ''))
        if args.inplace:
            dst = src
            bak = src + '.bak'
            if not os.path.exists(bak):
                shutil.copy2(src, bak)
        else:
            dst = args.out if (args.out and len(args.files) == 1) else \
                os.path.splitext(src)[0] + '_已套版.docx'
            if os.path.exists(dst) and not args.force:
                base_name, ext = os.path.splitext(dst)
                n = 2
                while os.path.exists('%s-%d%s' % (base_name, n, ext)):
                    n += 1
                dst = '%s-%d%s' % (base_name, n, ext)
                print('目标已存在，改存为 %s' % os.path.basename(dst))
        _dir = os.path.dirname(os.path.abspath(dst))
        if not os.path.isdir(_dir):
            print('[X] 输出目录不存在：%s（请先建目录）已跳过 %s' % (_dir, os.path.basename(src)))
            continue
        try:
            _probe = open(dst, 'ab')
            _probe.close()
        except OSError as e:
            if os.path.exists(dst):
                print('[X] 写入失败：%s 可能被 Word/WPS 打开着，请关闭后重试（已跳过）' % os.path.basename(dst))
            else:
                print('[X] 写入失败：%s（%s）（已跳过）' % (os.path.basename(dst), e))
            continue
        order = [info.filename for info, _ in items]
        extra = [k for k in data if k not in order]
        with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
            for info, _ in items:
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type = info.compress_type
                zi.external_attr = info.external_attr
                zout.writestr(zi, data[info.filename])
            for k in extra:
                zi = zipfile.ZipInfo(k, date_time=(2026, 11, 26, 12, 0, 0))
                zi.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(zi, data[k])
        print('%s → %s（%s；模板：%s）' % (os.path.basename(src), os.path.basename(dst),
                                          summary, profile['name']))
    return 0


if __name__ == '__main__':
    sys.exit(main())
