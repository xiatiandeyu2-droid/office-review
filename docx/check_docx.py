#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""docx-review —— Word(.docx) 文档检查器（只用标准库）

检查：占位符残留 / 姓名一致性 / 遗留标记 / 字体与内嵌 / 版式统一性 /
      字数页数 / 日期逻辑（含工作日两种口径）/ 标点与数字

用法:
  python check_docx.py 文件.docx [更多.docx ...]
  python check_docx.py 文件.docx --md 报告.md --json 报告.json
  python check_docx.py 文件.docx --stale 师浩洋 --stale XXX
  python check_docx.py 文件.docx --quiet

退出码: 0 通过或仅告警；1 有不通过项；2 没有成功打开的文件
"""
import argparse
import datetime
import json
import os
import re
import subprocess
import sys
import tempfile
import atexit
import shutil
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
def q(tag):
    return '{%s}%s' % (W, tag)

CJK = re.compile(r'[\u4e00-\u9fff]')
CN_NUM = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9, '十': 10}
MARK = {'pass': '[OK]', 'warn': '[!]', 'fail': '[X]', 'info': '[i]'}

# 常见单姓（用于从「发展对象张三同志」这类串里剥出人名）
SURNAMES = set('赵钱孙李周吴郑王冯陈褚卫蒋沈韩杨朱秦尤许何吕施张孔曹严华金魏陶姜'
               '戚谢邹喻柏水窦章云苏潘葛奚范彭郎鲁韦昌马苗凤花方俞任袁柳酆鲍史唐'
               '费廉岑薛雷贺倪汤滕殷罗毕郝邬安常乐于时傅皮卞齐康伍余元卜顾孟平黄'
               '和穆萧尹姚邵湛汪祁毛禹狄米贝明臧计伏成戴谈宋茅庞熊纪舒屈项祝董梁'
               '杜阮蓝闵席季麻强贾路娄危江童颜郭梅盛林刁钟徐邱骆高夏蔡田樊胡凌霍'
               '虞万支柯昝管卢莫经房裘缪干解应宗丁宣贲邓郁单杭洪包诸左石崔吉钮龚'
               '程嵇邢滑裴陆荣翁荀羊於惠甄曲家封芮羿储靳汲邴糜松井段富巫乌焦巴弓'
               '牧隗山谷车侯宓蓬全郗班仰秋仲伊宫宁仇栾暴甘钭厉戎祖武符刘景詹束龙'
               '叶幸司韶郜黎蓟薄印宿白怀蒲邰从鄂索咸籍赖卓蔺屠蒙池乔阴鬱胥能苍双'
               '闻莘党翟谭贡劳逄姬申扶堵冉宰郦雍卻璩桑桂濮牛寿通边扈燕冀郏浦尚农'
               '温别庄晏柴瞿阎充慕连茹习宦艾鱼容向古易慎戈廖庾终暨居衡步都耿满弘'
               '匡国文寇广禄阙东欧殳沃利蔚越夔隆师巩厍聂晁勾敖融冷訾辛阚那简饶空'
               '曾毋沙乜养鞠须丰巢关蒯相查后荆红游竺权逯盖益桓公')
COMPOUND = set(['欧阳', '司马', '上官', '诸葛', '慕容', '令狐', '尉迟', '长孙', '皇甫', '东方', '独孤', '南宫'])


STOP_CHARS = set('了的和与对在是有说让把被就都也还又要会很将则并而及其之着过')


def clean_name(raw):
    """把「发展对象张三」这类串剥成「张三」；不像人名的返回空串。"""
    if not raw:
        return ''
    if raw[-1] in STOP_CHARS:
        return ''
    for pre in COMPOUND:
        if raw.startswith(pre) and len(raw) <= 4:
            return raw
    cand = raw
    while len(cand) > 2 and cand[0] not in SURNAMES:
        cand = cand[1:]
    if 2 <= len(cand) <= 4 and cand[0] in SURNAMES:
        return cand
    return ''


# ---------------------------------------------------------------- 读取

def toc_indices(doc_root):
    """目录域内的段落序号（1 起）：这些是目录项，不是正文/标题。"""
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


def special_paragraphs(paras, text_fn):
    """参考文献区、图表题注、关键词行等“非正文段落”的下标（1 起）。"""
    idx, in_ref = set(), False
    for i, p in enumerate(paras, 1):
        t = text_fn(p).strip()
        if re.match(r'^(参考文献|References)\s*$', t, re.I):
            in_ref = True
            idx.add(i)
            continue
        if re.match(r'^(致\s*谢|附\s*录)\s*$', t):
            in_ref = False
            idx.add(i)
            continue
        if in_ref:
            idx.add(i)
            continue
        # 图表题注：必须是短行，且是"图 1-1 xxx"这种带编号的写法；
        # 公文里的"表1：xxx"（冒号后长文本）不算，避免漏检
        if len(t) <= 40 and re.match(r'^(图|表)\s*\d+([-—.]\d+)?\s+\S', t):
            idx.add(i)
        elif re.match(r'^(关键词|关键字|Key\s*words?)\s*[：:]', t, re.I):
            idx.add(i)
        elif re.match(r'^\[\d+\]', t):
            idx.add(i)
    return idx


class Doc(object):
    def __init__(self, path):
        self.path = path
        self.name = os.path.basename(path)
        self.z = zipfile.ZipFile(path)
        self.names = set(self.z.namelist())
        self.doc = ET.fromstring(self.z.read('word/document.xml'))
        self.paras = list(self.doc.iter(q('p')))
        self.text = '\n'.join(self.para_text(p) for p in self.paras)
        self.font_table = self._read_font_table()
        self.app = self._read_app()
        # ElementTree 没有父指针：提前记下表格内段落
        self.table_paras = set()
        for tbl in self.doc.iter(q('tbl')):
            for p in tbl.iter(q('p')):
                self.table_paras.add(id(p))
        self.special_idx = special_paragraphs(self.paras, self.para_text)
        self.toc_idx = toc_indices(self.doc)

    def para_text(self, p):
        return ''.join(t.text or '' for t in p.iter(q('t')))

    def has(self, name):
        return name in self.names

    def _read_font_table(self):
        table = {'fonts': [], 'embedded': set()}
        if not self.has('word/fontTable.xml'):
            return table
        root = ET.fromstring(self.z.read('word/fontTable.xml'))
        for f in root.findall(q('font')):
            name = f.get(q('name')) or ''
            table['fonts'].append(name)
            for child in f:
                if child.tag.split('}')[-1].startswith('embed'):
                    table['embedded'].add(name)
        return table

    def _read_app(self):
        info = {}
        if not self.has('docProps/app.xml'):
            return info
        try:
            root = ET.fromstring(self.z.read('docProps/app.xml'))
        except Exception:
            return info
        for child in root:
            key = child.tag.split('}')[-1]
            if key in ('Pages', 'Words', 'Characters', 'Paragraphs'):
                info[key] = child.text
        return info


def _round(v, step=20):
    try:
        return int(round(float(v) / step) * step)
    except (TypeError, ValueError):
        return v


def ppr_signature(p):
    """归一化后的段落格式签名：缩进(折算成 twips，取整)/行距/段前段后/对齐。"""
    ppr = p.find(q('pPr'))
    sig = []
    if ppr is None:
        return tuple(sig)
    ind = ppr.find(q('ind'))
    if ind is not None:
        def at(key):
            v = ind.get(q(key))
            return float(v) if v else 0.0
        chars = at('firstLineChars')
        first = at('firstLine') or (chars * 2.8 if chars else 0.0)
        left = at('left') or (at('leftChars') * 2.8 if at('leftChars') else 0.0)
        sig.append(('ind', (_round(first), _round(left))))
    else:
        sig.append(('ind', (0, 0)))
    sp = ppr.find(q('spacing'))
    if sp is not None:
        sig.append(('spacing', (_round(sp.get(q('line')) or 0),
                                (sp.get(q('lineRule')) or ''),
                                _round(sp.get(q('before')) or 0),
                                _round(sp.get(q('after')) or 0))))
    jc = ppr.find(q('jc'))
    if jc is not None:
        sig.append(('jc', jc.get(q('val'))))
    # textAlignment 默认 auto，无视觉差异，不参与一致性比较
    return tuple(sig)


def describe_ppr(sig, size_pt=14.0):
    d = dict(sig)
    bits = []
    unit = max(size_pt, 6) * 20.0  # 1 个汉字宽 ≈ 字号(pt)*20 twips
    first, left = d.get('ind', (0, 0))[0], d.get('ind', (0, 0))[1]
    if first:
        bits.append('首行缩进%.1f字' % (first / unit))
    if left:
        bits.append('左缩进%.1f字' % (left / unit))
    if 'spacing' in d:
        line, rule, before, after = d['spacing']
        if line:
            bits.append('行距%s%s' % (line, '（固定值）' if rule == 'exact' else ''))
        if before or after:
            bits.append('段前%s/段后%s' % (before, after))
    if 'jc' in d:
        bits.append('对齐=%s' % d['jc'])
    return '，'.join(bits) or '默认'




# ---------------------------------------------------------------- 规则（可外置）

DEFAULT_RULES = {
    'placeholders': [
        {'pattern': r'[XxＸｘ]{3,}', 'label': '连续 X 占位'},
        {'pattern': r'[×✕]{2,}', 'label': '× 连写占位'},
        {'pattern': r'_{3,}', 'label': '下划线占位'},
        {'pattern': r'【[^】]{0,24}】', 'label': '【】占位'},
        {'pattern': r'\{\{[^}]{0,30}\}\}', 'label': '{{ }} 占位'},
        {'pattern': r'某某', 'label': '某某'},
        {'pattern': r'待填|待补|待定|TBD|TODO', 'label': '待填字样'},
        {'pattern': r'□{1,}', 'label': '方框占位'},
        {'pattern': r'20\d{2}\s*年\s*月\s*日', 'label': '空日期'},
    ],
    'sensitive': [
        {'label': '身份证号', 'pattern': r'(?<!\d)\d{17}[\dXx](?!\d)'},
        {'label': '手机号', 'pattern': r'(?<!\d)1[3-9]\d{9}(?!\d)'},
        {'label': '邮箱', 'pattern': r'[\w.+-]+@[\w-]+(?:\.[\w-]+)+'},
        {'label': '银行卡号（16-19位）', 'pattern': r'(?<!\d)\d{16,19}(?!\d)'},
    ],
    'doc_types': [
        {'label': '接收预备党员公示', 'strong': ['拟接收', '公示期'], 'weak': ['公示', '监督电话', '监督邮箱']},
        {'label': '入党积极分子公示', 'strong': ['入党积极分子', '公示'], 'weak': ['公示期']},
        {'label': '接收预备党员支部大会记录', 'strong': ['会议记录'], 'weak': ['支部大会', '接收', '预备党员', '表决', '无记名投票']},
        {'label': '征求党员群众意见座谈会记录', 'strong': ['座谈会'], 'weak': ['征求', '党员群众', '意见建议']},
        {'label': '入党自传', 'strong': ['自传'], 'weak': ['我叫', '家庭主要成员', '主要社会关系']},
        {'label': '通知', 'strong': ['通知'], 'weak': ['附件', '抄送', '主送', '特此通知']},
        {'label': '工作总结', 'strong': ['工作总结'], 'weak': ['总结', '完成情况', '下一步']},
        {'label': '情况报告', 'strong': ['情况报告'], 'weak': ['现将', '有关情况', '报告如下']},
        {'label': '请示', 'strong': ['请示'], 'weak': ['妥否', '请批示']},
        {'label': '函', 'strong': ['商请', '特此函达'], 'weak': ['函', '请予支持', '盼复']},
        {'label': '会议纪要', 'strong': ['纪要'], 'weak': ['议定事项', '参会人员']},
        {'label': '思想汇报', 'strong': ['思想汇报'], 'weak': ['汇报人']},
    ],
    'official_marks': [
        {'kind': '非公文', 'pattern': r'自传|思想汇报|个人总结|学习心得|读书笔记|演讲稿', 'reason': '个人自述/汇报类'},
        {'kind': '公文', 'pattern': r'[〔\[（(]\s*20\d{2}\s*[〕\]）)]\s*\d+\s*号', 'reason': '有发文字号'},
        {'kind': '公文', 'pattern': r'^关于[^\n]{2,40}(?:通知|通报|请示|报告|批复|意见|决定|办法|函)\Z', 'reason': '标题为法定公文文种'},
        {'kind': '党内文书', 'pattern': r'公示|决议|审查报告|政审|备案报告', 'reason': '党内公示/审查类文书'},
        {'kind': '党内文书', 'pattern': r'支部大会|支委会|党员大会|座谈会|组织生活会|民主评议', 'reason': '党内会议/程序类文书'},
    ],
    'identities': [
        {'label': '拟接收预备党员', 'pattern': r'(?:拟接收|拟将|将)([\u4e00-\u9fff]{2,4})同志(?:被)?(?:接收|吸纳)为(?:中共)?预备党员'},
        {'label': '拟接收预备党员', 'pattern': r'(?:拟接收|拟将)([\u4e00-\u9fff]{2,4})同志'},
        {'label': '发展对象', 'pattern': r'发展对象([\u4e00-\u9fff]{2,4})同志'},
        {'label': '入党积极分子', 'pattern': r'([\u4e00-\u9fff]{2,4})同志(?:被)?确定为入党积极分子'},
        {'label': '预备党员', 'pattern': r'([\u4e00-\u9fff]{2,4})同志为(?:中共)?预备党员'},
        {'label': '正式党员', 'pattern': r'正式党员([\u4e00-\u9fff]{2,4})'},
    ],
    'fonts': {
        'gongwen_body': ['仿宋_GB2312', '仿宋', '方正仿宋_GBK', '方正仿宋简体', '仿宋_GBK'],
        'gongwen_title': ['方正小标宋简体', '方正小标宋_GBK', '黑体', '华文中宋'],
        'special': ['仿宋_GB2312', '楷体_GB2312', '方正小标宋简体', '方正仿宋_GBK', '华文中宋'],
    },
}


def load_rules():
    """优先读脚本同目录 rules.json，缺的键用内置默认。"""
    rules = json.loads(json.dumps(DEFAULT_RULES))
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'rules.json')
    if os.path.isfile(path):
        try:
            with open(path, encoding='utf-8') as fh:
                user = json.load(fh)
            for k, v in user.items():
                rules[k] = v
        except Exception:
            pass
    return rules


RULES = load_rules()


# ---------------------------------------------------------------- 页/行定位

PS_LOCATE = '''
$ErrorActionPreference = "Stop"
$path = "%(path)s"
if (Get-Process WINWORD -ErrorAction SilentlyContinue) { Write-Output "WORD_RUNNING"; exit 3 }
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
try {
  $doc = $word.Documents.Open($path, $false, $true, $false)
  $n = $doc.Paragraphs.Count
  $rows = for ($i = 1; $i -le $n; $i++) {
    $r = $doc.Paragraphs.Item($i).Range
    $s0 = $r.Start
    $pt = $doc.Range($s0, $s0)
    $p = $pt.Information(3)
    $l = $pt.Information(10)
    '{0},{1},{2}' -f $i, $p, $l
  }
  ($rows -join "||")
  $doc.Close($false)
} finally {
  try { $word.Quit() } catch {}
}
'''


def locate_with_word(path):
    """用 Word 排版信息取每个段落的（页码, 页内行号）。失败返回 (None, 原因)。"""
    script = PS_LOCATE % {'path': path.replace('"', '\\"')}
    try:
        out = subprocess.run(['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass',
                              '-Command', script],
                             capture_output=True, text=True, timeout=180)
    except Exception as e:
        return None, '定位失败：%s' % e
    text = (out.stdout or '').strip()
    if 'WORD_RUNNING' in text:
        return None, 'Word 正在运行，跳过页/行定位（关闭 Word 后可精确定位）'
    rows = {}
    for chunk in text.split('||'):
        parts = chunk.strip().split(',')
        if len(parts) != 3 or not parts[0].isdigit():
            continue
        try:
            rows[int(parts[0])] = (int(parts[1]), int(parts[2]))
        except ValueError:
            continue
    if not rows:
        return None, '定位失败：%s' % (text[:120] or out.stderr[:120])
    per_page = {}
    loc = {}
    for i in sorted(rows):
        page, line = rows[i]
        per_page[page] = per_page.get(page, 0) + 1
        loc[i] = (page, per_page[page], line)
    return loc, ''


def add_locators(results, loc):
    """把「段N」换成「全文第N段（第X页·本页第Y段·第Z行）」。"""
    if not loc:
        return results
    def repl(m):
        i = int(m.group(1))
        if i in loc:
            page, pp, line = loc[i]
            return '全文第%d段（第%d页·本页第%d段·第%d行）' % (i, page, pp, line)
        return m.group(0)
    for r in results:
        r['detail'] = re.sub(r'段(\d+)', repl, r['detail'])
        r['items'] = [re.sub(r'段(\d+)', repl, x) if isinstance(x, str) else x for x in r['items']]
    return results


# ---------------------------------------------------------------- .doc 转换

PS_CONVERT = r'''
$ErrorActionPreference = "Stop"
$src = "%(src)s"
$dst = "%(dst)s"
if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
  Write-Output "WORD_RUNNING"
  exit 3
}
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
try {
  $doc = $word.Documents.Open($src, $false, $true, $false)
  $doc.SaveAs2($dst, 16)
  $doc.Close($false)
  Write-Output "OK"
} catch {
  Write-Output ("ERR " + $_.Exception.Message)
  exit 4
} finally {
  try { $word.Quit() } catch {}
}
'''


PS_CONVERT_WPS = r'''
$ErrorActionPreference = "Stop"
$src = "%(src)s"
$dst = "%(dst)s"
try {
  $wps = New-Object -ComObject KWps.Application
  $wps.Visible = $false
  $doc = $wps.Documents.Open($src)
  $doc.SaveAs2($dst, 16)
  $doc.Close($false)
  $wps.Quit()
  Write-Output "OK"
} catch { Write-Output ("ERR " + $_.Exception.Message); exit 4 }
'''


def _convert_with_wps(path, dst):
    """WPS 兜底：Word 不可用时用 WPS 转 .docx。"""
    script = PS_CONVERT_WPS % {'src': path.replace('"', '\\"'), 'dst': dst.replace('"', '\\"')}
    try:
        out = subprocess.run(['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass',
                              '-Command', script], capture_output=True, text=True, timeout=180)
    except Exception:
        return False
    return os.path.exists(dst) and os.path.getsize(dst) > 0


_TMP_DIRS = []


def _cleanup_tmp():
    for d in _TMP_DIRS:
        try:
            shutil.rmtree(d, ignore_errors=True)
        except Exception:
            pass


atexit.register(_cleanup_tmp)


def convert_doc_to_docx(path):
    """用本机 Word 把 .doc 另存为 .docx（临时文件）。返回 (新路径, 提示) 或 (None, 原因)。"""
    tmpdir = tempfile.mkdtemp(prefix='docx-review-')
    _TMP_DIRS.append(tmpdir)
    dst = os.path.join(tmpdir, os.path.splitext(os.path.basename(path))[0] + '.docx')
    script = PS_CONVERT % {'src': path.replace('"', '\"'), 'dst': dst.replace('"', '\"')}
    try:
        out = subprocess.run(['powershell.exe', '-NoProfile', '-ExecutionPolicy', 'Bypass',
                              '-Command', script],
                             capture_output=True, text=True, timeout=180)
    except Exception as e:
        return None, '调用 Word 转换失败：%s' % e
    text = (out.stdout or '') + (out.stderr or '')
    if os.path.exists(dst) and os.path.getsize(dst) > 0:
        return dst, '已由 Word 临时转换为 .docx（原文件未改动）'
    if 'WORD_RUNNING' in text:
        # Word 开着不动它，改试 WPS
        alt = _convert_with_wps(path, dst)
        if alt:
            return dst, '已由 WPS 临时转换为 .docx（原文件未改动）'
        return None, '检测到 Word 正在运行（未动它），WPS 也不可用；请先关闭 Word，或把文件另存为 .docx'
    alt = _convert_with_wps(path, dst)
    if alt:
        return dst, '已由 WPS 临时转换为 .docx（原文件未改动）'
    return None, '转换失败：%s' % text.strip()[:200]


# ---------------------------------------------------------------- 文书理解

# (类型, 决定性关键词, 辅助关键词)
DOC_TYPES = [
    ('接收预备党员公示', ['拟接收', '公示期'], ['公示', '监督电话', '监督邮箱']),
    ('入党积极分子公示', ['入党积极分子', '公示'], ['公示期']),
    ('接收预备党员支部大会记录', ['会议记录'], ['支部大会', '接收', '预备党员', '表决', '无记名投票']),
    ('征求党员群众意见座谈会记录', ['座谈会'], ['征求', '党员群众', '意见建议']),
    ('入党自传', ['自传'], ['我叫', '家庭主要成员', '主要社会关系']),
    ('思想汇报', ['思想汇报'], ['汇报人']),
]

IDENTITIES = [
    ('拟接收预备党员', r'(?:拟接收|拟将|将)([\u4e00-\u9fff]{2,4})同志(?:被)?(?:接收|吸纳)为(?:中共)?预备党员'),
    ('拟接收预备党员', r'(?:拟接收|拟将)([\u4e00-\u9fff]{2,4})同志'),
    ('发展对象', r'发展对象([\u4e00-\u9fff]{2,4})同志'),
    ('入党积极分子', r'([\u4e00-\u9fff]{2,4})同志(?:被)?确定为入党积极分子'),
    ('预备党员', r'([\u4e00-\u9fff]{2,4})同志为(?:中共)?预备党员'),
    ('正式党员', r'正式党员([\u4e00-\u9fff]{2,4})'),
]

FIELDS = {
    '时间': r'时\s*间[：:]\s*([^\n]{4,20})',
    '地点': r'地\s*点[：:]\s*([^\n]{2,20})',
    '主持人': r'主\s*持\s*人[：:]\s*([^\n]{2,10})',
    '记录人': r'记\s*录\s*人[：:]\s*([^\n]{2,10})',
}


def understand(doc):
    """先判断这是什么文书、主角是谁、什么身份。"""
    text = doc.text
    flat = re.sub(r'[\s\u3000]+', '', text)
    head = re.sub(r'[\s\u3000]+', '', '\n'.join(doc.para_text(p) for p in doc.paras[:6]))

    best, best_score = None, 0
    for d in RULES['doc_types']:
        label, strong, weak = d['label'], d['strong'], d['weak']
        score = 3 * sum(1 for k in strong if k in flat)
        score += sum(1 for k in weak if k in flat)
        score += 2 * sum(1 for k in strong if k in head)
        if score > best_score:
            best, best_score = label, score
    doc_type = best if best_score >= 3 else '未识别的文书类型'

    identity, protagonist = None, None
    for d in RULES['identities']:
        label, pat = d['label'], d['pattern']
        m = re.search(pat, text)
        if m:
            candidate = clean_name(m.group(1))
            if candidate:
                identity, protagonist = label, candidate
                break

    if not protagonist:
        counts = Counter()
        for m in re.finditer(r'([\u4e00-\u9fff]{2,4})同志', text):
            n = clean_name(m.group(1))
            if n:
                counts[n] += 1
        if counts:
            protagonist = counts.most_common(1)[0][0]

    fields = {}
    for label, pat in FIELDS.items():
        m = re.search(pat, text)
        if m:
            fields[label] = m.group(1).strip()

    rosters = [(i, n) for i, p in enumerate(doc.paras, 1)
               for n in [split_roster(doc.para_text(p))] if n]

    official = judge_official(doc)
    return {
        'official': official,
        'type': doc_type,
        'type_score': best_score,
        'protagonist': protagonist,
        'identity': identity or '未判定（未出现“发展对象/拟接收/预备党员”等身份表述）',
        'fields': fields,
        'roster_sizes': [(i, len(n)) for i, n in rosters],
    }


OFFICIAL_MARKS = [
    ('非公文', r'自传|思想汇报|个人总结|学习心得|读书笔记|演讲稿', '个人自述/汇报类'),
    ('公文', r'[〔\[（(]\s*20\d{2}\s*[〕\]）)]\s*\d+\s*号', '有发文字号'),
    ('公文', r'^关于[^\n]{2,40}(?:通知|通报|请示|报告|批复|意见|决定|办法|函)\Z', '标题为法定公文文种'),
    ('党内文书', r'公示|决议|审查报告|政审|备案报告', '党内公示/审查类文书'),
    ('党内文书', r'支部大会|支委会|党员大会|座谈会|组织生活会|民主评议', '党内会议/程序类文书'),
]


def judge_official(doc):
    """判断是不是公文（以及要不要按公文用字、版式要求）。"""
    text = re.sub(r'[\s\u3000]+', '', doc.text)
    head = re.sub(r'[ \u3000]+', '', '\n'.join(doc.para_text(p) for p in doc.paras[:8]))
    for d in RULES['official_marks']:
        kind, pat, why = d['kind'], d['pattern'], d['reason']
        if re.search(pat, text, re.M):
            return {'kind': kind, 'reason': why}
    # 事务文书（总结/方案/计划/要点/安排）也按公文用字要求处理
    m = re.search(r'(总结|方案|计划|要点|安排|规划)\s*$', head, re.M)
    if m:
        return {'kind': '事务文书', 'reason': '标题为「%s」类事务文书' % m.group(1)}
    # 标题里出现法定文种，按公文对待（只看前 8 段，避免正文误判）
    m = re.search(r'(通知|通报|请示|报告|批复|意见|决定|办法|函|纪要)\s*$', head, re.M)
    if m:
        return {'kind': '公文', 'reason': '标题含法定文种「%s」' % m.group(1)}
    # 学位论文：要求出现"独立标题行"形态（摘要/Abstract/目录/参考文献/致谢），且不宜误伤公文
    heading_lines = set()
    for line in doc.text.split(chr(10)):
        ln = re.sub(r'[ \u3000]+', '', line).strip()
        if ln and len(ln) <= 8:
            heading_lines.add(ln)
    struct_hits = sum(1 for k in ('摘要', 'Abstract', 'ABSTRACT', '目录', '参考文献', '致谢', '附录')
                      if k in heading_lines)
    if (struct_hits >= 3 or re.search(r'(毕业论文|学位论文)', head)) and '参考文献' in text:
        return {'kind': '学位论文', 'reason': '有摘要/目录/参考文献/致谢等独立标题行'}

    has_date = bool(re.search(r'20\d{2}年\d{1,2}月\d{1,2}日', text))
    has_org = bool(re.search(r'(党支部|委员会|办公室|学院|局|处|公司)\s*\Z', head, re.M))
    if has_date and has_org:
        return {'kind': '党内文书', 'reason': '有落款单位与日期，按党内文书对待'}
    return {'kind': '非公文', 'reason': '未见发文字号/文种/党内程序特征'}


def summarize(und, doc):
    """报告首页的一句话：这是什么文书、谁、什么身份、要不要按公文要求。"""
    bits = ['文书类型：%s' % und['type'],
            '类别：%s（%s）' % (und['official']['kind'], und['official']['reason'])]
    if und['protagonist']:
        bits.append('主角：%s' % und['protagonist'])
    bits.append('身份：%s' % und['identity'])
    if und['roster_sizes']:
        bits.append('名单：' + '、'.join('段%d %d 人' % (i, n) for i, n in und['roster_sizes']))
    if und['fields']:
        bits.append('要素：' + '，'.join('%s %s' % (k, v) for k, v in und['fields'].items()))
    return '；'.join(bits)

# ---------------------------------------------------------------- 检查项

def check_placeholders(doc, stale):
    pats = [(d['pattern'], d['label']) for d in RULES['placeholders']]
    hits = []
    for i, p in enumerate(doc.paras, 1):
        t = doc.para_text(p)
        if not t.strip():
            continue
        for pat, label in pats:
            for m in re.finditer(pat, t):
                frag = m.group(0)
                if label == '【】占位':
                    inner = frag[1:-1].strip()
                    if inner in ('拟', '定', '注', '改', '删', '加', '存', '查'):
                        continue
                hits.append({'para': i, 'text': frag, 'kind': label})
        for s in stale:
            if s and s in t:
                hits.append({'para': i, 'text': s, 'kind': '指定旧内容'})
    if hits:
        detail = '；'.join('段%d「%s」（%s）' % (h['para'], h['text'], h['kind']) for h in hits[:10])
        if len(hits) > 10:
            detail += ' …共 %d 处' % len(hits)
        return ('fail', '%d 处未替换/残留：%s' % (len(hits), detail), hits)
    return ('pass', '未发现占位符或指定旧内容', [])


def split_roster(t):
    body = t.replace('、', '，').replace('；', '，').replace(',', '，')
    tokens = [x.strip() for x in body.split('，') if x.strip()]
    names = []
    for tok in tokens:
        m = re.match(r'^([\u4e00-\u9fff]{2,4})[。；;]?$', tok)
        if not m:
            return []
        names.append(m.group(1))
    return names if len(names) >= 5 else []


NOT_MEMBER = ('发展对象', '入党积极分子', '拟接收预备党员', '未判定（未出现“发展对象/拟接收/预备党员”等身份表述）')


def check_names(doc, und=None):
    und = und or understand(doc)
    tongzhi = Counter()
    for p in doc.paras:
        for m in re.finditer(r'([\u4e00-\u9fff]{2,4})同志', doc.para_text(p)):
            name = clean_name(m.group(1))
            if 2 <= len(name) <= 4:
                tongzhi[name] += 1
    rosters = []
    for i, p in enumerate(doc.paras, 1):
        names = split_roster(doc.para_text(p))
        if names:
            rosters.append((i, names))

    # 表格里的名单：整列/整行都是 2~4 字人名时也算
    for ti, tbl in enumerate(doc.doc.iter(q('tbl')), 1):
        cells = []
        for tc in tbl.iter(q('tc')):
            txt = ''.join(t.text or '' for t in tc.iter(q('t'))).strip()
            if txt:
                cells.append(txt)
        names = [c for c in cells if re.match(r'^[\u4e00-\u9fff]{2,4}$', c)]
        if len(names) >= 5 and len(names) >= len(cells) * 0.6:
            rosters.append(('表%d' % ti, names))

    issues, notes = [], []
    named = [(n, c) for n, c in tongzhi.items() if c >= 2]
    protagonist = max(named, key=lambda x: x[1])[0] if named else None
    expected_absent = False
    if protagonist and rosters:
        idx, main = max(rosters, key=lambda x: len(x[1]))
        if protagonist not in main:
            if und['identity'] in ('发展对象', '入党积极分子', '拟接收预备党员'):
                expected_absent = True
                notes.append('主角%s是「%s」，不在段%d 的党员名单里符合程序（尚未成为党员）'
                             % (protagonist, und['identity'], idx))
            else:
                issues.append('正文主角「%s」不在段%d 的 %d 人名单里'
                              % (protagonist, idx, len(main)))
        for n in main:
            if len(n) == len(protagonist) and n != protagonist and \
                    sum(1 for a, b in zip(n, protagonist) if a != b) == 1:
                issues.append('名单里的「%s」与主角「%s」只差一字，疑似写法不一' % (n, protagonist))
    if len(tongzhi) > 1 and protagonist:
        for n in tongzhi:
            if n != protagonist and len(n) == len(protagonist) and \
                    sum(1 for a, b in zip(n, protagonist) if a != b) == 1:
                issues.append('「%s」与主角「%s」只差一字，疑似同一人写法不一' % (n, protagonist))
    detail = ('主角「%s」称「同志」%d 次' % (protagonist, tongzhi[protagonist])
              if protagonist else '未识别到稳定的主角（可能是单人自述类文档）')
    if rosters:
        detail += '；名单 %d 份（最大 %d 人）' % (len(rosters), max(len(r[1]) for r in rosters))
    if issues:
        return ('warn', detail + '。' + '；'.join(issues + notes), issues)
    return ('pass', detail + ('。' + '；'.join(notes) if notes else '，未发现不一致'), [])


def check_marks(doc):
    hits, stats = [], []
    for i, p in enumerate(doc.paras, 1):
        t = doc.para_text(p)
        hl = [h.get(q('val')) for h in p.iter(q('highlight'))
              if h.get(q('val')) and h.get(q('val')) != 'none']
        if hl:
            hits.append('段%d 有 %d 处%s底纹「%s」' % (i, len(hl), hl[0], t[:18]))
        if list(p.iter(q('vanish'))):
            hits.append('段%d 有隐藏文字「%s」' % (i, t[:18]))
    if doc.has('word/comments.xml'):
        n = len(list(ET.fromstring(doc.z.read('word/comments.xml')).iter(q('comment'))))
        if n:
            stats.append('%d 条批注' % n)
    ins, dele = len(list(doc.doc.iter(q('ins')))), len(list(doc.doc.iter(q('del'))))
    if ins or dele:
        stats.append('修订痕迹 插入%d/删除%d' % (ins, dele))
    if hits or stats:
        return ('fail', '；'.join(stats + hits[:8]) + ('…' if len(hits) > 8 else ''), hits + stats)
    return ('pass', '无底纹、批注、修订、隐藏文字', [])


def check_fonts(doc, und=None):
    used, sizes = {}, {}
    for i, p in enumerate(doc.paras, 1):
        t = doc.para_text(p)
        for r in p.iter(q('r')):
            rpr = r.find(q('rPr'))
            if rpr is None:
                continue
            rf = rpr.find(q('rFonts'))
            if rf is not None:
                for key in ('ascii', 'hAnsi', 'eastAsia'):
                    v = rf.get(q(key))
                    if v:
                        used[v] = used.get(v, 0) + 1
            sz = rpr.find(q('sz'))
            if sz is not None and t.strip():
                v = sz.get(q('val'))
                sizes[v] = sizes.get(v, 0) + len(t)
    issues = []
    kind = (und or {}).get('official', {}).get('kind', '未判定')
    FANGSONG = {'仿宋_GB2312', '仿宋', '方正仿宋_GBK', '方正仿宋简体', '仿宋_GBK'}
    TITLE_FONT = {'方正小标宋简体', '方正小标宋_GBK', '黑体', '华文中宋'}
    special = {'仿宋_GB2312', '楷体_GB2312', '方正小标宋简体', '方正仿宋_GBK', '华文中宋'}
    missing = [f for f in used if f not in doc.font_table['embedded']]
    need_gongwen = kind in ('公文', '党内文书', '事务文书')

    if need_gongwen:
        body_fonts = [f for f in used if f in FANGSONG]
        if not body_fonts:
            issues.append('按%s要求正文应用仿宋类字体，当前未使用（现为：%s）'
                          % (kind, '、'.join(sorted(used)) or '未指定'))
        warn_missing = [f for f in missing if f in special]
        if warn_missing:
            issues.append('公文专用字体未内嵌：%s（换电脑会变形）'
                          % '、'.join(sorted(warn_missing)))
    else:
        issues_note = '（本文件判为%s，不套公文用字要求）' % kind
    body_sizes = set()
    for i, p in enumerate(doc.paras, 1):
        t = doc.para_text(p).strip()
        if len(t) < 20:
            continue
        if i in getattr(doc, 'special_idx', set()) or i in getattr(doc, 'toc_idx', set()) \
                or id(p) in getattr(doc, 'table_paras', set()):
            continue
        # 抄送/附件/签发人/主题词等附注行字号本就小一号，不参与正文字号判断
        if re.match(r'^(抄送|抄报|附件|签发人|主题词)[：:]?', t) or re.search(r'(印发|抄送|抄报)', t[-16:]):
            continue
        for r in p.iter(q('r')):
            rpr = r.find(q('rPr'))
            if rpr is None or rpr.find(q('sz')) is None:
                continue
            jc_el = p.find(q('pPr')).find(q('jc')) if p.find(q('pPr')) is not None else None
            if jc_el is not None and jc_el.get(q('val')) == 'center':
                continue
            body_sizes.add(int(rpr.find(q('sz')).get(q('val'))))
    if len(body_sizes) > 1:
        issues.append('正文字号不统一：%s' % '、'.join('%s磅' % (x / 2) for x in sorted(body_sizes)))
    info = '字体：%s；字号：%s；已内嵌：%s' % (
        '、'.join(sorted(used)) or '未显式指定',
        '、'.join('%s磅' % (int(k) / 2) for k in sorted(sizes, key=lambda x: int(x) if x.isdigit() else 0)) or '未指定',
        '、'.join(sorted(doc.font_table['embedded'])) or '无')
    if issues:
        return ('warn', info + '。' + '；'.join(issues), issues)
    if not need_gongwen:
        return ('info', info + '。' + issues_note, [])
    if missing:
        return ('info', info + '。（一般字体未内嵌可不理会：%s）' % '、'.join(sorted(missing)), [])
    return ('pass', info + '，符合%s用字要求' % kind, [])


def check_layout(doc):
    sigs = []
    # 先找正文主流字号（按字数加权），字号明显更大的视为标题，不参与一致性比较
    weight = {}
    for p in doc.paras:
        t = doc.para_text(p).strip()
        if len(t) < 20:
            continue
        for r in p.iter(q('r')):
            rpr = r.find(q('rPr'))
            if rpr is None or rpr.find(q('sz')) is None:
                continue
            v = int(rpr.find(q('sz')).get(q('val')))
            weight[v] = weight.get(v, 0) + len(t)
    body_size = max(weight, key=weight.get) if weight else 28

    for i, p in enumerate(doc.paras, 1):
        t = doc.para_text(p).strip()
        if id(p) in doc.table_paras:
            continue          # 表格内段落不参与正文版式比较
        if i in getattr(doc, 'special_idx', set()):
            continue          # 参考文献/图表题注/关键词不参与正文版式比较
        if i in getattr(doc, 'toc_idx', set()):
            continue          # 目录项不参与正文版式比较
        # 落款行与发文机关行不参与版式比较
        # 落款/发文机关/主送机关/称呼：这些行格式本来就与正文不同，不参与版式比较
        short_line = len(t) <= 30 and not t.endswith(('。', '，', '；', '：'))
        org_words = r'(办公室|委员会|党支部|人民政府|管理局|学院|大学|公司|中心|局|厅|部|委|处)'
        is_zhusong = (t.endswith('：') and len(t) <= 80
                      and (bool(re.search(org_words, t)) or t.startswith(('尊敬的', '各位', '同志们'))))
        is_signature = bool(re.search(r'20\d{2}年\d{1,2}月\d{1,2}日\s*$', t)) or is_zhusong or \
            (short_line and bool(re.search(org_words + r'\s*$', t))) or \
            (short_line and bool(re.search(org_words, t[:26])))
        if is_signature:
            continue
        is_label = ('：' in t[:12] and len(t) < 40)
        sizes = [int(r.find(q('rPr')).find(q('sz')).get(q('val')))
                 for r in p.iter(q('r'))
                 if r.find(q('rPr')) is not None
                 and r.find(q('rPr')).find(q('sz')) is not None]
        size = max(sizes) if sizes else body_size
        jc = p.find(q('pPr')).find(q('jc')).get(q('val')) if (p.find(q('pPr')) is not None and p.find(q('pPr')).find(q('jc')) is not None) else ''
        is_title = size > body_size or size >= body_size * 1.4
        is_center = jc == 'center'
        if len(t) >= 20 and not is_label and not is_title and not is_center:
            sigs.append((i, ppr_signature(p), t, size / 2.0))
    if len(sigs) < 3:
        # 段落太少时一致性无从谈起，但如果字号本身就杂乱，仍要报
        long_paras = [doc.para_text(p).strip() for p in doc.paras
                      if len(doc.para_text(p).strip()) >= 20]
        sizes_all = {}
        for p in doc.paras:
            t = doc.para_text(p).strip()
            if len(t) < 20:
                continue
            for r in p.iter(q('r')):
                rpr = r.find(q('rPr'))
                if rpr is not None and rpr.find(q('sz')) is not None:
                    v = int(rpr.find(q('sz')).get(q('val')))
                    sizes_all[v] = sizes_all.get(v, 0) + len(t)
        if len(sizes_all) >= 3 and max(sizes_all.values()) < 0.6 * sum(sizes_all.values()):
            return ('warn', '正文字号杂乱：%s（没有一种占多数，疑似未统一排版）'
                    % '、'.join('%.1f磅' % (k / 2) for k in sorted(sizes_all)), [])
        return ('pass', '正文段落过少，跳过版式一致性检查', [])
    counter = Counter(x[1] for x in sigs)
    size_of = {}
    for _, sg, _, pt in sigs:
        size_of.setdefault(sg, pt)
    dominant, cnt = counter.most_common(1)[0]
    share = cnt / float(len(sigs))
    issues = []
    if share >= 0.6:
        outliers = [(x[0], x[2]) for x in sigs if x[1] != dominant]
        if outliers and len(outliers) <= max(3, int(len(sigs) * 0.3)):
            issues.append('与主流不一致 %d 段：%s' % (
                len(outliers), '；'.join('段%d「%s」' % (i, t[:12]) for i, t in outliers[:8])))
        detail = '主流格式：%s（%d/%d 段）' % (describe_ppr(dominant, size_of.get(dominant, 14.0)),
                                              cnt, len(sigs))
    else:
        top = counter.most_common(3)
        detail = '正文格式不统一：' + '；'.join(
            '%s %d 段' % (describe_ppr(s, size_of.get(s, 14.0)), n) for s, n in top)
        issues.append('多种段落格式并存，建议统一')
    sect = []
    for s in doc.doc.iter(q('sectPr')):
        pgsz, pgmar = s.find(q('pgSz')), s.find(q('pgMar'))
        part = []
        if pgsz is not None:
            part.append('纸张%s×%s' % (pgsz.get(q('w')), pgsz.get(q('h'))))
        if pgmar is not None:
            part.append('边距%s/%s/%s/%s' % (pgmar.get(q('top')), pgmar.get(q('right')),
                                            pgmar.get(q('bottom')), pgmar.get(q('left'))))
        sect.append(' '.join(part))
    if len(set(sect)) > 1:
        issues.append('各节页面设置不一致：%s' % '；'.join(sorted(set(sect))))
    if issues:
        return ('warn', detail + '。' + '；'.join(issues), issues)
    return ('pass', detail + '，全文统一', [])


def check_counts(doc):
    text = doc.text
    cjk = len(CJK.findall(text))
    total = len(re.sub(r'\s', '', text))
    body = [p for p in doc.paras if doc.para_text(p).strip()]
    detail = '中文字数 %d，总字符 %d，段落 %d' % (cjk, total, len(body))
    if doc.app.get('Pages'):
        detail += '，页数 %s（文档属性记录，可能过期）' % doc.app['Pages']
    return ('info', detail, [])


DATE_RE = re.compile(r'(20\d{2})\s*[年.\-/]\s*(\d{1,2})\s*[月.\-/]\s*(\d{1,2})\s*日?')
RANGE_RE = re.compile(r'(?:20\d{2}年)?(\d{1,2})月(\d{1,2})日\s*(?:至|到|—|－|-|～|~)\s*(?:20\d{2}年)?(\d{1,2})月(\d{1,2})日')
WEEK_RE = re.compile(r'(20\d{2})年(\d{1,2})月(\d{1,2})日[^。；\n]{0,8}?(星期[一二三四五六日天]|周[一二三四五六日天])')
WD_RE = re.compile(r'(\d{1,2})月(\d{1,2})日\s*(?:至|到|—|－|-|～|~)\s*(\d{1,2})月(\d{1,2})日[^。；\n]{0,24}?([一二三四五六七八九十\d]+)\s*个工作日')


def _num(s):
    if s.isdigit():
        return int(s)
    if s in CN_NUM:
        return CN_NUM[s]
    if '十' in s:
        a, b = s.split('十', 1)
        return (CN_NUM.get(a, 0) if a else 1) * 10 + (CN_NUM.get(b, 0) if b else 0)
    return None


def _workdays(d1, d2):
    n, d = 0, d1
    while d <= d2:
        if d.weekday() < 5:
            n += 1
        d += datetime.timedelta(days=1)
    return n


def check_dates(doc):
    """日期逻辑。
    规则：文书里写了「N 个工作日」才验算工作日（含首日 / 次日起算两种口径，任一对上即算对）；
    没写工作日、只写「N 天」的，按自然日算（含首尾）；两者都没写的，只报区间与自然日跨度，不判错。
    """
    issues, items, soft = [], [], []

    for p in doc.paras:
        t = doc.para_text(p)
        spans = [(m.start(), m.end()) for m in RANGE_RE.finditer(t)]

        # 同段日期倒序
        prev = None
        for m in DATE_RE.finditer(t):
            if any(a <= m.start() and m.end() <= b for a, b in spans):
                continue
            try:
                d = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                issues.append('无效日期 %s' % m.group(0))
                continue
            if prev and d < prev:
                soft.append('同一段内日期倒序：%s 在 %s 之后' % (d, prev))
            prev = d

        # 日期区间：只验算写明日数的情况
        for m in RANGE_RE.finditer(t):
            ym = re.search(r'(20\d{2})年', t)
            if ym:
                year = int(ym.group(1))
            else:
                dm = DATE_RE.search(t)
                year = int(dm.group(1)) if dm else datetime.date.today().year
            try:
                d1 = datetime.date(year, int(m.group(1)), int(m.group(2)))
                d2 = datetime.date(year, int(m.group(3)), int(m.group(4)))
                if d2 < d1:
                    d2 = datetime.date(year + 1, int(m.group(3)), int(m.group(4)))
            except ValueError:
                continue

            tail = t[m.end():m.end() + 40]
            natural = (d2 - d1).days + 1

            wd = re.search(r'([一二三四五六七八九十\d]+)\s*个工作日', tail)
            if wd:
                said = _num(wd.group(1))
                if said is None:
                    continue
                inc, nxt = _workdays(d1, d2), _workdays(d1 + datetime.timedelta(days=1), d2)
                if said in (inc, nxt):
                    items.append('%s 至 %s 写明 %d 个工作日，成立（含首日 %d／次日起算 %d）'
                                 % (d1, d2, said, inc, nxt))
                else:
                    issues.append('%s 至 %s 写明 %d 个工作日，实际含首日 %d 个、次日起算 %d 个'
                                  % (d1, d2, said, inc, nxt))
                continue

            day = re.search(r'([一二三四五六七八九十\d]+)\s*(?:天|日历日|自然日)(?!至|到)', tail)
            if day:
                said = _num(day.group(1))
                if said is None:
                    continue
                if said in (natural, natural - 1):
                    items.append('%s 至 %s 写明 %d 天，按自然日成立（含首尾 %d 天）'
                                 % (d1, d2, said, natural))
                else:
                    issues.append('%s 至 %s 写明 %d 天，按自然日实际 %d 天（含首尾）'
                                  % (d1, d2, said, natural))
                continue

            # 没写工作日、也没写天数：只报自然日跨度，不下结论
            items.append('%s 至 %s 未写工作日/天数，按自然日计 %d 天（含首尾）' % (d1, d2, natural))

    # 写了「星期X」的，核对星期
    for m in WEEK_RE.finditer(doc.text):
        try:
            d = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            continue
        said = m.group(4).replace('周', '星期')
        if said == '星期天':
            said = '星期日'
        real = '星期' + '一二三四五六日'[d.weekday()]
        if said != real:
            issues.append('%s 写成「%s」，实际是「%s」' % (d, m.group(4), real))

    if issues:
        return ('fail', '；'.join(issues), issues)
    if soft:
        return ('warn', '；'.join(soft + items), soft + items)
    if items:
        return ('pass', '；'.join(items), [])
    return ('info', '未发现可校验的日期区间', [])


def check_punct(doc):
    hits = []
    for i, p in enumerate(doc.paras, 1):
        t = doc.para_text(p)
        s = t.strip()
        if not s:
            continue
        if i in getattr(doc, 'toc_idx', set()):
            continue
        is_label = ('：' in s[:12] and len(s) < 24)
        for m in re.finditer(r'[\u4e00-\u9fff][,;:!?][\u4e00-\u9fff]', t):
            hits.append('段%d 中文夹英文标点「%s」' % (i, m.group(0)))
        for m in re.finditer(r'[\u4e00-\u9fff]\.[\u4e00-\u9fff]', t):
            hits.append('段%d 中文夹英文句点「%s」' % (i, m.group(0)))
        for m in re.finditer(r'[０-９Ａ-Ｚａ-ｚ]', t):
            hits.append('段%d 全角数字/字母「%s」' % (i, m.group(0)))
        for m in re.finditer(r'[，。；：、]{2,}', t):
            hits.append('段%d 连续标点「%s」' % (i, m.group(0)))
        # 汉字间多空格：只在正文长段落里查；短行多是标签/标题用空格对齐
        if not is_label and len(s) >= 40:
            for m in re.finditer(r'[\u4e00-\u9fff][ \u3000]{2,}[\u4e00-\u9fff]', t):
                hits.append('段%d 汉字间多空格「%s」' % (i, m.group(0)))
        lead = re.match(r'^[，。、；：？！）】」』”’%]', s)
        if lead and not is_label:
            hits.append('段%d 段首是标点「%s」（禁则）' % (i, lead.group(0)))
        for left, right in (('（', '）'), ('《', '》'), ('“', '”'), ('「', '」')):
            if min(t.count(left), t.count(right)) == 0 and len(t) < 40:
                continue          # 短行只有半边括号，多为跨段/文本框，不算错
            if t.count(left) != t.count(right):
                hits.append('段%d 括号/引号不配对：%s%d 个、%s%d 个'
                            % (i, left, t.count(left), right, t.count(right)))
    if hits:
        return ('warn', '%d 处：%s%s' % (len(hits), '；'.join(hits[:8]),
                                         ' …共 %d 处' % len(hits) if len(hits) > 8 else ''), hits)
    return ('pass', '标点与数字格式未发现问题', [])



def cn_to_int(s):
    """一~九十九 的中文数字转整数。"""
    CN = {'一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9}
    if not s:
        return None
    if '十' in s:
        a, _, b = s.partition('十')
        tens = CN.get(a, 1) if a else 1
        ones = CN.get(b, 0) if b else 0
        return tens * 10 + ones if b in CN or not b else None
    return CN.get(s)


def check_numbering(doc):
    """序号层级与跳号：一、（一）1.（1）"""
    levels = {'h1': [], 'h2': [], 'h3': [], 'h4': []}
    toc_idx = getattr(doc, 'toc_idx', set())
    for i, para in enumerate(doc.paras, 1):
        if i in toc_idx:
            continue              # 目录项里的编号不算正文序号
        t = doc.para_text(para).strip()
        if not t:
            continue
        m = re.match(r'^([一二三四五六七八九十]+)、', t)
        if m:
            levels['h1'].append((i, m.group(1), t[:24]))
            continue
        m = re.match(r'^[（(]([一二三四五六七八九十]+)[）)]', t)
        if m:
            levels['h2'].append((i, m.group(1), t[:24]))
            continue
        m = re.match(r'^(\d+)[.、．]', t)
        if m:
            levels['h3'].append((i, int(m.group(1)), t[:24]))
            continue
        m = re.match(r'^[（(](\d+)[）)]', t)
        if m:
            levels['h4'].append((i, int(m.group(1)), t[:24]))

    issues, notes = [], []
    for key, label in (('h1', '一级「一、」'), ('h2', '二级「（一）」'),
                       ('h3', '三级「1.」'), ('h4', '四级「（1）」')):
        seq = levels[key]
        if not seq:
            continue
        actual = []
        for i, raw, text in seq:
            n = cn_to_int(raw) if key in ('h1', 'h2') else raw
            if n is None:
                continue
            actual.append((i, n, text))
        for pos in range(1, len(actual)):
            prev, cur = actual[pos - 1], actual[pos]
            if cur[1] == prev[1] + 1:
                continue
            if cur[1] > prev[1] + 1:
                issues.append('%s 跳号：段%d 是 %d，上一处段%d 是 %d'
                              % (label, cur[0], cur[1], prev[0], prev[1]))
            else:
                notes.append('%s 段%d 重新编号（上一处段%d 是 %d）'
                             % (label, cur[0], prev[0], prev[1]))
        if actual and actual[0][1] != 1 and len(actual) >= 3:
            issues.append('%s 从 %d 开始，不是 1（段%d）' % (label, actual[0][1], actual[0][0]))
    if levels['h1'] and levels['h2'] and levels['h2'][0][0] < levels['h1'][0][0]:
        issues.append('二级标题（段%d）出现在一级标题（段%d）之前' % (levels['h2'][0][0], levels['h1'][0][0]))
    if issues:
        return ('warn', '；'.join(issues), issues)
    total = sum(len(v) for v in levels.values())
    if not total:
        return ('info', '未见「一、（一）1.（1）」式序号', [])
    return ('pass', '序号 %d 处，层级与编号连续' % total, notes)


def check_whitespace(doc):
    """空段、连续空段、手动换行、重复段"""
    empties, runs, breaks, dups, pagebreaks = [], [], [], {}, []
    prev_empty = False
    for i, para in enumerate(doc.paras, 1):
        t = doc.para_text(para)
        if not t.strip():
            empties.append(i)
            if prev_empty:
                runs.append(i)
            prev_empty = True
        else:
            prev_empty = False
        for br in para.iter(q('br')):
            kind = br.get(q('type')) or 'textWrapping'
            if kind == 'page':
                pagebreaks.append(i)
            else:
                breaks.append(i)
        key = re.sub(r'[\s\u3000，。；：、（）()《》【】“”".,;:]', '', t)
        if len(key) >= 12:
            dups.setdefault(key, []).append(i)
    issues = []
    dup_hits = [(v, k[:20]) for k, v in dups.items() if len(v) > 1]
    for paras, sample in dup_hits[:5]:
        issues.append('重复段落：段%s 内容相同「%s…」' % ('、'.join(map(str, paras)), sample))
    if breaks:
        issues.append('手动换行（Shift+Enter）%d 处：段%s' % (len(breaks), '、'.join(map(str, breaks[:8]))))
    if runs:
        issues.append('连续空段 %d 处：段%s' % (len(runs), '、'.join(map(str, runs[:8]))))
    info = '空段 %d 个，手动换行 %d 处，重复段 %d 组' % (len(empties), len(breaks), len(dup_hits))
    if pagebreaks:
        info += '（另有分页符 %d 处：段%s，属正常排版）' % (len(pagebreaks), '、'.join(map(str, pagebreaks[:6])))
    if issues:
        return ('warn', info + '。' + '；'.join(issues), issues)
    return ('pass', info, [])


SENSITIVE = [(d['label'], d['pattern']) for d in RULES['sensitive']]


def check_sensitive(doc):
    hits = []
    for i, para in enumerate(doc.paras, 1):
        t = doc.para_text(para)
        is_public_contact = bool(re.search(r'(监督|联系|举报|咨询|投诉)(电话|邮箱|方式)', t))
        for label, pat in SENSITIVE:
            if is_public_contact and label in ('手机号', '邮箱'):
                continue
            for m in re.finditer(pat, t):
                val = m.group(0)
                if label.startswith('银行卡') and re.match(r'^\d{17}[\dXx]\Z', val):
                    continue
                masked = (val[:3] + '*' * max(0, len(val) - 6) + val[-3:]) if len(val) > 6 else val
                hits.append('段%d %s %s' % (i, label, masked))
    if hits:
        return ('warn', '发现可能的个人敏感信息 %d 处：%s' % (len(hits), '；'.join(hits[:8])), hits)
    return ('pass', '未发现身份证号/手机号/邮箱等敏感信息', [])


def check_header_footer(doc):
    """页眉页脚与页码"""
    heads = [n for n in doc.names if re.match(r'word/header\d*\.xml', n)]
    foots = [n for n in doc.names if re.match(r'word/footer\d*\.xml', n)]
    has_page = False
    for n in foots + heads:
        raw = doc.z.read(n).decode('utf-8', 'ignore')
        if 'PAGE' in raw:
            has_page = True
    refs = len(list(doc.doc.iter(q('footerReference')))) + len(list(doc.doc.iter(q('headerReference'))))
    issues = []
    und = judge_official(doc)
    if not foots and not heads:
        issues.append('没有页眉页脚')
    if not has_page:
        issues.append('页眉页脚中没有页码域（PAGE）')
    if refs == 0 and (heads or foots):
        issues.append('有页眉页脚部件但没有被正文引用')
    detail = '页眉 %d 个、页脚 %d 个、页码域 %s' % (len(heads), len(foots), '有' if has_page else '无')
    if issues and und['kind'] in ('公文', '党内文书', '事务文书'):
        return ('warn', detail + '。' + '；'.join(issues) + '（%s建议加页码）' % und['kind'], issues)
    if issues:
        return ('info', detail + '。' + '；'.join(issues), issues)
    return ('pass', detail, [])

def check_roster(doc, und, names):
    """与外部名单比对（名单来自 Excel/CSV/TXT）。"""
    if not names:
        return ('info', '未提供名单', [])
    roster = set(n.strip() for n in names if n.strip())
    text = doc.text
    in_doc = set(n for n in roster if n in text)
    missing = sorted(roster - in_doc)
    issues = []
    if missing:
        issues.append('名单里有、文档里没出现 %d 人：%s' % (len(missing), '、'.join(missing[:15])))
    body_names = set()
    for m in re.finditer(r'([\u4e00-\u9fff]{2,4})同志', text):
        n = clean_name(m.group(1))
        if n:
            body_names.add(n)
    unknown = sorted(n for n in body_names if n not in roster)
    if unknown:
        issues.append('文档里出现、名单里没有 %d 人：%s' % (len(unknown), '、'.join(unknown[:15])))
    detail = '名单 %d 人，文档命中 %d 人' % (len(roster), len(in_roster := set(in_doc)))
    if issues:
        return ('warn', detail + '。' + '；'.join(issues), issues)
    return ('pass', detail + '，全部对上', [])


def read_roster(path):
    """读名单：.xlsx 取第一个「不像序号」的列；.csv/.txt 逐行（支持逗号/顿号）。"""
    names = []
    low = path.lower()
    if low.endswith('.xlsx'):
        import zipfile as zf
        with zf.ZipFile(path) as z:
            ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
            shared = []
            if 'xl/sharedStrings.xml' in z.namelist():
                root = ET.fromstring(z.read('xl/sharedStrings.xml'))
                for si in root.iter(ns + 'si'):
                    shared.append(''.join(t.text or '' for t in si.iter(ns + 't')))
            sheet = [n for n in z.namelist() if n.startswith('xl/worksheets/sheet')]
            if not sheet:
                return names
            root = ET.fromstring(z.read(sorted(sheet)[0]))
            for row in root.iter(ns + 'row'):
                cells = list(row.iter(ns + 'c'))
                texts = []
                for c in cells:
                    v = c.find(ns + 'v')
                    if v is None:
                        continue
                    val = shared[int(v.text)] if c.get('t') == 's' and v.text else (v.text or '')
                    texts.append(val.strip())
                if not texts:
                    continue
                pick = ''
                for t in texts:
                    if t and not re.match(r'^\d+[.、]?$', t):
                        pick = t
                        break
                if pick:
                    names.append(pick)
        return names
    with open(path, encoding='utf-8', errors='ignore') as fh:
        for line in fh:
            for part in re.split(r'[,，、;\t]', line):
                if part.strip():
                    names.append(part.strip())
    return names


def check_tables(doc):
    """表格规范：表头加粗、字号一致、空单元格、宽度是否超版心。"""
    tables = list(doc.doc.iter(q('tbl')))
    if not tables:
        return ('info', '没有表格', [])
    issues, info = [], []
    sect = doc.doc.find(q('body')).find(q('sectPr'))
    page_w = 11906
    margins = (1440, 1800, 1440, 1800)
    if sect is not None:
        pgsz = sect.find(q('pgSz'))
        if pgsz is not None and pgsz.get(q('w')):
            page_w = int(pgsz.get(q('w')))
        mar = sect.find(q('pgMar'))
        if mar is not None:
            margins = tuple(int(mar.get(q(k)) or 0) for k in ('top', 'right', 'bottom', 'left'))
    usable = page_w - margins[1] - margins[3]
    for ti, tbl in enumerate(tables, 1):
        rows = tbl.findall(q('tr'))
        if not rows:
            continue
        cols = max(len(r.findall(q('tc'))) for r in rows)
        sizes = set()
        for r in tbl.iter(q('r')):
            rpr = r.find(q('rPr'))
            if rpr is None:
                continue
            sz = rpr.find(q('sz'))
            if sz is not None:
                sizes.add(int(sz.get(q('val'))) / 2.0)
        head = rows[0]
        head_bold = any(r.find(q('rPr')) is not None and r.find(q('rPr')).find(q('b')) is not None
                        for r in head.iter(q('r')))
        empty = sum(1 for tc in tbl.iter(q('tc')) if not ''.join(t.text or '' for t in tc.iter(q('t'))).strip())
        tblw = tbl.find(q('tblPr') + '/' + q('tblW')) if tbl.find(q('tblPr')) is not None else None
        width = None
        if tblw is not None and tblw.get(q('type')) == 'dxa' and tblw.get(q('w')):
            width = int(tblw.get(q('w')))
        info.append('表%d：%d行×%d列' % (ti, len(rows), cols))
        if not head_bold and len(rows) > 1 and cols > 1:
            issues.append('表%d 表头没有加粗' % ti)
        if len(sizes) > 1:
            issues.append('表%d 字号不统一：%s' % (ti, '、'.join('%.0f磅' % x for x in sorted(sizes))))
        if empty:
            issues.append('表%d 有 %d 个空单元格' % (ti, empty))
        if width and width > usable:
            issues.append('表%d 宽 %d 超过版心 %d' % (ti, width, usable))
    text = '；'.join(info)
    if issues:
        return ('warn', text + '。' + '；'.join(issues), issues)
    return ('pass', text + '，规范', [])



def check_rich(doc, und=None):
    """富内容盘点：引用上标、超链接、图片、表格、域。用于核对“套版前后这些都没丢”。"""
    sup, sup_texts = 0, []
    for r in doc.doc.iter(q('r')):
        rpr = r.find(q('rPr'))
        if rpr is None:
            continue
        va = rpr.find(q('vertAlign'))
        if va is not None and va.get(q('val')) == 'superscript':
            t = ''.join(x.text or '' for x in r.iter(q('t')))
            if t.strip():
                sup += 1
                if len(sup_texts) < 6:
                    sup_texts.append(t.strip()[:12])
    links = len(list(doc.doc.iter(q('hyperlink'))))
    fields = len(list(doc.doc.iter(q('fldChar'))))
    images = len([n for n in doc.names if n.startswith('word/media/')])
    tables = len(list(doc.doc.iter(q('tbl'))))
    parts, items = [], []
    if links:
        parts.append('超链接 %d 处' % links)
        items.append('超链接 %d 处' % links)
    if sup:
        parts.append('上标引用 %d 处%s' % (sup, ('（如 ' + '、'.join(sup_texts) + '）') if sup_texts else ''))
        items.append('上标引用 %d 处：%s' % (sup, '、'.join(sup_texts)))
    if images:
        parts.append('图片 %d 张' % images)
        items.append('图片 %d 张' % images)
    if tables:
        parts.append('表格 %d 个' % tables)
        items.append('表格 %d 个' % tables)
    if fields:
        parts.append('域 %d 个' % fields)
    if not parts:
        return 'info', '未发现超链接、上标引用、图片、表格或域', []
    return 'info', '；'.join(parts), items


CHECKS = [
    ('placeholders', '占位符残留', check_placeholders),
    ('names', '姓名一致性', check_names),
    ('marks', '遗留标记（底纹/批注/修订/隐藏）', check_marks),
    ('fonts', '字体与内嵌', check_fonts),
    ('layout', '版式统一性', check_layout),
    ('counts', '字数与页数', check_counts),
    ('dates', '日期逻辑', check_dates),
    ('punct', '标点与数字', check_punct),
    ('numbering', '序号层级与跳号', check_numbering),
    ('whitespace', '空段与重复段', check_whitespace),
    ('sensitive', '敏感信息', check_sensitive),
    ('headerfooter', '页眉页脚与页码', check_header_footer),
    ('tables', '表格规范', check_tables),
    ('rich', '引用/链接/图表', check_rich),
    ('roster', '名单比对', check_roster),
]


# ---------------------------------------------------------------- 版式估算（Word 不可用时）

KINSOKU_HEAD = '，。、；：？！）】」』”’》%‰℃'


def _char_width(ch):
    if ord(ch) > 0x2E80:
        return 1.0
    return 0.5


def estimate_layout(doc):
    """不依赖 Word，按页面尺寸/字号/行距估算页码与页内行号。返回 (loc, pages, bad_lines)。"""
    body = doc.doc.find(q('body'))
    sect = body.find(q('sectPr')) if body is not None else None
    page_w, page_h = 11906, 16838
    top = bottom = 1440
    left = right = 1800
    if sect is not None:
        pg = sect.find(q('pgSz'))
        if pg is not None:
            page_w = int(pg.get(q('w')) or page_w)
            page_h = int(pg.get(q('h')) or page_h)
        mar = sect.find(q('pgMar'))
        if mar is not None:
            top = int(mar.get(q('top')) or top)
            bottom = int(mar.get(q('bottom')) or bottom)
            left = int(mar.get(q('left')) or left)
            right = int(mar.get(q('right')) or right)
    usable_w = max(page_w - left - right, 2000)
    usable_h = max(page_h - top - bottom, 3000)

    # 第一遍：统计全文主流行高与字号（按字数加权），没有显式设置的段落沿用主流值
    line_weight, size_weight = {}, {}
    for para in doc.paras:
        t = doc.para_text(para)
        if not t.strip():
            continue
        ppr = para.find(q('pPr'))
        if ppr is not None:
            sp = ppr.find(q('spacing'))
            if sp is not None and sp.get(q('line')):
                line_weight[float(sp.get(q('line')))] = line_weight.get(float(sp.get(q('line'))), 0) + len(t)
        for r in para.iter(q('r')):
            rpr = r.find(q('rPr'))
            if rpr is not None and rpr.find(q('sz')) is not None:
                v = int(rpr.find(q('sz')).get(q('val')))
                size_weight[v] = size_weight.get(v, 0) + len(t)
    main_line = max(line_weight, key=line_weight.get) if line_weight else None
    main_size = max(size_weight, key=size_weight.get) if size_weight else 21

    loc, bad_lines = {}, []
    y = 0.0
    page = 1
    page_para = 0
    for i, para in enumerate(doc.paras, 1):
        text = doc.para_text(para)
        sizes = [int(r.find(q('rPr')).find(q('sz')).get(q('val')))
                 for r in para.iter(q('r'))
                 if r.find(q('rPr')) is not None and r.find(q('rPr')).find(q('sz')) is not None]
        size_pt = (max(sizes) / 2.0) if sizes else (main_size / 2.0)
        unit = size_pt * 20.0
        ppr = para.find(q('pPr'))
        line_tw = None
        first_indent = 0
        if ppr is not None:
            sp = ppr.find(q('spacing'))
            if sp is not None and sp.get(q('line')) and sp.get(q('lineRule')) in ('exact', 'atLeast'):
                line_tw = float(sp.get(q('line')))
            ind = ppr.find(q('ind'))
            if ind is not None and ind.get(q('firstLine')):
                first_indent = float(ind.get(q('firstLine')))
        line_h = line_tw or main_line or (size_pt * 1.15 * 20)

        capacity = max(usable_w / unit, 1.0)
        first_cap = max((usable_w - first_indent) / unit, 1.0)
        text_len = len(text)
        rough = 1
        used = 0.0
        cap = first_cap
        for ch in text:
            w = _char_width(ch)
            if used + w > cap:
                rough += 1
                used = 0.0
                cap = capacity
            used += w
        if not text.strip():
            rough = 1

        start_page, start_line, start_para = page, int(round(y / line_h)) + 1, page_para + 1
        for _ in range(max(rough, 1)):
            if y + line_h > usable_h:
                page += 1
                y = 0.0
                page_para = 0
            y += line_h
        page_para += 1
        loc[i] = (start_page, start_para, start_line)

        # 行首标点（估算）；名单类长段落跳过
        if text.strip() and (text.count('，') + text.count('、')) < 10:
            used2, cap2 = 0.0, first_cap
            for ch in text:
                w = _char_width(ch)
                if used2 + w > cap2:
                    if ch in KINSOKU_HEAD:
                        bad_lines.append((i, ch))
                    used2, cap2 = 0.0, capacity
                used2 += w

    seen, uniq = set(), []
    for it in bad_lines:
        if it not in seen:
            seen.add(it)
            uniq.append(it)
    return loc, page, uniq


def review(path, stale, locate=True, roster_names=None, force_estimate=False):
    head = b''
    try:
        with open(path, 'rb') as _f:
            head = _f.read(8)
    except Exception:
        pass
    if head[:4] == b'\xd0\xcf\x11\xe0':
        raise RuntimeError('这个文件是加密的（设了打开密码）或是老式二进制格式，读不了；'
                           '请用 Word 打开后“另存为”不加密的 .docx 再试')
    if not zipfile.is_zipfile(path):
        raise RuntimeError('这不是有效的 .docx 文件（可能已损坏，或只是改了扩展名）')

    if path.lower().endswith('.doc'):
        conv, why = convert_doc_to_docx(path)
        if not conv:
            raise RuntimeError(why)
        path = conv

    doc = Doc(path)
    und = understand(doc)
    results = []
    for key, title, fn in CHECKS:
        if key == 'placeholders':
            status, detail, items = fn(doc, stale)
        elif key == 'names':
            status, detail, items = fn(doc, und)
        elif key == 'fonts':
            status, detail, items = fn(doc, und)
        elif key == 'roster':
            status, detail, items = fn(doc, und, roster_names or [])
        else:
            status, detail, items = fn(doc)
        results.append({'key': key, 'title': title, 'status': status,
                        'detail': detail, 'items': items})
    loc, loc_note = (None, '')
    if force_estimate:
        loc, pages_est, bad_lines = estimate_layout(doc)
        loc_note = '页码/行号为估算值（按字宽与行距推，未用 Word 排版）'
        if bad_lines:
            results.append({'key': 'kinsoku', 'title': '行首标点（估算）', 'status': 'warn',
                            'detail': '按估算换行位置，%d 处行首是标点：%s' % (
                                len(bad_lines), '；'.join('段%d「%s」' % b for b in bad_lines[:8])),
                            'items': ['段%d 行首标点「%s」' % b for b in bad_lines]})
        add_locators(results, loc)
    elif locate:
        loc, loc_note = locate_with_word(path)
        if not loc:
            loc, pages_est, bad_lines = estimate_layout(doc)
            loc_note = 'Word 不可用，页码/行号为估算值（按字宽与行距推）'
            if bad_lines:
                results.append({'key': 'kinsoku', 'title': '行首标点（估算）',
                                'status': 'warn',
                                'detail': '按估算换行位置，%d 处行首是标点：%s' % (
                                    len(bad_lines), '；'.join('段%d「%s」' % b for b in bad_lines[:8])),
                                'items': ['段%d 行首标点「%s」' % b for b in bad_lines]})
        add_locators(results, loc)
    return {'file': path, 'name': doc.name, 'understanding': und,
            'summary': summarize(und, doc), 'results': results,
            'loc_note': loc_note, 'located': bool(loc)}


QUESTION_TMPL = {
    'names': ('名单与正文的人名关系是否符合程序？',
              ['符合程序（主角本就不该在名单内）', '确有问题（名单漏人或写错）', '需要我人工核对']),
    'layout': ('这些段落格式差异是刻意安排（标题/落款/名单）还是要统一？',
               ['刻意，保持', '需要统一', '需要我人工看']),
    'fonts': ('这些公文专用字体需要内嵌进文件吗？', ['需要内嵌', '不需要', '需要我人工判断']),
    'marks': ('这些底纹/批注/修订是否必须清除？', ['必须清除', '可以保留', '需要我人工判断']),
    'dates': ('日期与工作日数是否正确？', ['正确', '确实要改', '需要我人工核对']),
    'placeholders': ('这些内容是否为刻意保留？', ['刻意保留', '确实要改', '需要我人工判断']),
    'punct': ('这些标点/数字问题是否需要处理？', ['需要改', '不必改', '需要我人工判断']),
}


def build_questions(rep):
    qs = []
    und = rep['understanding']
    for r in rep['results']:
        if r['status'] not in ('warn', 'fail'):
            continue
        text, options = QUESTION_TMPL.get(r['key'], ('这一项是否需要处理？',
                                                     ['需要处理', '不必处理', '需要我人工判断']))
        ctx = '文书类型：%s；主角：%s；身份：%s。' % (
            und['type'], und['protagonist'] or '未识别', und['identity'])
        qs.append({
            'id': r['key'],
            'topic': r['title'],
            'status': r['status'],
            'context': ctx,
            'question': text,
            'options': options,
            'finding': r['detail'],
        })
    return {'file': rep['file'], 'summary': rep['summary'], 'questions': qs}


def apply_answers(rep, answers):
    """把 DSH/人工的判定回填进报告。verdict: ok | issue | ignore"""
    by_key = {}
    for key, val in answers.items():
        if isinstance(val, dict):
            by_key[key] = val
        else:
            by_key[key] = {'verdict': val, 'reason': ''}
    for r in rep['results']:
        if r['key'] not in by_key:
            continue
        a = by_key[r['key']]
        verdict = str(a.get('verdict', '')).lower()
        reason = a.get('reason', '')
        tag = '（判定：%s%s）' % (verdict, '，' + reason if reason else '')
        if verdict in ('ok', 'expected', 'pass'):
            r['status'] = 'pass' if r['status'] != 'fail' else 'warn'
            r['detail'] = r['detail'] + tag
        elif verdict in ('issue', 'fail'):
            r['status'] = 'fail'
            r['detail'] = r['detail'] + tag
        elif verdict in ('ignore', 'skip'):
            r['status'] = 'info'
            r['detail'] = r['detail'] + '（按判定跳过）'
    return rep


COMMENT_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'
COMMENT_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'


def write_comments(src, dst, rep):
    """把问题写成 Word 批注（另存一份；已有批注保留并追加）。"""
    with zipfile.ZipFile(src) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    data = dict((i.filename, d) for i, d in items)
    root = ET.fromstring(data['word/document.xml'])
    paras = list(root.iter(q('p')))

    mapping = {}
    for r in rep['results']:
        if r['status'] not in ('warn', 'fail'):
            continue
        source = r['items'] if r['items'] else [r['detail']]
        for item in source:
            if not isinstance(item, str):
                continue
            idxs = [int(x) for x in re.findall(r'段(\d+)', item)]
            for idx in idxs:
                mapping.setdefault(idx, []).append(r['title'] + '：' + item)

    ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    # 已有批注：保留，id 从最大值 +1 开始
    old_inner = ''
    base_id = 0
    if 'word/comments.xml' in data:
        raw_old = data['word/comments.xml'].decode('utf-8', 'ignore')
        ids = [int(x) for x in re.findall(r'<w:comment[^>]*w:id="(\d+)"', raw_old)]
        base_id = (max(ids) + 1) if ids else 1
        m = re.search(r'<w:comments[^>]*>(.*)</w:comments>', raw_old, re.S)
        if m:
            old_inner = m.group(1)

    added = []
    for pos, idx in enumerate(sorted(mapping), 1):
        if idx < 1 or idx > len(paras):
            continue
        para = paras[idx - 1]
        runs = para.findall(q('r'))
        real_id = base_id + pos - 1
        start_el = ET.Element(q('commentRangeStart'))
        start_el.set(q('id'), str(real_id))
        end_el = ET.Element(q('commentRangeEnd'))
        end_el.set(q('id'), str(real_id))
        ref = ET.Element(q('r'))
        rpr = ET.SubElement(ref, q('rPr'))
        st = ET.SubElement(rpr, q('rStyle'))
        st.set(q('val'), 'CommentReference')
        cr = ET.SubElement(ref, q('commentReference'))
        cr.set(q('id'), str(real_id))

        if runs:
            para.insert(list(para).index(runs[0]), start_el)
        else:
            para.insert(0, start_el)
        para.append(end_el)
        para.append(ref)
        added.append((real_id, chr(10).join(mapping[idx])))

    if not added:
        return 0, '没有需要批注的问题'

    chunks = [old_inner]
    for cid, text in added:
        body = ''.join('<w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>'
                       % ln.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                       for ln in text.split(chr(10)) if ln.strip())
        chunks.append('<w:comment w:id="%d" w:author="docx-review" w:initials="DR">%s</w:comment>'
                      % (cid, body))
    data['word/comments.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                                 '<w:comments xmlns:w="' + ns + '">' + ''.join(chunks)
                                 + '</w:comments>').encode('utf-8')

    rels_name = 'word/_rels/document.xml.rels'
    rels = data.get(rels_name, b'').decode('utf-8')
    if 'comments.xml' not in rels:
        used = set(re.findall(r'Id="rId(\d+)"', rels))
        nxt = 1
        while str(nxt) in used:
            nxt += 1
        add = '<Relationship Id="rId%d" Type="%s" Target="comments.xml"/>' % (nxt, COMMENT_REL)
        rels = rels.replace('</Relationships>', add + '</Relationships>')
        data[rels_name] = rels.encode('utf-8')

    ct = data['[Content_Types].xml'].decode('utf-8')
    if 'comments+xml' not in ct:
        ct = ct.replace('</Types>',
                        '<Override PartName="/word/comments.xml" ContentType="' + COMMENT_CT + '"/></Types>')
        data['[Content_Types].xml'] = ct.encode('utf-8')

    ET.register_namespace('w', W)
    xml_bytes = ET.tostring(root, xml_declaration=True, encoding='UTF-8')
    data['word/document.xml'] = xml_bytes.replace(
        b"<?xml version='1.0' encoding='UTF-8'?>",
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', 1)

    order = [info.filename for info, _ in items]
    extra = [k for k in data if k not in order]
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for info, _ in items:
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, data[info.filename])
        for k in extra:
            zi = zipfile.ZipInfo(k, date_time=(2026, 11, 26, 12, 0, 0))
            zi.compress_type = zipfile.ZIP_DEFLATED
            zout.writestr(zi, data[k])
    return len(added), ''


def render_text(rep):
    bad = [r for r in rep['results'] if r['status'] == 'fail']
    warn = [r for r in rep['results'] if r['status'] == 'warn']
    print('')
    print('=' * 72)
    print('文件: %s' % rep['name'])
    print('理解: %s' % rep['summary'])
    print('结论: %s' % ('不通过 %d 项、告警 %d 项' % (len(bad), len(warn))
                       if bad or warn else '全部通过'))
    print('=' * 72)
    for r in rep['results']:
        print('%s %-24s %s' % (MARK.get(r['status'], '[?]'), r['title'], r['detail']))
    print('')


def main():
    ap = argparse.ArgumentParser(description='检查 .docx：占位符/姓名/遗留标记/字体/版式/字数/日期/标点')
    ap.add_argument('files', nargs='+', help='一个或多个 .docx')
    ap.add_argument('--stale', action='append', default=[], help='必须清除的旧内容，如 --stale 师浩洋')
    ap.add_argument('--json', dest='json_out', help='结果写入 JSON')
    ap.add_argument('--md', dest='md_out', help='结果写入 Markdown')
    ap.add_argument('--quiet', action='store_true', help='只输出结论')
    ap.add_argument('--no-convert', action='store_true', help='不自动把 .doc 转成 .docx（默认会自动转换）')
    ap.add_argument('--no-locate', action='store_true', help='不调用 Word 取页码/行号（快，但只报段号）')
    ap.add_argument('--estimate', action='store_true', help='不用 Word，按字宽行距估算页码/行号与行首标点')
    ap.add_argument('--comments', metavar='路径', help='把问题写成 Word 批注，另存到这里（文件或目录）')
    ap.add_argument('--roster', metavar='名单', help='外部名单（.xlsx/.csv/.txt），与文档中的人名比对')
    ap.add_argument('--summary', metavar='汇总.md', help='多文档汇总表：文件名 × 各检查项')
    ap.add_argument('--ask', dest='ask_out', help='生成问询单 JSON，交 DSH 回答')
    ap.add_argument('--answers', dest='answers_in', help='回填 DSH/人工判定 JSON')
    args = ap.parse_args()

    roster_names = []
    if args.roster:
        try:
            roster_names = read_roster(args.roster)
        except Exception as e:
            print('[X] 读名单失败：%s' % e)

    answers = {}
    if args.answers_in and os.path.isfile(args.answers_in):
        with open(args.answers_in, encoding='utf-8') as fh:
            answers = json.load(fh)

    reports, any_fail, opened, pending = [], False, 0, []
    for f in args.files:
        if not os.path.isfile(f):
            print('[X] 找不到文件: %s' % f)
            continue
        low = f.lower()
        if not (low.endswith('.docx') or low.endswith('.doc')):
            print('[X] 只支持 .docx / .doc: %s' % f)
            continue

        work, note, temp = f, '', False
        if low.endswith('.doc'):
            if args.no_convert:
                print('[X] 已禁用自动转换，请先另存为 .docx: %s' % f)
                continue
            converted, note = convert_doc_to_docx(f)
            if not converted:
                print('[X] 打不开 %s：%s' % (os.path.basename(f), note))
                continue
            work, temp = converted, True

        try:
            rep = review(work, args.stale, locate=not args.no_locate, roster_names=roster_names,
                        force_estimate=args.estimate)
            rep['name'] = os.path.basename(f)
            rep['file'] = f
            if note:
                rep['summary'] = rep['summary'] + '（' + note + '）'
            opened += 1
        except Exception as e:
            print('[X] 打不开 %s: %s' % (f, e))
            continue
        if args.comments and any(r['status'] in ('warn', 'fail') for r in rep['results']):
            if os.path.isdir(args.comments):
                out_c = os.path.join(args.comments, os.path.splitext(os.path.basename(f))[0] + '_已批注.docx')
            else:
                out_c = args.comments
            n, err = write_comments(work, out_c, rep)
            print('批注：%s' % ('已写入 %d 条 → %s' % (n, out_c) if not err else err))

        if temp:
            try:
                os.remove(work)
                os.rmdir(os.path.dirname(work))
            except OSError:
                pass

        if answers:
            key = os.path.basename(f)
            merged = {}
            merged.update(answers.get('*', {}))
            merged.update(answers.get(key, {}))
            if merged:
                rep = apply_answers(rep, merged)
        reports.append(rep)
        if any(r['status'] == 'fail' for r in rep['results']):
            any_fail = True
        if args.ask_out:
            pending.append(build_questions(rep))
        if rep.get('loc_note') and not args.quiet:
            print('提示：%s' % rep['loc_note'])
        if args.quiet:
            bad = [r['title'] for r in rep['results'] if r['status'] == 'fail']
            print('%s: %s' % (rep['name'], ('不通过 -> ' + '、'.join(bad)) if bad else 'OK'))
        else:
            render_text(rep)

    if args.ask_out:
        with open(args.ask_out, 'w', encoding='utf-8') as fh:
            json.dump(pending, fh, ensure_ascii=False, indent=2)
        total_q = sum(len(x['questions']) for x in pending)
        print('问询单已写入 %s（共 %d 个待问事项）' % (args.ask_out, total_q))
        for item in pending:
            print('  文件 %s：%s' % (item['file'], item['summary']))
            for q in item['questions']:
                print('   - [%s] %s' % (q['topic'], q['question']))
                print('     现状：%s' % q['finding'][:90])

    if args.summary and reports:
        keys = [r['key'] for r in reports[0]['results']]
        titles = [r['title'] for r in reports[0]['results']]
        lines = ['# 批量检查汇总', '', '| 文件 | ' + ' | '.join(titles) + ' | 结论 |',
                 '|---|' + '---|' * len(titles) + '---|']
        for rep in reports:
            cells = []
            for r in rep['results']:
                cells.append({'pass': 'OK', 'warn': '!', 'fail': 'X', 'info': '-'}.get(r['status'], '?'))
            bad = sum(1 for r in rep['results'] if r['status'] == 'fail')
            warn = sum(1 for r in rep['results'] if r['status'] == 'warn')
            lines.append('| %s | %s | %s |' % (rep['name'], ' | '.join(cells),
                                                 ('不通过%d/告警%d' % (bad, warn)) if (bad or warn) else '通过'))
        with open(args.summary, 'w', encoding='utf-8') as fh:
            fh.write(chr(10).join(lines))
        print('汇总已写入 %s' % args.summary)

    if args.json_out:
        with open(args.json_out, 'w', encoding='utf-8') as fh:
            json.dump(reports, fh, ensure_ascii=False, indent=2)
        print('JSON 已写入 %s' % args.json_out)
    if args.md_out:
        lines = ['# 文档检查报告', '']
        for rep in reports:
            lines += ['## %s' % rep['name'], '',
                      '> %s' % rep.get('summary', ''), '',
                      '| 检查项 | 结果 | 说明 |', '|---|---|---|']
            for r in rep['results']:
                lines.append('| %s | %s | %s |'
                             % (r['title'], {'pass': '通过', 'warn': '告警', 'fail': '不通过', 'info': '信息'}.get(r['status'], r['status']),
                                r['detail'].replace('|', '/')))
            lines.append('')
        with open(args.md_out, 'w', encoding='utf-8') as fh:
            fh.write('\n'.join(lines))
        print('Markdown 已写入 %s' % args.md_out)

    if opened == 0:
        return 2
    return 1 if any_fail else 0


if __name__ == '__main__':
    sys.exit(main())
