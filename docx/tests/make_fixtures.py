#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成回归样例 .docx（纯标准库，不依赖 python-docx）。"""
import os
import zipfile

NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
CT = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>'''
RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''


def para(text, first_line=420, size=32, font='仿宋_GB2312', highlight=None, bold=False):
    rpr = '<w:rPr><w:rFonts w:ascii="%s" w:eastAsia="%s"/><w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (
        font, font, size, size)
    if bold:
        rpr += '<w:b/>'
    if highlight:
        rpr += '<w:highlight w:val="%s"/>' % highlight
    rpr += '</w:rPr>'
    return ('<w:p><w:pPr><w:spacing w:line="560" w:lineRule="exact"/>'
            '<w:ind w:firstLine="%d"/></w:pPr><w:r>%s<w:t xml:space="preserve">%s</w:t></w:r></w:p>'
            % (first_line, rpr, text))


def build(path, paras):
    body = ''.join(paras)
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document xmlns:w="%s"><w:body>%s'
           '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
           '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992"/></w:sectPr>'
           '</w:body></w:document>' % (NS, body))
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', CT)
        z.writestr('_rels/.rels', RELS)
        z.writestr('word/document.xml', doc)


def main():
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'fixtures')
    os.makedirs(out, exist_ok=True)

    build(os.path.join(out, 'ok_notice.docx'), [
        para('关于拟接收张三同志为中共预备党员的公示'),
        para('经召开支部党员大会研究，拟将张三同志接收为中共预备党员，现公示如下：'),
        para('公示时间为2026年11月27日至2026年12月4日（公示时间为5个工作日）。'),
        para('监督电话：0372-2171010；监督邮箱：zzb@example.com。'),
        para('示例学院学生党支部'),
        para('2026年11月27日'),
    ])

    build(os.path.join(out, 'bad_placeholder.docx'), [
        para('关于拟接收XXX同志为中共预备党员的公示'),
        para('学号：××××××，班级：【待填】。'),
    ])

    build(os.path.join(out, 'bad_marks.docx'), [
        para('会议内容：讨论接收张三同志为预备党员事宜。', highlight='yellow'),
        para('正文正常的一段话，用来对照。'),
    ])

    build(os.path.join(out, 'bad_dates.docx'), [
        para('公示时间为2026年11月27日至2026年12月3日，共5天。'),
        para('会议于2026年11月27日 星期四 召开。'),
    ])

    build(os.path.join(out, 'mixed_layout.docx'), [
        para('第一段正文，长度足够参与版式比较，用来判断缩进是否一致。', first_line=420),
        para('第二段正文，长度也足够参与比较，缩进设置与第一段相同。', first_line=420),
        para('第三段正文，长度同样足够，但缩进与前面两段不同。', first_line=200),
        para('第四段正文，长度足够，缩进同样保持与其他段不同。', first_line=200),
    ])
    print('fixtures 已生成：', out)


if __name__ == '__main__':
    main()
