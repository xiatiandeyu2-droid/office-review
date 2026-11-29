# -*- coding: utf-8 -*-
"""生成「写法不规范」和「信息不全」两组夹具（全部虚构数据）。"""
import io
import os
import sys

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
FIX = os.path.join(HERE, 'fixtures')
TPL = os.path.join(HERE, 'template_base.xlsx')

# 虚构人物：110101 = 北京市东城区，2000-01-01 之后，末位按国标算好
P1 = ['242710900', '张三', '男', '2000-01-01', '汉族', '110101200001010010',
      '共青团员', '无宗教信仰', '北京市/市辖区/东城区', '城镇', '北京市/市辖区', '无',
      '', '', '', '示例学院', '示例专业', '2024',
      '示例专业本科2404班', '4', '本科', '示例大学东校区',
      '13800138000', 'zhangsan@example.com', '123456789', 'wxid_zhangsan', '13900139000',
      '北京市东城区长安街1号']
P2 = ['242710901', '李四', '女', '2000-02-02', '回族', '110101200002020029',
      '群众', '无宗教信仰', '北京市/市辖区/西城区', '农村', '北京市/市辖区', '无',
      '', '', '', '示例学院', '示例专业', '2024',
      '示例专业本科2404班', '4', '本科', '示例大学东校区',
      '13800138001', 'lisi@example.com', '123456788', 'wxid_lisi', '13900139001',
      '北京市西城区复兴门大街2号']
P3 = ['242710902', '王五', '男', '2000-03-03', '汉族', '110101200003030037',
      '共青团员', '无宗教信仰', '北京市/市辖区/朝阳区', '城镇', '北京市/市辖区', '无',
      '', '', '', '示例学院', '示例专业', '2024',
      '示例专业本科2404班', '4', '本科', '示例大学东校区',
      '13800138002', 'wangwu@example.com', '123456787', 'wxid_wangwu', '13900139002',
      '北京市朝阳区建国路3号']


def build(name, rows):
    wb = openpyxl.load_workbook(TPL)
    ws = wb[wb.sheetnames[0]]
    ws.title = 'sheet'
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            ws.cell(row=3 + i, column=j + 1).value = v
    wb.save(os.path.join(FIX, name))
    print('  生成', name)


def main():
    # 一、写法全不规范（内容都对）
    a = list(P1)
    a[0] = ' 242710900 '
    a[1] = ' 张三 '
    a[2] = '男生'
    a[3] = '2000年1月1日'
    a[4] = '汉'
    a[5] = '110101 2000 0101 0010'
    a[6] = '团员'
    a[7] = '无'
    a[8] = '北京市市辖区东城区'
    a[9] = '农'
    a[10] = '北京'
    a[11] = '没有'
    a[18] = '本科2404班'
    a[20] = '本科在读'
    a[21] = '东校区'
    a[22] = '138-0013-8000'
    a[23] = 'ZhangSan＠Example.com'
    a[26] = '139 0013 9000'
    a[27] = '东城区长安街001号'
    b = list(P2)
    b[3] = '2000/2/2'
    b[5] = '110101200002020029'
    build('nonstandard.xlsx', [a, b])

    # 二、信息不全（空格 + 半截）
    c = list(P1)
    c[3] = '2000-01'                    # 缺日
    c[5] = '110101 2000 0101'           # 缺位
    c[7] = ''                           # 空
    c[9] = ''
    c[11] = ''
    c[16] = ''                          # 专业空
    c[19] = ''                          # 学制空
    c[22] = '138-0013-800'              # 手机缺 1 位
    c[23] = ''                          # 邮箱空
    c[27] = ''                          # 地址空
    d = list(P2)
    for i in range(0, 28):
        d[i] = '' if i not in (0, 1) else d[i]
    e = list(P3)
    for i in range(0, 28):
        if i not in (0, 1, 2, 3, 5, 8, 22):
            e[i] = ''
    build('incomplete.xlsx', [c, d, e])
    print('完成')


if __name__ == '__main__':
    main()
