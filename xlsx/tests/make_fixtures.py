# -*- coding: utf-8 -*-
"""生成回归测试夹具：一份完全正确的表 + 一份各类错误表。"""
import io, os, sys
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
FIX = os.path.join(HERE, 'fixtures')
os.makedirs(FIX, exist_ok=True)
TPL = os.path.join(HERE, 'template_base.xlsx')

# 基础模板（无字典表时用 --no-dict；这里生成一份带最小字典的）
def make_base(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'sheet'
    heads = ['学号', '姓名', '性别', '出生日期', '民族', '身份证件号', '政治面貌', '宗教信仰',
             '户口所在地', '户口类别', '生源地', '既往病史', '抖音账号', '小红书账号', '快手账号',
             '院系', '专业', '现在年级', '班级', '学制', '学生类别', '校区',
             '联系电话', '电子信箱', 'QQ号', '微信号', '家庭电话', '家庭地址']
    ws.append(heads)
    ws.append(['2627xxxxx', 'xxx', '只能填“男”或“女”', '年-月-日', '汉族', '18位', '政治面貌',
               '无宗教信仰', '省/市/区', '城镇/农村', '同户口地', '无', '留空', '留空', '留空',
               '院系', '专业', '2025', '班级', '4', '本科', '校区', '手机', '邮箱', 'QQ',
               '微信', '家长手机', '详细地址'])
    d = wb.create_sheet('字典表')
    d.append(['性别', '民族', '政治面貌', '宗教信仰', '户口所在地', '户口类别', '生源地',
              '院系', '专业', '班级', '学生类别', '校区'])
    rows = {
        '性别': ['男', '女'],
        '民族': ['汉族', '回族', '蒙古族'],
        '政治面貌': ['中共党员', '中共预备党员', '共青团员', '群众'],
        '宗教信仰': ['无宗教信仰', '佛教', '基督教'],
        '户口所在地': ['北京市/市辖区/东城区', '/北京市/东城区'],
        '户口类别': ['城镇', '农村'],
        '生源地': ['北京市/市辖区/东城区', '北京市/市辖区', '河南省'],
        '院系': ['示例学院', '文法学院'],
        '专业': ['机械设计制造及其自动化', '学前教育'],
        '班级': ['机械设计制造及其自动化本科2404班'],
        '学生类别': ['本科', '专科', '专升本'],
        '校区': ['示例大学东校区', '示例大学西校区'],
    }
    for i in range(max(len(v) for v in rows.values())):
        line = []
        for col in ['性别', '民族', '政治面貌', '宗教信仰', '户口所在地', '户口类别', '生源地',
                    '院系', '专业', '班级', '学生类别', '校区']:
            vals = rows[col]
            line.append(vals[i] if i < len(vals) else None)
        d.append(line)
    wb.save(path)

make_base(TPL)

GOOD = ['242710900', '张三', '男', '2000-01-01', '汉族', '110101200001010010',
        '共青团员', '无宗教信仰', '北京市/市辖区/东城区', '农村', '北京市/市辖区', '无',
        '', '', '', '示例学院', '机械设计制造及其自动化', '2024',
        '机械设计制造及其自动化本科2404班', '4', '本科', '示例大学东校区',
        '13800138000', 'zs@example.com', '123456789', 'wxid_zs', '13900139000',
        '北京市东城区长安街1号']

def build(path, rows):
    wb = openpyxl.load_workbook(TPL)
    ws = wb[wb.sheetnames[0]]
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            ws.cell(row=3 + i, column=j + 1).value = v
    wb.save(path)

# 全部正确
build(os.path.join(FIX, 'good.xlsx'), [GOOD])

# 各类错误各一行，便于断言具体单元格
bad = list(GOOD); bad[2] = '男生'                     # C 列 性别
build(os.path.join(FIX, 'bad_enum.xlsx'), [bad])

bad = list(GOOD); bad[1] = '李A四'                    # B 列 姓名混字母
build(os.path.join(FIX, 'bad_name.xlsx'), [bad])

bad = list(GOOD); bad[5] = '110101200001010011'        # F 列 校验位错
build(os.path.join(FIX, 'bad_id.xlsx'), [bad])

bad = list(GOOD); bad[5] = GOOD[5][:17] + 'x'          # F 列 末位小写 x（前面的位不动）
build(os.path.join(FIX, 'bad_id_x.xlsx'), [bad])

bad = list(GOOD); bad[3] = '2000-06-15'                # D 列 与身份证不符
build(os.path.join(FIX, 'bad_birth.xlsx'), [bad])

bad = list(GOOD); bad[8] = '北京市市辖区东城区'         # I 列 缺斜杠
build(os.path.join(FIX, 'bad_region.xlsx'), [bad])

bad = list(GOOD); bad[10] = '河北省/石家庄市'          # K 列 与户口地跨地区
build(os.path.join(FIX, 'bad_src.xlsx'), [bad])

bad = list(GOOD); bad[12] = '无'                       # M 列 社交账号写“无”
build(os.path.join(FIX, 'bad_social.xlsx'), [bad])

bad = list(GOOD); bad[22] = '1380013800'               # W 列 手机 10 位
build(os.path.join(FIX, 'bad_phone.xlsx'), [bad])

bad = list(GOOD); bad[23] = 'zs＠example.com'          # X 列 全角＠
build(os.path.join(FIX, 'bad_email.xlsx'), [bad])

bad = list(GOOD); bad[6] = ''                          # G 列 必填为空
build(os.path.join(FIX, 'bad_required.xlsx'), [bad])

# 学号重复
row2 = list(GOOD); row2[1] = '李四'; row2[5] = '110101200001010029'
row3 = list(GOOD); row3[1] = '王五'; row3[5] = '110101200001010037'; row3[0] = GOOD[0]
build(os.path.join(FIX, 'bad_dup.xlsx'), [GOOD, row2, row3])

# 例外放行：少数民族、外国人
m1 = list(GOOD); m1[1] = '阿依古丽·麦麦提'
m2 = list(GOOD); m2[1] = 'John Smith'
m2[0] = '242710901'; m2[5] = '110101200001010037'   # 第17位为奇数=男，与性别一致
build(os.path.join(FIX, 'name_ok.xlsx'), [m1, m2])

print('夹具已生成于', FIX)
print(sorted(os.listdir(FIX)))
