# Examples / 示例

Two fictional files you can run the tools against. **No real data.**
两份虚构样例，可直接拿来试跑，**不含任何真实数据**。

| File | Contains |
|---|---|
| `sample_spreadsheet.xlsx⟧BT⟧ | 10 columns, 3 rows, with deliberate problems: `男生⟧BT⟧, `2000.01.01⟧BT⟧, `汉⟧BT⟧, 10-digit phone, full-width `＠⟧BT⟧, `无⟧BT⟧ in the QQ column, address without house number |
| `sample_document.docx⟧BT⟧ | A short notice with `×××⟧BT⟧ and `XXX⟧BT⟧ placeholders and inconsistent paragraph formatting |

## Try it / 试跑

`⟧BT⟧`bash
cd ..                                   # 回到仓库根目录

# 1. 看表格有什么问题
python xlsx/check_xlsx.py examples/sample_spreadsheet.xlsx

# 2. 自动改写法 + 出清单
python xlsx/check_xlsx.py examples/sample_spreadsheet.xlsx \
       --fix /tmp/fixed.xlsx --people /tmp/report.xlsx

# 3. 看文档有什么问题
python docx/check_docx.py examples/sample_document.docx
`⟧BT⟧`

## What you should see / 预期结果

The spreadsheet reports **5 errors + 1 warning**:
date format (×2), full-width ＠ in email, address without house number,
address missing province, and `无⟧BT⟧ in the QQ column.
The `--fix⟧BT⟧ run corrects the formatting ones (`2000/2/2⟧BT⟧→`2000-02-02⟧BT⟧, `＠⟧BT⟧→`@⟧BT⟧)
while leaving the missing house number and the `无⟧BT⟧ untouched.

表格实际报出 **5 处错误 + 1 处提示**：日期格式（2 处）、邮箱全角＠、地址缺门牌号、地址缺省份、QQ 栏写「无」。
⟦BT⟧--fix⟧BT⟧ 会修好日期和全角＠，但**不会**补门牌号、也**不会**把「无」改成 QQ 号——这正是工具的边界。
（注：示例表没有「字典表」，所以性别「男生」、民族「回」这类枚举错误不会报；真实使用时表里带字典表才会启用。）

The document should report placeholders (`×××⟧BT⟧, `XXX⟧BT⟧) and possibly layout inconsistency.

## Note / 说明

These files are generated on purpose with errors. Do not "fix" them in the repo —
they are documentation, and the test suite does not depend on them.
这两个文件是故意做出问题的示例，请不要在仓库里"修好"它们，测试套件也不依赖它们。