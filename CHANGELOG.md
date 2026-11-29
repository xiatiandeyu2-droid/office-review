# 更新记录

## 未发布

- 许可证由 MIT 变更为 **GNU General Public License v2.0**。


## 0.2.0

Word（docx-review）与 Excel（xlsx-review）合并为统一工具集。

- `docx/`：Word 校验（占位符/姓名/字体/版式/字数/日期/标点）与套模板改格式，含公文/学位论文/入党材料三套画像
- `xlsx/`：Excel 逐单元格校验、只改写法不补内容的自动修正、三方合并、脱敏清单
- 统一测试入口 `run_tests.py`（Word 7 条 + Excel 32 条）
- 统一隐私扫描 `scripts/scan_privacy.py`
- 修复 `format_docx.py --help` 因求助文本含 `%` 导致崩溃

## 0.1.0

xlsx-review 首个版本（详见历史）。
