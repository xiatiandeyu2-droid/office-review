---
name: office-review
description: Word 与 Excel 文档双格式校验与修正工具集：①Word——判文书类型/主角身份，查格式统一性、公文字体与内嵌、占位符、姓名一致性、黄底批注、字数页数、日期工作日、标点，并按模板改字体字号行距缩进对齐（只动格式不动文字）；②Excel——逐单元格校验，含身份证校验位、日期与性别交叉、枚举字典、地区三级与门牌号、手机邮箱QQ、跨字段与跨人重复，可自动修正写法（不补内容）、三方合并多版本、出脱敏清单与通知文本。触发场景：用户说“检查/核验这份文档”“把格式统一一下”“套成公文格式”“检查这张表”“校验学生信息表”“哪里填错了”“把两版合并一下”。
---

# office-review

一套工具，两个模块：Word（docx/）与 Excel（xlsx/）。

> 本仓库**同时是一个 DSH 插件**（`package.json` 声明了 `dsh.bundle`）。
> 装成插件用：`dsh plugin --profile <name> add dsh-office-review`；
> 当技能用：把目录放进 `~/.agents/skills/`。两种方式共用同一套 Python 引擎。

> 包内**不含任何真实个人数据**，测试夹具全部由脚本生成的虚构数据。
> 处理真实文件前请阅读 `PRIVACY.md`；提交前跑 `python scripts/scan_privacy.py`。

## 快速开始

```bash
cd <技能目录>

# Word 校验 / 改格式
python office_review.py docx-check 文稿.docx
python office_review.py docx-format 文稿.docx -p 公文常用 -o 输出.docx

# Excel 校验 / 修正 / 出清单
python office_review.py xlsx-check 表.xlsx --fix 修正版.xlsx --people 清单.xlsx --quiet
```

也可以直接调子脚本：`python docx/check_docx.py`、`python xlsx/check_xlsx.py`。

## 何时用哪个

| 用户说 | 用 |
|---|---|
| 「检查这份文档 / 核验 / 格式乱不乱」 | `docx/check_docx.py` |
| 「套成公文格式 / 统一字体字号」 | `docx/format_docx.py` |
| 「检查这张表 / 哪里填错了」 | `xlsx/check_xlsx.py` |
| 「把这版和上一版合并」 | `xlsx/check_xlsx.py --merge-base … --merge-orig …` |
| 「改完发现好的又被冲掉了」 | 同上，三方合并 |

## 铁律（两个模块都适用）

1. **只改写法，绝不补内容**——缺的门牌号、手机号、邮箱一律不猜；
2. **对外材料默认脱敏**——清单只写「谁 + 字段 + 问题 + 怎么改」，不回显身份证/电话/住址；
3. **改完必须复查**，并抽查 3–5 条确认没改错，不能只看总数；
4. 覆盖别人改过的文件前，先比对 mtime/MD5，不一致就另存新名保留原件。

## 目录

```
docx/     check_docx.py  format_docx.py  gui_server.py  profiles/  rules.json  web/
xlsx/     check_xlsx.py  addr.py  fixer.py  cross_checks.py  generic.py  profiles/  rules.json
scripts/  scan_privacy.py
tests     两模块各自的单测与夹具（Word 7 条 + Excel 32 条）
office_review.py   统一入口
run_tests.py       一键跑全部测试
```

## 自检

```bash
python run_tests.py            # 39 条，必须全绿
python scripts/scan_privacy.py # 隐私扫描，必须 0 命中
```