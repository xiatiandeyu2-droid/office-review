# office-review

**收上来的 Word / Excel 一团乱？逐格查出哪里填错、哪里缺项，能安全改的直接改好。**

> English: [README.en.md](README.en.md) · [PRIVACY.en.md](PRIVACY.en.md)

---

## 三种用法，挑一个就行

| 用法 | 适合谁 | 怎么装 | 之后怎么使 |
|---|---|---|---|
| **① 当技能用** | Claude Code、Cursor、DSH 等任意 AI | 把整个目录放进 `~/.agents/skills/office-review` | 直接说「帮我查这张表」，AI 自己读 SKILL.md 干活 |
| **② 当 DSH 插件用** | 只用 DSH 的人 | `dsh plugin --profile <你的profile> add dsh-office-review` | 对话里多出 3 个工具，装了重启生效 |
| **③ 当命令行用** | 想自己跑、写脚本的人 | `pip install -r requirements.txt` | `python office_review.py --help` |

三种方式共用同一套 Python 引擎，**选一种即可**，也可以同时装。

## 仓库里什么属于哪种用法

| 文件 / 目录 | 属于 | 作用 |
|---|---|---|
| `SKILL.md` | ① 技能 | 技能说明书，AI 靠它知道怎么用 |
| `docx/` `xlsx/` | 全部三种 | **引擎本体**（Python），三种用法都调它 |
| `office_review.py` | ③ 命令行 | 统一入口，把子命令转给上面两个引擎 |
| `package.json` | ② 插件 | 声明 `dsh.bundle`，DSH 靠它识别为可安装插件 |
| `cordis.patch.yml` | ② 插件 | 把插件注册进 DSH 的配置树 |
| `lib/index.js` | ② 插件 | 注册 3 个工具，内部调用 `docx/` `xlsx/` 的脚本 |
| `examples/` | 试跑 | 两份虚构样例，clone 下来就能验证 |
| `tests/` `run_tests.py` | 开发 | 39 条单测 |
| `scripts/scan_privacy.py` | 开发 | 提交前隐私扫描 |

> **引擎位置是固定的**：`docx/` 与 `xlsx/` 不能挪进 `lib/`，
> 否则技能、命令行、README 里的所有相对路径都会断。

## 能力速览

| 模块 | 管什么 | 入口 |
|---|---|---|
| `docx/` | Word：格式是否统一、公文字体对不对、有没有占位符/遗留标记、字数页数、日期标点 | `check_docx.py` / `format_docx.py` |
| `xlsx/` | Excel：逐单元格校验、自动修正、按人清单、三方合并 | `check_xlsx.py` |

两者共用：脱敏输出约定、隐私扫描脚本、统一测试入口。

## 测试状态

| 套件 | 条数 | 状态 |
|---|---|---|
| Word（docx） | 7 | ✅ 通过 |
| Excel（xlsx） | 32 | ✅ 通过 |
| 合计 | **39** | ✅ |

CI 见 `.github/workflows/ci.yml`：Ubuntu / Windows / macOS × Python 3.10–3.13 全矩阵，跑单测 + 隐私扫描。

## 实测压力（2026-11-29）

| 轮次 | 内容 | 文档 | 表格 | 结果 |
|---|---|---|---|---|
| 1 | 冒烟：常见公文 + 常见表 | 3 份 / 9.9s | 3 张 / 1.0s | ✅ |
| 2 | 边界：空文档、损坏包、超长段、特殊字符、无字典表 | 5 份 / 13.0s | 4 张 / 0.9s | ✅ |
| 3 | 真实业务：入党材料、演讲稿、学生信息、寝室、综测台账 | 5 份 / 17.3s | 5 张 / 1.9s | ✅ |
| 4 | 批量：随机抽样 | 20 份 / 78.8s | 20 张 / 7.1s | ✅ |
| 5 | 压力：含 1.3 MB / 3.9 MB 大文件 | 60 份 / 227.2s | 60 张 / 12.8s | ✅ |

平均速度：Word 约 **3.8 秒/份**（含字体与版式分析），Excel 约 **0.2 秒/张**。

---

## 一、目录结构

```
office-review/
│
├─ ① 技能 + ③ 命令行 ────────────────────────
│  SKILL.md                 技能说明书（AI 读这个）
│  office_review.py         命令行统一入口
│  docx/                    Word 引擎
│  xlsx/                    Excel 引擎
│
├─ ② DSH 插件 ──────────────────────────────
│  package.json             声明 dsh.bundle
│  cordis.patch.yml         注册进 DSH 配置树
│  lib/index.js             注册 3 个工具
│
├─ 试跑 / 开发 ──────────────────────────────
│  examples/                两份虚构样例
│  run_tests.py             一键跑 39 条测试
│  scripts/scan_privacy.py  提交前隐私扫描
│  .github/workflows/ci.yml 三平台 CI
│
└─ 文档 ────────────────────────────────────
   README.md / README.en.md
   PRIVACY.md / PRIVACY.en.md
   CONTRIBUTING.md / CHANGELOG.md / LICENSE
```

### 引擎内部（三种用法共用）

```
docx/
├── check_docx.py      校验：占位符/姓名/遗留标记/字体/版式/字数/日期/标点
├── format_docx.py     套模板改格式（不改文字）
├── gui_server.py      本地网页界面
├── profiles/          公文常用 / 学位论文 / 入党材料
├── rules.json         规则与严重级别
├── web/index.html     前端页面
└── tests/             单测 7 条 + 夹具

xlsx/
├── check_xlsx.py      主程序：校验/修正/合并/对比/出清单
├── addr.py            地址规则
├── fixer.py           自动修正
├── cross_checks.py    跨字段/跨人校验
├── generic.py         通用模式（任意表格）
├── profiles/学生信息.json
├── rules.json
└── tests/             单测 32 条 + 夹具
```
## 二、安装

```bash
pip install openpyxl lxml
```

Word 的字体嵌入需要字体文件，见下文「字体」一节。

## 二.5、上手示例

`examples/` 里有两份虚构样例，clone 下来就能跑：

```bash
python xlsx/check_xlsx.py examples/sample_spreadsheet.xlsx
python docx/check_docx.py examples/sample_document.docx
```

## 二.6、作为 DSH 插件安装

本仓库同时是一个 **DeepSeek Harness 插件**（`package.json` 声明了 `dsh.bundle`），
装上之后可以直接在对话里让我查表、查文档，不用敲命令行。

```bash
dsh plugin --profile <你的 profile> add dsh-office-review
```

装完会多出三个工具：

| 工具 | 作用 |
|---|---|
| `office_xlsx_check` | Excel 逐单元格校验 / 自动修正 / 三方合并 / 按人清单 |
| `office_docx_check` | Word 校验（占位符、姓名、字体、版式、字数、日期、标点） |
| `office_docx_format` | 按模板统一 Word 格式（只动格式，不改文字） |

插件会自动找到 Python 解释器；找不到时可在配置里指定：

```yaml
- id: dsh-office-review
  config:
    pythonPath: C:\path\to\python.exe
```
## 三、Word 模块

### 校验

```bash
python docx/check_docx.py 文稿.docx
python docx/check_docx.py 文稿.docx --md 报告.md --json 结果.json
```

查这些：

| 类别 | 具体项 |
|---|---|
| 文书判断 | 是公文 / 学位论文 / 入党材料 / 普通文稿 |
| 格式 | 字体、字号、行距、首行缩进、对齐、段距、页边距是否统一 |
| 公文规范 | 标题/主送/正文/落款字体字号是否合规，字体是否内嵌 |
| 内容 | 占位符（××、XXX、待补充）、姓名一致性、黄底批注修订、遗留标记 |
| 计量 | 字数、页数、日期与工作日、标点全角半角 |

### 修改格式

```bash
python docx/format_docx.py 文稿.docx -p 公文常用 -o 输出.docx
python docx/format_docx.py 文稿.docx -p 学位论文 --inplace --embed-fonts
```

**只动格式，不动文字。** 内置三套画像：

| 画像 | 用于 |
|---|---|
| 公文常用 | 通知、请示、报告、会议纪要 |
| 学位论文 | 毕业论文（章节标题分级、图表题注、参考文献） |
| 入党材料 | 入党申请书、思想汇报、志愿书 |

### 本地网页界面

```bash
python docx/gui_server.py     # 浏览器打开后拖文件进去即可
```

## 四、Excel 模块

```bash
# 只看问题
python xlsx/check_xlsx.py 表.xlsx

# 改写法 + 出可直接发人的清单
python xlsx/check_xlsx.py 表.xlsx --fix 修正版.xlsx --people 按人清单.xlsx --quiet

# 三方合并（学生从旧版改回来时用）
python xlsx/check_xlsx.py 新稿.xlsx --merge-base 我改好的.xlsx \
       --merge-orig 我发他的那一版.xlsx --merge-out 合并稿.xlsx
```

能力详见 `xlsx/README.md`。要点：

- 身份证校验位、性别/生日交叉、手机邮箱 QQ、地区三级、地址门牌号
- 只改写法不补内容（缺的门牌号/手机号绝不猜）
- 默认脱敏输出

## 五、测试

```bash
python run_tests.py
```

预期：Word 7/7、Excel 32/32。

## 六、提交前隐私检查

```bash
python scripts/scan_privacy.py
```

命中身份证 / 手机 / 真实邮箱 / 住址 / QQ 号就返回退出码 1，禁止提交。详见 `PRIVACY.md`。

## 七、字体（重要）

Word 模块的字体嵌入需要字体文件，但**系统字体不能随仓库分发**（版权）。

`docx/fonts_cache/` 已写入 `.gitignore`，不随仓库发布。
需要嵌字体时，把你本机合法授权的字体放进该目录即可，程序按文件名自动匹配。

## 八、许可

**GNU General Public License v2.0**，见 `LICENSE`。

- 可以自由使用、修改、再分发；
- 分发修改后的版本时，**必须以 GPL-2.0 同样许可开放源码**；
- 不提供任何担保。