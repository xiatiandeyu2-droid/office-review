# office-review

**Messy Word and Excel submissions? Check every cell, fix what is safely fixable, list what is not.**

> 中文文档：[README.md](README.md)

---

## Three ways to use it — pick one

| Way | For | Install | Then |
|---|---|---|---|
| **① As a skill** | Claude Code, Cursor, DSH, any agent | drop the folder into `~/.agents/skills/office-review` | just ask "check this sheet", the agent reads SKILL.md |
| **② As a DSH plugin** | DSH users | `dsh plugin --profile <name> add dsh-office-review` | three tools appear in chat; restart DSH to load |
| **③ From the CLI** | scripts and terminals | `pip install -r requirements.txt` | `python office_review.py --help` |

All three share the same Python engine. Installing one does not prevent the others.

## What belongs to which way

| Path | Belongs to | Purpose |
|---|---|---|
| `SKILL.md` | ① skill | instructions the agent reads |
| `docx/` `xlsx/` | all three | **the engine** (Python) |
| `office_review.py` | ③ CLI | command dispatcher |
| `package.json` | ② plugin | declares `dsh.bundle` |
| `cordis.patch.yml` | ② plugin | registers the plugin row |
| `lib/index.js` | ② plugin | registers three tools calling the engine |
| `examples/` | try it | two fictional sample files |

> **The engine path is fixed**: `docx/` and `xlsx/` must not move into `lib/`,
> or every relative path in the skill, the CLI and the docs breaks.

---

## Install

```bash
git clone https://github.com/xiatiandeyu2-droid/office-review.git
cd office-review
pip install -r requirements.txt    # openpyxl + lxml
```

Python 3.10+. No network access is needed at runtime.

## Quick start

```bash
python office_review.py --help

# check a Word file
python office_review.py docx-check document.docx

# reformat a Word file against a profile (text is never changed)
python office_review.py docx-format document.docx -p 公文常用 -o out.docx

# check a spreadsheet, write a corrected copy and a per-person report
python office_review.py xlsx-check sheet.xlsx --fix fixed.xlsx --people report.xlsx --quiet
```

You can also call the scripts directly: `python docx/check_docx.py`, `python xlsx/check_xlsx.py`.

## Try it with the bundled examples

`examples/` contains two fictional files so you can run the tools immediately:

```bash
python xlsx/check_xlsx.py examples/sample_spreadsheet.xlsx
python docx/check_docx.py examples/sample_document.docx
```

## Install as a DSH plugin

This repository doubles as a DeepSeek Harness plugin (`package.json` declares `dsh.bundle`).
Once installed you can just ask the assistant to check a sheet or a document.

```bash
dsh plugin --profile <your-profile> add dsh-office-review
```

Three tools are registered: `office_xlsx_check`, `office_docx_check`, `office_docx_format`.
## What it checks — Excel

| Area | Checks |
|---|---|
| Identity | 18-digit ID with checksum, last digit uppercase X, consistency with gender and birth date |
| Contact | 11-digit mobile, strict email (including TLD), numeric QQ, email vs QQ mismatch |
| Enumerations | Any column backed by a dictionary sheet (ethnicity, political status, campus, major, class, …) |
| Addresses | Province/city/district levels, missing province or city, house number, slash separators, Chinese numerals |
| Structure | Duplicate headers, blank rows, merged cells, duplicate keys, numbers stored as text, mixed date/percent/time formats, formula errors |
| Cross-field | Family phone == personal phone, study length vs degree level, identical addresses, duplicate IDs across people |

## What it fixes — and what it refuses to fix

The rule is simple: **fix the writing, never invent content.**

| Fixed | Not fixed |
|---|---|
| Full-width → half-width digits, stray spaces | A 10-digit phone number → **the missing digit is not guessed** |
| `2006.09.10` / `2006年9月10日` → `2006-09-10` | `2006-09` (no day) → **left alone** |
| `Henan Xinxiang` → `河南省/新乡市` | Province only → **city is not invented** |
| `汉` → `汉族`, `团员` → `共青团员` | A name containing letters → **not touched** |
| `¥8,000` → `8000`, `300个` → `300` | Missing house number → **not fabricated** |

After fixing it re-checks the result, and repeats once more if anything is still fixable.

## Three-way merge

Typical situation: you send a cleaned file to people, they edit an **older** copy and send it back,
and your fixes get overwritten. This tool compares three versions:

```
their start (previous original)   your baseline (cleaned)   their new draft
```

A cell is taken from their draft only if it differs from their start; otherwise your value is kept.

```bash
python xlsx/check_xlsx.py new.xlsx \
  --merge-base my_cleaned.xlsx \
  --merge-orig what_i_sent_them.xlsx \
  --merge-out merged.xlsx
```

## Reports are private by default

| Output | Contains raw values? |
|---|---|
| Per-person list, issue details, notification text | **No** — name, field, problem, what to do |
| `--detail-values` | Yes — file name must say "internal", for your own eyes only |

This matters when the list is forwarded to a group chat.

## The dictionary sheet is optional

Nothing requires a `字典表` sheet. If your workbook happens to have one, enumeration checks are enabled;
if not, the tool prints a note and skips those checks. Everything else still runs.

## Tests

```bash
python run_tests.py        # Word 7 + Excel 32 = 39, all should pass
```

## Privacy

This repository contains **no real personal data**. Every fixture is generated by
`tests/make_*_fixtures.py` from fictional values (IDs from the `110101` test range, `13800138000` phones,
`example.com` emails). Before committing, run:

```bash
python scripts/scan_privacy.py    # must report 0 hits
```

See [PRIVACY.md](PRIVACY.md) for the full policy.

## Fonts

Word font embedding needs font files, and system fonts cannot be redistributed (licensing).
`docx/fonts_cache/` is excluded via `.gitignore`; drop your own licensed fonts there when you need embedding.

## License

GNU General Public License v2.0 — see [LICENSE](LICENSE).

If you distribute a modified version, it must be released under the same license.