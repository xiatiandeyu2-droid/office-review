/**
 * dsh-office-review —— Word / Excel 校验与修正插件。
 *
 * 注册三个工具：
 *   office_xlsx_check    Excel 逐单元格校验 / 自动修正 / 三方合并 / 按人清单
 *   office_docx_check    Word 校验（占位符、姓名、字体、版式、字数、日期、标点）
 *   office_docx_format   按模板统一 Word 格式（只动格式，不改文字）
 *
 * 引擎是纯 Python 脚本，放在仓库的 docx/ 与 xlsx/ 下；插件只负责调用与转述结果。
 * @module dsh-office-review
 */
import { spawn } from 'node:child_process'
import { existsSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

export const name = 'dsh-office-review'
export const inject = ['tools']

const HERE = dirname(fileURLToPath(import.meta.url))
const ROOT = join(HERE, '..')

/** 候选解释器：配置优先，其次环境变量，最后常见位置。 */
function candidates(config) {
  const list = []
  if (config?.pythonPath) list.push(config.pythonPath)
  if (process.env.OFFICE_REVIEW_PYTHON) list.push(process.env.OFFICE_REVIEW_PYTHON)
  if (process.env.DSH_PYTHON) list.push(process.env.DSH_PYTHON)
  const runtime = 'D:\\DSH\\.dsh\\dsh-runtimes\\dsh-primary-runtime\\dependencies\\python\\python.exe'
  if (existsSync(runtime)) list.push(runtime)
  list.push('python', 'python3', 'py')
  return [...new Set(list)]
}

function runOnce(bin, args, timeoutMs) {
  return new Promise(resolve => {
    const child = spawn(bin, args, {
      windowsHide: true,
      env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUTF8: '1' }
    })
    let out = ''
    let err = ''
    let done = false
    const timer = setTimeout(() => {
      if (done) return
      done = true
      try { child.kill() } catch {}
      resolve({ ok: false, code: -1, out, err: err + '\n[超时]', missing: false })
    }, timeoutMs)
    child.stdout?.on('data', d => { out += d.toString('utf8') })
    child.stderr?.on('data', d => { err += d.toString('utf8') })
    child.on('error', e => {
      if (done) return
      done = true
      clearTimeout(timer)
      resolve({ ok: false, code: -1, out, err: String(e?.message ?? e), missing: e?.code === 'ENOENT' })
    })
    child.on('close', c => {
      if (done) return
      done = true
      clearTimeout(timer)
      resolve({ ok: c === 0, code: c, out, err, missing: false })
    })
  })
}

async function runEngine(script, args, config) {
  let lastMissing = null
  for (const bin of candidates(config)) {
    const res = await runOnce(bin, [join(ROOT, script), ...args], config?.timeoutMs ?? 300000)
    const badShim = /Python was not found|not recognized as an internal|No Python at/i.test(res.err || '')
    if (res.missing || badShim) { lastMissing = bin; continue }
    return { ...res, bin }
  }
  return { ok: false, code: -1, out: '', err: '找不到可用的 Python 解释器（试过：' + (lastMissing ?? '') + '）。可在插件配置里设置 pythonPath。' }
}

const text = s => [{ type: 'text', text: s }]

function summarize(res) {
  const body = (res.out || '').trim()
  const err = (res.err || '').trim()
  const tail = err ? '\n\n[stderr]\n' + err.slice(-1200) : ''
  if (!body && !err) return '（没有输出）'
  return body + tail
}

function splitFiles(input) {
  return String(input || '')
    .split(',')
    .map(s => s.trim())
    .filter(Boolean)
}

export function apply(ctx, config = {}) {
  const warn = m => ctx.logger?.warn?.('[dsh-office-review] ' + m)

  try {
    const disposer = ctx.tools.register({
      name: 'office_xlsx_check',
      description:
        '校验 Excel 填报表格（学生信息表、报名表、成绩表等任意表）：逐单元格查身份证校验位、性别/生日交叉、枚举取值、地区三级与门牌号、手机/邮箱/QQ、跨字段与跨人重复，定位到具体格子。可自动修正写法（全角转半角、日期统一、别名还原、地区补斜杠）但绝不补内容（缺的门牌号/手机号不猜），可输出修正版、按人脱敏清单与通知文本，支持多版本三方合并。中文：检查一张或一批表格哪里填错了、帮我把格式统一一下、把两版合并。',
      parameters: {
        type: 'object',
        properties: {
          file: { type: 'string', description: '表格路径（.xlsx），多个用英文逗号分隔' },
          fix: { type: 'string', description: '自动修正后另存到该路径（可选）' },
          people: { type: 'string', description: '按人汇总清单输出路径（默认已脱敏，可直接外发）' },
          notice: { type: 'string', description: '通知文本输出路径（一人一段，可直接复制到群里）' },
          detailValues: { type: 'boolean', description: '清单中是否包含原始值；仅在文件名带「内部用」时使用' },
          mergeBase: { type: 'string', description: '三方合并：你改好的基准文件' },
          mergeOrig: { type: 'string', description: '三方合并：你发给对方的原始文件' },
          mergeOut: { type: 'string', description: '三方合并：合并结果输出路径' },
          xlsxOut: { type: 'string', description: '重新生成的 Excel 问题表路径（可选）' },
          quiet: { type: 'boolean', description: '只输出一行结论' }
        },
        required: ['file'],
        additionalProperties: false
      },
      async execute(args) {
        const files = splitFiles(args.file)
        if (!files.length) return text('请提供 file 参数（表格路径）。')
        const cli = [...files]
        if (args.fix) cli.push('--fix', args.fix)
        if (args.people) cli.push('--people', args.people)
        if (args.notice) cli.push('--notice', args.notice)
        if (args.detailValues) cli.push('--detail-values')
        if (args.mergeBase) cli.push('--merge-base', args.mergeBase)
        if (args.mergeOrig) cli.push('--merge-orig', args.mergeOrig)
        if (args.mergeOut) cli.push('--merge-out', args.mergeOut)
        if (args.xlsxOut) cli.push('--xlsx', args.xlsxOut)
        if (args.quiet) cli.push('--quiet')
        const res = await runEngine(join('xlsx', 'check_xlsx.py'), cli, config)
        return text('dsh-office-review 表格校验结果（' + files.length + ' 份）：\n\n' + summarize(res))
      }
    })
    ctx.effect?.(() => () => disposer?.())
  } catch (e) {
    warn('office_xlsx_check 注册失败：' + (e instanceof Error ? e.message : String(e)))
  }

  try {
    const disposer = ctx.tools.register({
      name: 'office_docx_check',
      description:
        '校验 Word（.docx/.doc）文档：先判断文书类型与主角身份，再查占位符残留、姓名一致性、底纹/批注/修订、字体与是否内嵌、版式是否统一、字数页数、日期与工作日、标点禁则、序号跳号、空段重复、敏感信息、页眉页脚页码、表格规范。报问题会带「全文第N段（第P页·本页第M段·第L行）」。中文：检查一份或一批 Word 文档，输出可读报告。',
      parameters: {
        type: 'object',
        properties: {
          file: { type: 'string', description: '文档路径（.docx 或 .doc），可多个用英文逗号分隔' },
          stale: { type: 'array', items: { type: 'string' }, description: '必须清零的旧内容，如 ["旧姓名"]' },
          locate: { type: 'boolean', description: '是否调用 Word 取页码/行号，默认 true' },
          estimate: { type: 'boolean', description: '不用 Word，按字宽行距估算页码行号' },
          comments: { type: 'string', description: '把问题写成 Word 批注，另存到该路径（可选）' },
          md: { type: 'string', description: 'Markdown 报告输出路径（可选）' },
          quiet: { type: 'boolean', description: '只输出一行结论' }
        },
        required: ['file'],
        additionalProperties: false
      },
      async execute(args) {
        const files = splitFiles(args.file)
        if (!files.length) return text('请提供 file 参数（文档路径）。')
        const cli = [...files]
        if (args.stale?.length) for (const s of args.stale) cli.push('--stale', s)
        if (args.locate === false) cli.push('--no-locate')
        if (args.estimate) cli.push('--estimate')
        if (args.comments) cli.push('--comments', args.comments)
        if (args.md) cli.push('--md', args.md)
        if (args.quiet) cli.push('--quiet')
        const res = await runEngine(join('docx', 'check_docx.py'), cli, config)
        return text('dsh-office-review 文档校验结果（' + files.length + ' 份）：\n\n' + summarize(res))
      }
    })
    ctx.effect?.(() => () => disposer?.())
  } catch (e) {
    warn('office_docx_check 注册失败：' + (e instanceof Error ? e.message : String(e)))
  }

  try {
    const disposer = ctx.tools.register({
      name: 'office_docx_format',
      description:
        '按模板统一 Word 文档格式：字体、字号、行距、首行缩进、对齐、段前段后、页边距、页码，可选真正内嵌字体（换电脑不变形）；可只改指定项、先预览、原地改（自动备份）。只改格式与标点，不改文字。内置模板：公文常用 / 入党材料 / 学位论文。中文：把文档套成公文格式、论文格式或统一版式。',
      parameters: {
        type: 'object',
        properties: {
          file: { type: 'string', description: '文档路径（.docx）' },
          profile: { type: 'string', description: '模板：公文常用（默认）/ 入党材料 / 学位论文，也可填模板 JSON 的绝对路径' },
          out: { type: 'string', description: '输出路径（默认同目录 _已套版.docx）' },
          only: { type: 'array', items: { type: 'string' }, description: '只改这些：font,size,line,indent,align,bold,space,margins,color' },
          addPageNumber: { type: 'boolean', description: '在页脚加居中页码' },
          fixPunct: { type: 'boolean', description: '中文里的英文标点转全角' },
          dryRun: { type: 'boolean', description: '只显示会怎么改，不写文件' },
          inPlace: { type: 'boolean', description: '原地改（自动 .bak 备份）' },
          embedFonts: { type: 'boolean', description: '把用到的字体真正内嵌进文档' }
        },
        required: ['file'],
        additionalProperties: false
      },
      async execute(args) {
        const file = String(args.file || '').trim()
        if (!file) return text('请提供 file 参数（文档路径）。')
        let profile = String(args.profile || '公文常用')
        if (!existsSync(profile)) profile = join(ROOT, 'docx', 'profiles', profile + '.json')
        const cli = [file, '--profile', profile]
        if (args.out) cli.push('--out', args.out)
        if (args.only?.length) cli.push('--only', args.only.join(','))
        if (args.addPageNumber) cli.push('--add-page-number')
        if (args.fixPunct) cli.push('--fix-punct')
        if (args.dryRun) cli.push('--dry-run')
        if (args.inPlace) cli.push('--inplace')
        if (args.embedFonts) cli.push('--embed-fonts')
        const res = await runEngine(join('docx', 'format_docx.py'), cli, config)
        return text('dsh-office-review 套版结果：\n\n' + summarize(res))
      }
    })
    ctx.effect?.(() => () => disposer?.())
  } catch (e) {
    warn('office_docx_format 注册失败：' + (e instanceof Error ? e.message : String(e)))
  }
}
