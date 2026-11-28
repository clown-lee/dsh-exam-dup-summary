import { execFile } from 'node:child_process'
import { existsSync } from 'node:fs'
import { fileURLToPath } from 'node:url'

export const name = 'dsh-exam-dup-summary'
export const inject = ['tools']

const SCRIPT = fileURLToPath(new URL('../scripts/exam_dup.py', import.meta.url))

export const DEFAULTS = {
  pythonPath: 'python',
  timeoutMs: 300000,
}

function resolveConfig(raw) {
  const config = { ...DEFAULTS }
  if (raw && typeof raw === 'object') {
    for (const [k, v] of Object.entries(raw)) {
      if (k in DEFAULTS) config[k] = v
    }
  }
  return config
}

function runPython(config, argv) {
  return new Promise((resolve) => {
    execFile(
      config.pythonPath,
      ['-X', 'utf8', SCRIPT, ...argv],
      { timeout: config.timeoutMs, maxBuffer: 16 * 1024 * 1024, windowsHide: true, encoding: 'utf8' },
      (error, stdout, stderr) => {
        if (error && error.code === 'ENOENT') {
          resolve({
            ok: false,
            error: `找不到 Python（${config.pythonPath}）。请在插件配置里设置 pythonPath 指向已安装 python.exe 的路径。`,
          })
          return
        }
        const text = (stdout || '').trim()
        const line = text.split(/\r?\n/).filter(Boolean).pop() || ''
        try {
          const parsed = JSON.parse(line)
          resolve(parsed)
        } catch {
          resolve({
            ok: false,
            error: (stderr || '').trim().split(/\r?\n/).slice(-6).join('\n') || text || '脚本没有返回 JSON 结果',
          })
        }
      },
    )
  })
}

function renderSummary(v) {
  if (!v.ok) return `失败：${v.error || '未知错误'}`
  const s = v.stats || {}
  const lines = []
  if (v.dryRun) {
    lines.push(`预览（未写文件）：汇总现有 ${s.summaryItems} 条，解析试卷题 ${s.examQuestions} 道。`)
  } else {
    lines.push(`已生成：${v.title || ''}`)
  }
  lines.push(
    `匹配到现有条目 ${s.matchedItems ?? 0} 条（含 ${s.matchedQuestions ?? 0} 道新题），` +
    `新增条目 ${s.newItems ?? 0} 条（${s.newItemQuestions ?? 0} 题）` +
    (s.newItemRange ? `，编号 ${s.newItemRange[0]}–${s.newItemRange[1]}` : '') +
    `，单卷独有 ${s.singles ?? 0} 题未收录。`,
  )
  if (s.addedRecords != null) lines.push(`追加记录 ${s.addedRecords} 条。`)
  if (v.outputPath) lines.push(`输出：${v.outputPath}`)
  if (v.warnings && v.warnings.length) {
    lines.push(`提示（${v.warnings.length}）：`)
    for (const w of v.warnings.slice(0, 8)) lines.push(`- ${w}`)
  }
  return lines.join('\n')
}

export function apply(ctx, rawConfig = {}) {
  const config = resolveConfig(rawConfig)

  ctx.effect(() => ctx.tools.register({
    name: 'exam_dup_summary',
    description:
      '把新试卷（.docx，含“一、单项选择”等分节）里的重复题并入一份已有的《英语试卷重复题目汇总》Word。' +
      '自动按题干相似度匹配现有条目、为匹配条目追加“第N套 第M题：答案（选项）”记录、把多卷共有但汇总里没有的题作为新条目插入，' +
      '并更新标题套数与完形短文“出现套次”。只处理单选重复题；翻译条目主题无法从卷内自动推断，需用 setText 手动补充。',
    parameters: {
      type: 'object',
      properties: {
        summaryPath: {
          type: 'string',
          description: '现有汇总 Word 的绝对路径，需包含“一、单项选择 / 二、完形填空 / 三、翻译题”三节。',
        },
        exams: {
          type: 'array',
          items: { type: 'string' },
          description: '试卷 docx 路径列表。可写“11=完整路径”显式指定套号；只写路径时按文件名末尾数字推断套号，失败则顺延编号。',
        },
        outputPath: {
          type: 'string',
          description: '输出的新汇总 Word 绝对路径；不会覆盖 summaryPath。',
        },
        title: {
          type: 'string',
          description: '可选：覆盖文档标题；缺省按最大套号自动改写为“（十六套）”这类形式。',
        },
        setCloze: {
          type: 'array',
          items: { type: 'string' },
          description: '可选：给已有完形条目补套次，条目关键字=套号，如“A Wonderful School Trip=15”。条目关键字按标题包含匹配。',
        },
        setText: {
          type: 'array',
          items: { type: 'string' },
          description: '可选：给已有翻译条目补套次，条目关键字=套号，如“网购主题=13”。',
        },
        dryRun: {
          type: 'boolean',
          description: '只统计匹配结果、不写文件。用于先确认匹配数量与新条目预览。',
        },
      },
      required: ['summaryPath', 'exams', 'outputPath'],
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          ok: { type: 'boolean' },
          error: { type: 'string' },
          message: { type: 'string' },
          outputPath: { type: 'string' },
          title: { type: 'string' },
          stats: { type: 'object' },
          warnings: { type: 'array', items: { type: 'string' } },
        },
        required: ['ok', 'message'],
      },
      render: (_args, v) => [{ type: 'text', text: v.message || '' }],
    },
    async execute(args) {
      if (typeof args?.summaryPath !== 'string' || !args.summaryPath.trim()) {
        return { ok: false, message: '失败：summaryPath 不能为空' }
      }
      if (!Array.isArray(args.exams) || args.exams.length === 0) {
        return { ok: false, message: '失败：exams 至少需要一个试卷路径' }
      }
      if (typeof args.outputPath !== 'string' || !args.outputPath.trim()) {
        return { ok: false, message: '失败：outputPath 不能为空' }
      }
      if (!existsSync(SCRIPT)) {
        return { ok: false, message: `失败：找不到脚本 ${SCRIPT}` }
      }

      const argv = ['--summary', args.summaryPath, '--out', args.outputPath]
      for (const ex of args.exams) argv.push('--exam', String(ex))
      if (args.title) argv.push('--title', String(args.title))
      if (args.dryRun) argv.push('--dry-run')
      for (const spec of args.setCloze || []) argv.push('--set-cloze', String(spec))
      for (const spec of args.setText || []) argv.push('--set-text', String(spec))

      const result = await runPython(config, argv)
      if (!result.ok) {
        return { ok: false, error: result.error, message: renderSummary(result) }
      }
      const output = {
        ok: true,
        message: renderSummary(result),
        stats: result.stats || {},
        warnings: result.warnings || [],
      }
      if (result.outputPath) output.outputPath = result.outputPath
      if (result.title) output.title = result.title
      return output
    },
  }), 'dsh-exam-dup-summary: tool')
}
