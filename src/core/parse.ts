import ExcelJS from 'exceljs'
import type { Agg } from './types'

/** 解包 ExcelJS 单元格值：公式单元格形如 {formula, result} */
function unwrap(v: unknown): unknown {
  if (v && typeof v === 'object') {
    const o = v as Record<string, unknown>
    if ('result' in o) return o.result
    if ('text' in o) return o.text
    if ('richText' in o && Array.isArray(o.richText)) {
      return (o.richText as { text: string }[]).map((x) => x.text).join('')
    }
    if (Array.isArray(v)) return (v as unknown[]).map((x) => unwrap(x)).join('')
  }
  return v
}

export function num(v: unknown): number {
  const u = unwrap(v)
  if (u === null || u === undefined || u === '') return 0
  if (typeof u === 'number') return Number.isFinite(u) ? u : 0
  const s = String(u).replace(/,/g, '').trim()
  const n = Number(s)
  return Number.isFinite(n) ? n : 0
}

export function txt(v: unknown): string {
  const u = unwrap(v)
  return u === null || u === undefined ? '' : String(u).trim()
}

export function aggKey(code: string, currency: string): string {
  return `${code}||${currency}`
}

function cellText(ws: ExcelJS.Worksheet, r: number, c: number): string {
  return txt(ws.getCell(r, c).value)
}

function cellNum(ws: ExcelJS.Worksheet, r: number, c: number): number {
  return num(ws.getCell(r, c).value)
}

/** 在指定行按候选表头名定位列号（1-based），返回 0 表示未找到 */
function colByHeader(ws: ExcelJS.Worksheet, row: number, candidates: string[]): number {
  const max = ws.columnCount
  for (let c = 1; c <= max; c++) {
    const v = cellText(ws, row, c)
    for (const cand of candidates) if (v === cand) return c
  }
  return 0
}

/** 前 maxScan 行内查找值等于 headerText 的单元格所在行 */
function findHeaderRow(ws: ExcelJS.Worksheet, headerText: string, maxScan = 12): number {
  const max = Math.min(ws.rowCount, maxScan)
  for (let r = 1; r <= max; r++) {
    for (let c = 1; c <= ws.columnCount; c++) {
      if (cellText(ws, r, c) === headerText) return r
    }
  }
  return 0
}

export interface ParsedDetail {
  agg: Map<string, Agg>
  objByCode: Map<string, Set<string>>
  rows: number
}

/** 应收/应付明细表 */
export function parseDetail(ws: ExcelJS.Worksheet, isPay: boolean): ParsedDetail {
  const hr = findHeaderRow(ws, '金蝶编码') || 1
  const cCode = colByHeader(ws, hr, ['金蝶编码']) || 10
  const cCur = colByHeader(ws, hr, ['币种']) || 7
  const cAmt = colByHeader(ws, hr, [isPay ? '应付金额' : '应收金额']) || 8
  const cRmb =
    colByHeader(ws, hr, isPay ? ['应付(折合RMB)', '应付（折合RMB）'] : ['应收(折合RMB)', '应收（折合RMB）']) || 9
  const cObj = colByHeader(ws, hr, ['结算对象']) || 2

  const agg = new Map<string, Agg>()
  const objByCode = new Map<string, Set<string>>()
  let rows = 0
  for (let r = hr + 1; r <= ws.rowCount; r++) {
    const code = cellText(ws, r, cCode)
    const cur = cellText(ws, r, cCur)
    if (!code || !cur) continue
    const k = aggKey(code, cur)
    const a = agg.get(k) || { original: 0, rmb: 0 }
    a.original += cellNum(ws, r, cAmt)
    a.rmb += cellNum(ws, r, cRmb)
    agg.set(k, a)
    rows++
    const obj = cellText(ws, r, cObj)
    if (obj && obj !== '-') {
      if (!objByCode.has(code)) objByCode.set(code, new Set())
      objByCode.get(code)!.add(obj)
    }
  }
  return { agg, objByCode, rows }
}

/** 开票收入 */
export function parseInvoiceIncome(ws: ExcelJS.Worksheet): ParsedDetail {
  const hr = findHeaderRow(ws, '金蝶编码') || 1
  const cCode = colByHeader(ws, hr, ['金蝶编码']) || 25
  const cCur = colByHeader(ws, hr, ['币种']) || 21
  const cOrig = colByHeader(ws, hr, ['原币']) || 23
  const cRmb = colByHeader(ws, hr, ['折合合计(CNY)', '折合合计（CNY）', '折合RMB']) || 24
  const cAmt = colByHeader(ws, hr, ['金额']) || 10
  const cRate = colByHeader(ws, hr, ['汇率']) || 22
  const cObj = colByHeader(ws, hr, ['结算对象']) || 20

  const agg = new Map<string, Agg>()
  const objByCode = new Map<string, Set<string>>()
  let rows = 0
  for (let r = hr + 1; r <= ws.rowCount; r++) {
    const code = cellText(ws, r, cCode)
    const cur = cellText(ws, r, cCur)
    if (!code || !cur) continue
    const w = ws.getCell(r, cOrig).value
    const x = ws.getCell(r, cRmb).value
    const orig = w !== null && w !== undefined && w !== '' ? num(w) : cellNum(ws, r, cAmt)
    const rmb = x !== null && x !== undefined && x !== '' ? num(x) : orig * cellNum(ws, r, cRate)
    const k = aggKey(code, cur)
    const a = agg.get(k) || { original: 0, rmb: 0 }
    a.original += orig
    a.rmb += rmb
    agg.set(k, a)
    rows++
    const obj = cellText(ws, r, cObj)
    if (obj && obj !== '-') {
      if (!objByCode.has(code)) objByCode.set(code, new Set())
      objByCode.get(code)!.add(obj)
    }
  }
  return { agg, objByCode, rows }
}

/** 开票成本（多级表头，跳过期初余额） */
export function parseInvoiceCost(ws: ExcelJS.Worksheet): ParsedDetail {
  const hr = findHeaderRow(ws, '金蝶编码')
  if (!hr) throw new Error('开票成本表未找到「金蝶编码」表头')

  // 借方金额下的 原币/本位币 列在表头行上一行
  let borrowOrig = 6
  let borrowRmb = 7
  for (let c = 1; c <= ws.columnCount; c++) {
    const v = cellText(ws, hr - 1, c)
    if (v === '原币' && borrowOrig === 6) borrowOrig = c
    if (v === '本位币' && borrowRmb === 7) borrowRmb = c
  }
  const cCode = colByHeader(ws, hr, ['金蝶编码']) || 17
  const cCur = colByHeader(ws, hr, ['币种']) || 13
  const cObj = colByHeader(ws, hr, ['结算对象']) || 12
  const cOrig = colByHeader(ws, hr, ['原币']) || 15
  const cRmb = colByHeader(ws, hr, ['折合合计(CNY)', '折合合计（CNY）', '折合RMB']) || 16

  const agg = new Map<string, Agg>()
  const objByCode = new Map<string, Set<string>>()
  let rows = 0
  for (let r = hr + 1; r <= ws.rowCount; r++) {
    const code = cellText(ws, r, cCode)
    const cur = cellText(ws, r, cCur)
    if (!code || !cur) continue
    const summary = cellText(ws, r, 4)
    if (summary.includes('期初余额')) continue
    const o = ws.getCell(r, cOrig).value
    const p = ws.getCell(r, cRmb).value
    const orig = o !== null && o !== undefined && o !== '' ? num(o) : cellNum(ws, r, borrowOrig)
    const rmb = p !== null && p !== undefined && p !== '' ? num(p) : cellNum(ws, r, borrowRmb)
    const k = aggKey(code, cur)
    const a = agg.get(k) || { original: 0, rmb: 0 }
    a.original += orig
    a.rmb += rmb
    agg.set(k, a)
    rows++
    const obj = cellText(ws, r, cObj)
    if (obj && obj !== '-') {
      if (!objByCode.has(code)) objByCode.set(code, new Set())
      objByCode.get(code)!.add(obj)
    }
  }
  return { agg, objByCode, rows }
}

/** 模糊定位 sheet：名称同时包含所有关键字 */
export function findSheet(wb: ExcelJS.Workbook, ...keywords: string[]): ExcelJS.Worksheet | undefined {
  return wb.worksheets.find((ws) => {
    const name = ws.name.replace(/\s+/g, '')
    return keywords.every((k) => name.includes(k))
  })
}

/** 从应收明细表首行日期推断期间标签 */
export function inferPeriod(ws: ExcelJS.Worksheet): string {
  for (let r = 2; r <= Math.min(ws.rowCount, 20); r++) {
    const v = ws.getCell(r, 1).value
    const s = v instanceof Date
      ? `${v.getFullYear()}-${v.getMonth() + 1}`
      : String(v ?? '')
    const m = s.match(/(20\d{2})[-/年](\d{1,2})/)
    if (m) return `${m[1]}年${Number(m[2])}月`
  }
  return '本期'
}

export function mergeObjects(...sets: Map<string, Set<string>>[]): Map<string, Set<string>> {
  const out = new Map<string, Set<string>>()
  for (const s of sets) {
    for (const [code, objs] of s) {
      if (!out.has(code)) out.set(code, new Set())
      for (const o of objs) out.get(code)!.add(o)
    }
  }
  return out
}

export function objText(map: Map<string, Set<string>>, code: string): string {
  const s = map.get(code)
  if (!s) return ''
  return [...s].sort((a, b) => a.localeCompare(b, 'zh-CN')).join('；')
}

export function round2(n: number): number {
  return Math.round((n + Number.EPSILON) * 100) / 100
}

export function round4(n: number): number {
  return Math.round((n + Number.EPSILON) * 10000) / 10000
}
