import ExcelJS from 'exceljs'
import type { Agg, CalcResult, Currency, CurrencyTotal, SummaryRow, VoucherLine } from './types'
import {
  aggKey, findSheet, inferPeriod, mergeObjects, objText,
  parseDetail, parseInvoiceCost, parseInvoiceIncome, round2, round4,
} from './parse'

/** 主计算入口：四表 → 未开票收入/成本 + 凭证模板 */
export function calculate(wb: ExcelJS.Workbook): CalcResult {
  const wsAR = findSheet(wb, '应收', '明细')
  const wsAP = findSheet(wb, '应付', '明细')
  const wsIR = findSheet(wb, '开票', '收入')
  const wsIC = findSheet(wb, '开票', '成本')

  const missing: string[] = []
  if (!wsAR) missing.push('应收明细表')
  if (!wsAP) missing.push('应付明细表')
  if (!wsIR) missing.push('开票收入')
  if (!wsIC) missing.push('开票成本')
  if (missing.length) throw new Error(`缺少源表：${missing.join('、')}`)

  const period = inferPeriod(wsAR!)
  const ar = parseDetail(wsAR!, false)
  const ap = parseDetail(wsAP!, true)
  const ir = parseInvoiceIncome(wsIR!)
  const ic = parseInvoiceCost(wsIC!)

  const objRev = mergeObjects(ar.objByCode, ir.objByCode)
  const objCost = mergeObjects(ap.objByCode, ic.objByCode)

  const revenue = buildSummary(ar.agg, ir.agg, objRev, '收入')
  const cost = buildSummary(ap.agg, ic.agg, objCost, '成本')
  const vouchers = buildVouchers(ar.agg, ir.agg, ap.agg, ic.agg)

  const revenueTotal = {
    original: round2(revenue.reduce((s, r) => s + r.uninvoicedOriginal, 0)),
    rmb: round2(revenue.reduce((s, r) => s + r.uninvoicedRMB, 0)),
  }
  const costTotal = {
    original: round2(cost.reduce((s, r) => s + r.uninvoicedOriginal, 0)),
    rmb: round2(cost.reduce((s, r) => s + r.uninvoicedRMB, 0)),
  }

  // 各币种借贷平衡
  const bal = new Map<string, { debit: number; credit: number }>()
  for (const v of vouchers) {
    const b = bal.get(v.currency) || { debit: 0, credit: 0 }
    b.debit += v.debit ?? 0
    b.credit += v.credit ?? 0
    bal.set(v.currency, b)
  }
  const currencyBalance = [...bal.entries()]
    .map(([currency, b]) => ({
      currency,
      debit: round2(b.debit),
      credit: round2(b.credit),
      ok: Math.abs(b.debit - b.credit) < 0.01,
    }))
    .sort((a, b) => a.currency.localeCompare(b.currency))

  return {
    period,
    sources: [
      { name: '应收明细表', rows: ar.rows, byCurrency: currencyTotals(ar.agg) },
      { name: '开票收入', rows: ir.rows, byCurrency: currencyTotals(ir.agg) },
      { name: '应付明细表', rows: ap.rows, byCurrency: currencyTotals(ap.agg) },
      { name: '开票成本', rows: ic.rows, byCurrency: currencyTotals(ic.agg) },
    ],
    revenue,
    cost,
    vouchers,
    revenueTotal,
    costTotal,
    voucherCount: vouchers.filter((v) => v.seq === 1).length,
    warnLines: vouchers.filter((v) => v.warn).length,
    currencyBalance,
  }
}

/** 把编码+币种聚合结果再按币种汇总，用于四表币种小计 */
function currencyTotals(agg: Map<string, Agg>): CurrencyTotal[] {
  const m = new Map<string, { original: number; rmb: number }>()
  for (const [k, v] of agg) {
    const cur = k.split('||')[1]
    const curVal = m.get(cur) || { original: 0, rmb: 0 }
    curVal.original += v.original
    curVal.rmb += v.rmb
    m.set(cur, curVal)
  }
  return [...m.entries()]
    .map(([currency, v]) => ({ currency, original: round2(v.original), rmb: round2(v.rmb) }))
    .sort((a, b) => a.currency.localeCompare(b.currency))
}

function buildSummary(
  detail: Map<string, Agg>,
  inv: Map<string, Agg>,
  objs: Map<string, Set<string>>,
  word: '收入' | '成本',
): SummaryRow[] {
  const keys = [...new Set([...detail.keys(), ...inv.keys()])].sort()
  const rows: SummaryRow[] = []
  for (const k of keys) {
    const [code, currency] = k.split('||')
    const t = detail.get(k) || { original: 0, rmb: 0 }
    const i = inv.get(k) || { original: 0, rmb: 0 }
    const note = inv.has(k) && !detail.has(k) ? `冲减往期未开票${word}` : ''
    rows.push({
      settlementObject: objText(objs, code),
      kingdeeCode: code,
      currency: currency as Currency,
      totalOriginal: round2(t.original),
      totalRMB: round2(t.rmb),
      invoicedOriginal: round2(i.original),
      invoicedRMB: round2(i.rmb),
      uninvoicedOriginal: round2(t.original - i.original),
      uninvoicedRMB: round2(t.rmb - i.rmb),
      note,
    })
  }
  return rows
}

interface VGroupItem { code: string; original: number; rmb: number }

function groupByCurrency(detail: Map<string, Agg>, inv: Map<string, Agg>): Map<string, VGroupItem[]> {
  const keys = [...new Set([...detail.keys(), ...inv.keys()])].sort()
  const groups = new Map<string, VGroupItem[]>()
  for (const k of keys) {
    const t = detail.get(k) || { original: 0, rmb: 0 }
    const i = inv.get(k) || { original: 0, rmb: 0 }
    const original = t.original - i.original
    const rmb = t.rmb - i.rmb
    if (Math.abs(original) < 1e-7 && Math.abs(rmb) < 1e-7) continue
    const [code, currency] = k.split('||')
    if (!groups.has(currency)) groups.set(currency, [])
    groups.get(currency)!.push({ code, original, rmb })
  }
  for (const list of groups.values()) list.sort((a, b) => a.code.localeCompare(b.code))
  return groups
}

function makeLine(
  seq: number, memo: string, accountCode: string, accountName: string,
  debit: number | null, credit: number | null,
  customer: string | null, supplier: string | null,
  original: number, currency: string,
): VoucherLine {
  const amt = debit !== null && debit !== 0 ? debit : (credit ?? 0)
  let rate: number | null = null
  let warn = false
  if (Math.abs(original) > 1e-7) {
    const r = round4(amt / original)
    if (r < 0) { warn = true } else { rate = r }
  } else {
    warn = true
  }
  return {
    date: null,
    voucherWord: '转',
    voucherNo: null,
    attachment: 0,
    seq,
    memo,
    accountCode,
    accountName,
    debit: debit !== null && debit !== 0 ? round2(debit) : null,
    credit: credit !== null && credit !== 0 ? round2(credit) : null,
    customer,
    supplier,
    employee: null,
    project: null,
    department: null,
    inventory: null,
    customType: null,
    customCode: null,
    customType1: null,
    customCode1: null,
    quantity: null,
    unitPrice: null,
    originalAmount: round2(original),
    currency,
    rate,
    warn,
  }
}

function buildVouchers(
  ar: Map<string, Agg>, ir: Map<string, Agg>,
  ap: Map<string, Agg>, ic: Map<string, Agg>,
): VoucherLine[] {
  const lines: VoucherLine[] = []

  // 收入：N 行 112202 借方 + 1 行 500102 贷方（每币种合计）
  const revGroups = groupByCurrency(ar, ir)
  for (const [currency, grp] of [...revGroups.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
    grp.forEach((item, idx) => {
      lines.push(makeLine(idx + 1, '计提收入', '112202', '应收账款_外部',
        item.rmb, null, item.code, null, item.original, currency))
    })
    const totalRmb = round2(grp.reduce((s, x) => s + x.rmb, 0))
    const totalOrig = round2(grp.reduce((s, x) => s + x.original, 0))
    lines.push(makeLine(grp.length + 1, '计提收入', '500102', '主营业务收入_未开票收入',
      null, totalRmb, null, null, totalOrig, currency))
  }

  // 成本：1 行 540102 借方（合计）+ N 行 220202 贷方
  const costGroups = groupByCurrency(ap, ic)
  for (const [currency, grp] of [...costGroups.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
    const totalRmb = round2(grp.reduce((s, x) => s + x.rmb, 0))
    const totalOrig = round2(grp.reduce((s, x) => s + x.original, 0))
    lines.push(makeLine(1, '计提成本', '540102', '主营业务成本_成本',
      totalRmb, null, null, null, totalOrig, currency))
    grp.forEach((item, idx) => {
      lines.push(makeLine(idx + 2, '计提成本', '220202', '应付账款_外部',
        null, item.rmb, null, item.code, item.original, currency))
    })
  }
  return lines
}
