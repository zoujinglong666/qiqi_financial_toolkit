import ExcelJS from 'exceljs'
import type { CalcResult, SummaryRow, VoucherLine } from './types'

const NAVY = 'FF1F3B57'
const NAVY_FONT = { color: { argb: 'FFFFFFFF' }, bold: true, size: 11 }
const TOTAL_FILL = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FFE8EFF7' } }
const HEAD_FILL = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: NAVY } }
const YELLOW_FILL = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FFFFFF00' } }
const NUMFMT = '#,##0.00;[Red]-#,##0.00;"-"'
const RATEFMT = '0.0000'
const THIN = { style: 'thin' as const, color: { argb: 'FFD0D5DD' } }
const BORDER = { left: THIN, right: THIN, top: THIN, bottom: THIN }

export async function buildResultWorkbook(result: CalcResult): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook()

  writeSummarySheet(wb.addWorksheet('未开票收入'), result.revenue, '收入', result.period)
  writeSummarySheet(wb.addWorksheet('未开票成本'), result.cost, '成本', result.period)
  writeVoucherSheet(wb.addWorksheet('凭证导入模板'), result.vouchers)

  const buf = await wb.xlsx.writeBuffer()
  return buf as ArrayBuffer
}

function writeSummarySheet(ws: ExcelJS.Worksheet, rows: SummaryRow[], word: '收入' | '成本', period: string) {
  ws.views = [{ showGridLines: false }]

  ws.mergeCells('A1:J1')
  const title = ws.getCell('A1')
  title.value = `本月应计提未开票${word}汇总（${period}）`
  title.font = { bold: true, size: 14, color: { argb: NAVY } }
  title.alignment = { vertical: 'middle' }
  ws.getRow(1).height = 26

  ws.mergeCells('A2:J2')
  const note = ws.getCell('A2')
  note.value = '口径：未开票 = 总金额 − 开票金额（开票含往期，含在总金额中）；按「金蝶编码 + 币种」聚合；负数表示开票大于当月计提。'
  note.font = { size: 9, italic: true, color: { argb: 'FF667085' } }
  note.alignment = { vertical: 'middle', wrapText: true }
  ws.getRow(2).height = 30

  const headers = [
    '结算对象', '金蝶编码', '币种', `总${word}(原币)`, `总${word}(折合RMB)`,
    '开票原币', '开票折合RMB', `未开票${word}(原币)`, `未开票${word}(折合RMB)`, '说明',
  ]
  const hr = ws.getRow(3)
  headers.forEach((h, i) => {
    const c = hr.getCell(i + 1)
    c.value = h
    c.fill = HEAD_FILL
    c.font = NAVY_FONT
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }
    c.border = BORDER
  })
  hr.height = 32

  let r = 4
  for (const row of rows) {
    const values = [
      row.settlementObject, row.kingdeeCode, row.currency,
      row.totalOriginal, row.totalRMB, row.invoicedOriginal, row.invoicedRMB,
      row.uninvoicedOriginal, row.uninvoicedRMB, row.note,
    ]
    const xr = ws.getRow(r)
    values.forEach((v, i) => {
      const c = xr.getCell(i + 1)
      c.value = v as any
      c.border = BORDER
      if (i >= 3 && typeof v === 'number') {
        c.numFmt = NUMFMT
        c.alignment = { horizontal: 'right' }
        if (v < 0) c.font = { color: { argb: 'FFC00000' } }
      } else if (i === 0) {
        c.alignment = { horizontal: 'left' }
      } else {
        c.alignment = { horizontal: 'center' }
      }
    })
    r++
  }

  const total = ['合计', '', '', ...Array.from({ length: 6 }, (_, i) => {
    const key = [
      'totalOriginal', 'totalRMB', 'invoicedOriginal', 'invoicedRMB',
      'uninvoicedOriginal', 'uninvoicedRMB',
    ][i] as keyof SummaryRow
    return Number(rows.reduce((s, x) => s + (x[key] as number), 0).toFixed(2))
  })]
  const tr = ws.getRow(r)
  total.forEach((v, i) => {
    const c = tr.getCell(i + 1)
    c.value = v as any
    c.fill = TOTAL_FILL
    c.font = { bold: true }
    c.border = BORDER
    if (i >= 3 && typeof v === 'number') {
      c.numFmt = NUMFMT
      c.alignment = { horizontal: 'right' }
    } else {
      c.alignment = { horizontal: 'center' }
    }
  })

  const widths = [36, 16, 9, 18, 20, 16, 18, 20, 22, 24]
  widths.forEach((w, i) => { ws.getColumn(i + 1).width = w })
  ws.views = [{ showGridLines: false, state: 'frozen', ySplit: 3 }]
  ws.autoFilter = { from: { row: 3, column: 1 }, to: { row: r - 1, column: 10 } }
}

const VOUCHER_HEADERS = [
  '日期', '凭证字', '凭证号', '附件数', '分录序号', '摘要', '科目代码', '科目名称',
  '借方金额', '贷方金额', '客户', '供应商', '职员', '项目', '部门', '存货',
  '自定义辅助核算类别', '自定义辅助核算编码', '自定义辅助核算类别1', '自定义辅助核算编码1',
  '数量', '单价', '原币金额', '币别', '汇率',
]

function writeVoucherSheet(ws: ExcelJS.Worksheet, lines: VoucherLine[]) {
  ws.views = [{ showGridLines: false }]
  const hr = ws.getRow(1)
  VOUCHER_HEADERS.forEach((h, i) => {
    const c = hr.getCell(i + 1)
    c.value = h
    c.fill = HEAD_FILL
    c.font = NAVY_FONT
    c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }
    c.border = BORDER
  })
  hr.height = 30

  lines.forEach((line, idx) => {
    const values: (string | number | null)[] = [
      line.date, line.voucherWord, line.voucherNo, line.attachment, line.seq,
      line.memo, line.accountCode, line.accountName, line.debit, line.credit,
      line.customer, line.supplier, line.employee, line.project, line.department,
      line.inventory, line.customType, line.customCode, line.customType1, line.customCode1,
      line.quantity, line.unitPrice, line.originalAmount, line.currency, line.rate,
    ]
    const xr = ws.getRow(idx + 2)
    values.forEach((v, i) => {
      const c = xr.getCell(i + 1)
      c.value = v as any
      c.border = BORDER
      if (i === 24) {
        c.numFmt = RATEFMT
        c.alignment = { horizontal: 'right' }
      } else if (i === 8 || i === 9 || i === 22) {
        c.numFmt = NUMFMT
        c.alignment = { horizontal: 'right' }
      }
      // 日期/凭证号/摘要 固定黄底
      if (i === 0 || i === 2 || i === 5) c.fill = YELLOW_FILL
      // 汇率异常整行标黄
      if (line.warn) c.fill = YELLOW_FILL
    })
  })

  const widths = [13, 9, 10, 9, 10, 16, 11, 24, 16, 16, 16, 16, 9, 9, 9, 9,
    18, 18, 18, 18, 9, 9, 16, 8, 10]
  widths.forEach((w, i) => { ws.getColumn(i + 1).width = w })
  ws.views = [{ showGridLines: false, state: 'frozen', ySplit: 1 }]
}
