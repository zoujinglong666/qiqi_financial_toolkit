export type Currency = string

/** 聚合键：金蝶编码||币种 */
export interface Agg {
  original: number
  rmb: number
}

export interface SummaryRow {
  settlementObject: string
  kingdeeCode: string
  currency: Currency
  totalOriginal: number
  totalRMB: number
  invoicedOriginal: number
  invoicedRMB: number
  uninvoicedOriginal: number
  uninvoicedRMB: number
  note: string
}

export interface VoucherLine {
  date: string | null
  voucherWord: string
  voucherNo: string | null
  attachment: number
  seq: number
  memo: string
  accountCode: string
  accountName: string
  debit: number | null
  credit: number | null
  customer: string | null
  supplier: string | null
  employee: null
  project: null
  department: null
  inventory: null
  customType: null
  customCode: null
  customType1: null
  customCode1: null
  quantity: null
  unitPrice: null
  originalAmount: number
  currency: Currency
  rate: number | null
  /** 汇率异常（原币为0或汇率为负）→ 整行标黄 */
  warn: boolean
}

export interface CurrencyTotal {
  currency: string
  original: number
  rmb: number
}

export interface SourceInfo {
  name: string
  rows: number
  byCurrency: CurrencyTotal[]
}

export interface CalcResult {
  period: string
  sources: SourceInfo[]
  revenue: SummaryRow[]
  cost: SummaryRow[]
  vouchers: VoucherLine[]
  revenueTotal: { original: number; rmb: number }
  costTotal: { original: number; rmb: number }
  voucherCount: number
  warnLines: number
  currencyBalance: { currency: string; debit: number; credit: number; ok: boolean }[]
}
