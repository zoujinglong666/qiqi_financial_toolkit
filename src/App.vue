<script setup lang="ts">
import { ref, computed } from 'vue'
import ExcelJS from 'exceljs'
import { calculate, buildResultWorkbook } from './core'
import type { CalcResult, SummaryRow, VoucherLine } from './core'

type Phase = 'idle' | 'parsing' | 'ready' | 'error'
type DetailKind = 'revenue' | 'cost' | 'vouchers' | null

const phase = ref<Phase>('idle')
const fileName = ref('')
const fileSize = ref('')
const errorMsg = ref('')
const result = ref<CalcResult | null>(null)
const dragging = ref(false)
const fileInput = ref<HTMLInputElement | null>(null)

// 详情弹窗
const detailKind = ref<DetailKind>(null)
const detailQuery = ref('')
const detailPage = ref(1)
const PAGE_SIZE = 50

const fmt = (n: number) => n.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
const fmtInt = (n: number) => n.toLocaleString('zh-CN')

const step = computed(() => {
  if (phase.value === 'ready') return 3
  if (phase.value === 'parsing') return 2
  return 1
})

function pickFile() {
  fileInput.value?.click()
}

function onFileChange(e: Event) {
  const input = e.target as HTMLInputElement
  const file = input.files?.[0]
  if (file) handleFile(file)
  input.value = ''
}

function onDrop(e: DragEvent) {
  dragging.value = false
  const file = e.dataTransfer?.files?.[0]
  if (file) handleFile(file)
}

async function handleFile(file: File) {
  errorMsg.value = ''
  result.value = null
  detailKind.value = null
  fileName.value = file.name
  fileSize.value = file.size > 1024 * 1024
    ? `${(file.size / 1024 / 1024).toFixed(1)} MB`
    : `${Math.max(1, Math.round(file.size / 1024))} KB`
  phase.value = 'parsing'
  try {
    const buf = await file.arrayBuffer()
    const wb = new ExcelJS.Workbook()
    await wb.xlsx.load(buf)
    result.value = calculate(wb)
    phase.value = 'ready'
  } catch (err) {
    errorMsg.value = err instanceof Error ? err.message : String(err)
    phase.value = 'error'
  }
}

function reset() {
  phase.value = 'idle'
  result.value = null
  fileName.value = ''
  errorMsg.value = ''
  detailKind.value = null
}

async function download() {
  if (!result.value) return
  try {
    const buf = await buildResultWorkbook(result.value)
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = `计提未开票收入成本_${result.value.period.replace(/[年月]/g, '')}.xlsx`
    a.click()
    URL.revokeObjectURL(url)
  } catch (err) {
    errorMsg.value = err instanceof Error ? err.message : String(err)
    phase.value = 'error'
  }
}

// -------- 详情弹窗数据 --------
const summaryHeaders = [
  '结算对象', '金蝶编码', '币种', '总金额(原币)', '总金额(折合RMB)',
  '开票原币', '开票折合RMB', '未开票(原币)', '未开票(折合RMB)', '说明',
]
const voucherHeaders = [
  '分录序号', '摘要', '科目代码', '科目名称', '借方金额', '贷方金额',
  '客户', '供应商', '原币金额', '币别', '汇率',
]

interface DetailData {
  title: string
  headers: string[]
  rows: (string | number | null)[][]
  numericCols: number[]
}

const detailData = computed<DetailData | null>(() => {
  if (!result.value || !detailKind.value) return null
  if (detailKind.value === 'vouchers') {
    const rows = result.value.vouchers.map((v: VoucherLine) => [
      v.seq, v.memo, v.accountCode, v.accountName,
      v.debit, v.credit, v.customer, v.supplier,
      v.originalAmount, v.currency, v.rate,
    ])
    return { title: '导出生成数据 · 分录明细', headers: voucherHeaders, rows, numericCols: [4, 5, 8, 10] }
  }
  const isRev = detailKind.value === 'revenue'
  const list = isRev ? result.value.revenue : result.value.cost
  const rows = list.map((r: SummaryRow) => [
    r.settlementObject, r.kingdeeCode, r.currency,
    r.totalOriginal, r.totalRMB, r.invoicedOriginal, r.invoicedRMB,
    r.uninvoicedOriginal, r.uninvoicedRMB, r.note,
  ])
  return {
    title: isRev ? '未开票收入 · 明细数据' : '未开票成本 · 明细数据',
    headers: summaryHeaders,
    rows,
    numericCols: [3, 4, 5, 6, 7, 8],
  }
})

const filteredRows = computed(() => {
  const d = detailData.value
  if (!d) return []
  const q = detailQuery.value.trim().toLowerCase()
  if (!q) return d.rows
  return d.rows.filter((r) => r.some((c) => String(c ?? '').toLowerCase().includes(q)))
})

const totalPages = computed(() => Math.max(1, Math.ceil(filteredRows.value.length / PAGE_SIZE)))
const pagedRows = computed(() => {
  const start = (detailPage.value - 1) * PAGE_SIZE
  return filteredRows.value.slice(start, start + PAGE_SIZE)
})

function openDetail(kind: DetailKind) {
  detailKind.value = kind
  detailQuery.value = ''
  detailPage.value = 1
  document.body.style.overflow = 'hidden'
}

function closeDetail() {
  detailKind.value = null
  document.body.style.overflow = ''
}

function onDetailQuery() {
  detailPage.value = 1
}

function cellText(v: string | number | null, numeric: boolean): string {
  if (v === null || v === undefined || v === '') return '—'
  if (numeric && typeof v === 'number') return fmt(v)
  return String(v)
}
</script>

<template>
  <div class="shell">
    <header class="topbar">
      <div class="brand">
        <span class="mark">Σ</span>
        <div>
          <div class="brand-title">计提收入 + 成本</div>
          <div class="brand-sub">本月应计提未开票汇总 · 金蝶凭证导入</div>
        </div>
      </div>
      <div class="local-tag"><span class="dot"></span>LOCAL · 数据不出本地</div>
    </header>

    <main class="main">
      <div class="steps">
        <div class="step" :class="{ done: step > 1, active: step === 1 }">
          <span class="step-num">{{ step > 1 ? '✓' : '1' }}</span><span>上传</span>
        </div>
        <span class="step-line"></span>
        <div class="step" :class="{ done: step > 2, active: step === 2 }">
          <span class="step-num">{{ step > 2 ? '✓' : '2' }}</span><span>校验</span>
        </div>
        <span class="step-line"></span>
        <div class="step" :class="{ done: step >= 3, active: step === 3 }">
          <span class="step-num">3</span><span>下载</span>
        </div>
      </div>

      <section v-if="phase === 'idle'" class="upload-zone" :class="{ dragging }"
        @dragover.prevent="dragging = true" @dragleave.prevent="dragging = false" @drop.prevent="onDrop"
        @click="pickFile">
        <div class="upload-icon">＋</div>
        <div class="upload-title">拖入工作簿，或点击选择文件</div>
        <div class="upload-hint">需含「应收明细表 / 开票收入 / 应付明细表 / 开票成本」四张源表 · xlsx</div>
        <button class="btn ghost">选择文件</button>
        <input ref="fileInput" type="file" accept=".xlsx,.xls" hidden @change="onFileChange" />
      </section>

      <section v-else-if="phase === 'parsing'" class="status-card">
        <div class="spinner"></div>
        <div class="status-title">正在解析并计算…</div>
        <div class="status-sub">{{ fileName }}</div>
      </section>

      <section v-else-if="phase === 'error'" class="status-card error">
        <div class="error-icon">!</div>
        <div class="status-title">生成失败</div>
        <div class="error-msg">{{ errorMsg }}</div>
        <button class="btn ghost" @click="reset">重新选择文件</button>
      </section>

      <template v-else-if="phase === 'ready' && result">
        <section class="file-card">
          <div class="file-badge">XLS</div>
          <div class="file-info">
            <div class="file-name">{{ fileName }}</div>
            <div class="file-meta">{{ fileSize }} · 已识别 {{ result.sources.length }} 张源表 · {{ result.period }}</div>
          </div>
          <button class="btn ghost small" @click="reset">更换文件</button>
        </section>

        <section class="section-block">
          <div class="section-head">
            <span class="section-title">源数据 · 按币种汇总</span>
            <span class="section-hint">原币金额与折合 RMB 金额</span>
          </div>
          <div class="source-grid">
            <div v-for="s in result.sources" :key="s.name" class="source-card">
              <div class="source-card-head">
                <span class="source-name">{{ s.name }}</span>
                <span class="source-rows">{{ fmtInt(s.rows) }} 行</span>
              </div>
              <table class="mini-table">
                <thead>
                  <tr><th>币种</th><th>原币金额</th><th>折合RMB</th></tr>
                </thead>
                <tbody>
                  <tr v-for="c in s.byCurrency" :key="c.currency">
                    <td class="cur">{{ c.currency }}</td>
                    <td class="num">{{ fmt(c.original) }}</td>
                    <td class="num">{{ fmt(c.rmb) }}</td>
                  </tr>
                </tbody>
                <tfoot>
                  <tr>
                    <td>合计</td>
                    <td class="num">{{ fmt(s.byCurrency.reduce((a, c) => a + c.original, 0)) }}</td>
                    <td class="num">{{ fmt(s.byCurrency.reduce((a, c) => a + c.rmb, 0)) }}</td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </div>
        </section>

        <section class="section-block">
          <div class="section-head">
            <span class="section-title">未开票汇总</span>
            <span class="section-hint">点击卡片查看明细数据</span>
          </div>
          <div class="result-grid">
            <div class="metric clickable" @click="openDetail('revenue')">
              <div class="metric-label">未开票收入</div>
              <div class="metric-value amber">{{ fmt(result.revenueTotal.rmb) }}</div>
              <div class="metric-foot">
                <span>折合 RMB</span>
                <span class="sep">·</span>
                <span>原币 {{ fmt(result.revenueTotal.original) }}</span>
              </div>
              <div class="metric-foot">{{ fmtInt(result.revenue.length) }} 组 · 查看明细 →</div>
            </div>
            <div class="metric clickable" @click="openDetail('cost')">
              <div class="metric-label">未开票成本</div>
              <div class="metric-value blue">{{ fmt(result.costTotal.rmb) }}</div>
              <div class="metric-foot">
                <span>折合 RMB</span>
                <span class="sep">·</span>
                <span>原币 {{ fmt(result.costTotal.original) }}</span>
              </div>
              <div class="metric-foot">{{ fmtInt(result.cost.length) }} 组 · 查看明细 →</div>
            </div>
          </div>
        </section>

        <section v-if="result.warnLines" class="warn-bar">
          <span class="warn-dot"></span>
          导出行中 {{ result.warnLines }} 行因汇率异常（原币为 0 或汇率为负）已整行标黄
        </section>

        <section class="download-bar">
          <div class="dl-info clickable" @click="openDetail('vouchers')">
            <span class="dl-title">导出生成数据</span>
            <span class="dl-sub">{{ fmtInt(result.voucherCount) }} 张凭证 / {{ fmtInt(result.vouchers.length) }} 行分录 · 点击查看明细</span>
          </div>
          <button class="btn primary" @click="download">下载结果 xlsx ↓</button>
        </section>
      </template>

      <footer class="foot">
        口径：未开票 = 总金额 − 开票金额（开票含往期）· 按 金蝶编码 + 币种 聚合 · 收入成本逻辑一致
      </footer>
    </main>

    <!-- 详情弹窗 -->
    <div v-if="detailKind && detailData" class="modal-mask" @click.self="closeDetail">
      <div class="modal">
        <div class="modal-head">
          <div>
            <div class="modal-title">{{ detailData.title }}</div>
            <div class="modal-sub">共 {{ fmtInt(filteredRows.length) }} 行 · 金额单位按列标题</div>
          </div>
          <button class="modal-close" @click="closeDetail">×</button>
        </div>
        <div class="modal-tools">
          <input v-model="detailQuery" class="search" placeholder="搜索编码 / 结算对象 / 币种…" @input="onDetailQuery" />
          <span class="page-info">第 {{ detailPage }} / {{ totalPages }} 页</span>
          <button class="btn ghost small" :disabled="detailPage <= 1" @click="detailPage--">上一页</button>
          <button class="btn ghost small" :disabled="detailPage >= totalPages" @click="detailPage++">下一页</button>
        </div>
        <div class="table-scroll">
          <table class="detail-table">
            <thead>
              <tr>
                <th v-for="(h, i) in detailData.headers" :key="i" :class="{ num: detailData.numericCols.includes(i) }">{{ h }}</th>
              </tr>
            </thead>
            <tbody>
              <tr v-for="(row, ri) in pagedRows" :key="ri">
                <td v-for="(c, ci) in row" :key="ci"
                  :class="{ num: detailData.numericCols.includes(ci), neg: detailData.numericCols.includes(ci) && typeof c === 'number' && c < 0, warnrow: detailKind === 'vouchers' && result?.vouchers[(detailPage - 1) * PAGE_SIZE + ri]?.warn }">
                  {{ cellText(c, detailData.numericCols.includes(ci)) }}
                </td>
              </tr>
            </tbody>
          </table>
        </div>
        <div class="modal-foot">
          <span>每页 {{ PAGE_SIZE }} 行</span>
          <button class="btn ghost small" @click="closeDetail">关闭</button>
        </div>
      </div>
    </div>
  </div>
</template>
