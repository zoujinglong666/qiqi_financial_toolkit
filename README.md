# 计提收入 + 成本 · 上传即生成

纯前端财务助手：上传含四张源表的工作簿，浏览器本地计算未开票收入/成本，并生成金蝶凭证导入模板。**数据不出本地，无后端。**

## 运行

```bash
npm install
npm run dev        # 开发，默认 http://localhost:5173
npm run build      # 生产构建，输出到 dist/（静态托管即可）
```

## 部署到 GitHub Pages（自动）

已配置 `.github/workflows/deploy.yml`：每次 push 到 `main` 会自动 `npm ci` → `npm run build` → 发布到 Pages，无需手动同步构建产物。

**首次切换**（一次性）：仓库 **Settings → Pages → Build and deployment → Source**，选 **GitHub Actions**。之后即可自动部署。

访问地址：`https://zoujinglong666.github.io/qiqi_financial_toolkit/`

以前用 `gh-pages` 分支手动部署的方式可弃用（分支保留无影响）。Vite 使用相对路径 `base: './'`，静态托管开箱即用。

## 使用

1. 打开页面，拖入或选择工作簿（需含「应收明细表 / 开票收入 / 应付明细表 / 开票成本」四张源表）。
2. 页面自动识别四表、校验并计算。
3. 查看未开票收入/成本汇总与凭证统计，点击「下载结果 xlsx」。

结果工作簿含 3 个 sheet：未开票收入、未开票成本、凭证导入模板。

## 口径（与 skill / VBA 宏完全一致）

- 未开票 = 总金额 − 开票金额；开票含在总额中、全额扣减；按「金蝶编码 + 币种」聚合；收入/成本逻辑一致。
- 说明列：开票有而计提无的「编码+币种」→「冲减往期未开票收入/成本」。
- 凭证按币种一张：收入 借112202（客户=金蝶编码）/ 贷500102；成本 借540102 / 贷220202（供应商=金蝶编码）。
- 借贷金额取折合RMB；汇率=金额÷原币保留4位；原币为 0 或汇率为负整行标黄；负数金额照填负值。

## 结构

```
src/
├── core/
│   ├── types.ts       # 业务类型
│   ├── parse.ts       # 四表解析（含公式单元格解包、表头定位）
│   ├── calculate.ts   # 聚合 + 汇总 + 凭证生成（独立内核）
│   ├── export.ts      # 结果 Excel 生成（ExcelJS）
│   └── index.ts       # 对外出口
├── App.vue            # 三步向导界面
└── styles.css         # 深色精密终端风设计令牌
```
