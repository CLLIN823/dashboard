# Dashboard (Next.js)

一個包含兩個頁面的 Next.js 14 App Router 範例：

1. **`/` 銷售分析** — React + WebDataRocks 互動式樞紐分析表 (mock data)
2. **`/budget` 預算編輯** — 使用自製 `@excel-grid` 套件的 Excel-like 編輯表格

## 快速開始

```bash
npm install
npm run dev
```

打開 http://localhost:3000

## 指令

| 指令 | 說明 |
| --- | --- |
| `npm run dev` | 啟動 dev server |
| `npm run build` | 產生 production build |
| `npm run start` | 跑 production build |
| `npm run typecheck` | TypeScript type check (排除 `.next`) |
| `npm run test:formula` | 執行 excel-grid formula engine 單元測試 |

## 專案結構

```
.
├── app/
│   ├── globals.css              # 全域樣式
│   ├── layout.tsx               # 根 layout (含導覽列)
│   ├── page.tsx                 # 首頁 — 銷售分析
│   └── budget/
│       ├── page.tsx             # /budget route (server component)
│       └── BudgetEditor.tsx     # client component，使用 @excel-grid
├── components/
│   └── PivotTable.tsx           # WebDataRocks client component
├── data/
│   └── mockSalesData.ts         # Mock 銷售資料產生器
├── packages/
│   └── excel-grid/              # 自製可重用的 Excel-like 套件
│       ├── README.md
│       ├── package.json
│       └── src/
│           ├── ExcelGrid.tsx    # 主元件
│           ├── formula.ts       # 公式 engine
│           ├── formula.test.ts  # 公式 engine 單元測試
│           ├── index.ts         # 對外 API
│           ├── styles.css
│           ├── types.ts
│           └── utils.ts
├── next.config.mjs
├── package.json
├── tsconfig.json                # 主 tsconfig (含 @excel-grid paths)
└── tsconfig.check.json          # 給 `npm run typecheck` 使用的派生 config
```

## 頁面 1：/  銷售分析

- 300 筆隨機 mock 銷售資料（seed 固定，SSR/CSR 一致，不會 hydration mismatch）
- 標準銷售欄位：日期、區域、產品類別、產品、業務員、數量、單價、銷售額、成本、利潤
- 預設樞紐 slice：**Rows = 區域、Columns = 產品類別、Measure = 銷售額 (sum)**
- 內建 WebDataRocks toolbar，可直接在瀏覽器內拖拉欄位、切換 measure、匯出 Excel/HTML/PDF
- 頁面頂部四張摘要卡（總銷售額 / 總利潤 / 總銷售數量 / 平均單筆訂單）

### 技術重點
- `components/PivotTable.tsx` 必須是 client component，因為 WebDataRocks 會存取 `window` / `document`。採 `useEffect` 內 `await import("webdatarocks")` 的 late-import 模式避開 SSR。
- `data/mockSalesData.ts` 回傳陣列第一筆是欄位 schema；`type: "date string"` 讓 WebDataRocks 自動提供 年/季/月 drill-down。

## 頁面 2：/budget  預算編輯

- 使用自製 `@excel-grid` 套件做出 Excel-like 編輯表格
- 12 列預算類別（收入 / 成本 / 毛利 / 營業費用 / 淨利）× 13 欄（1~12 月 + 總計）
- `▶` 開頭的列由公式自動計算
- 支援公式：`=A1+B1`、`=SUM(A6:A10)`、`=AVERAGE(A1:L1)`、`=IF(A1, 100, 0)` …
- 鍵盤操作（方向鍵 / Tab / Enter / F2 / Esc / Delete / Ctrl+A/C/V/X）
- localStorage 自動儲存，頁面重新整理仍在
- 匯出 CSV（含 BOM，Excel 開中文不亂碼）
- 五張摘要卡：年度總收入 / 成本 / 毛利 / 費用 / 淨利

## 套件：@excel-grid

詳細說明請見 [`packages/excel-grid/README.md`](./packages/excel-grid/README.md)。透過 `tsconfig.json` 的 `paths` 設定以 `@excel-grid` 引用，未來可抽出為獨立 npm 套件。

### 最小使用範例

```tsx
"use client";
import { ExcelGrid, type GridData } from "@excel-grid";
import "@excel-grid/styles.css";
import { useState } from "react";

export default function MyGrid() {
  const [data, setData] = useState<GridData>({
    A1: { raw: "100" },
    B1: { raw: "200" },
    C1: { raw: "=A1+B1" }, // 顯示 300
  });
  return <ExcelGrid rows={10} cols={5} data={data} onChange={setData} />;
}
```

### Formula engine 單元測試

```bash
npm run test:formula
```

目前涵蓋：四則運算、cell reference、range、多層巢狀公式、#DIV/0!、#CIRC! 循環參照偵測、#NAME?、#SYNTAX! 等 24 個測試。
