# @excel-grid/core

可重用的 React Excel-like 表格元件。

## 特色

- 完整鍵盤操作：方向鍵、Tab / Shift+Tab、Enter / Shift+Enter、F2、Esc、Delete、Home/End、Ctrl+Home/End、Ctrl+A、直接打字覆寫
- 範圍選取（滑鼠拖曳、Shift+方向鍵）
- 公式 engine（遞迴下降 parser，支援循環參照偵測）
- Copy / Paste / Cut（Ctrl+C / V / X），貼上時公式參照自動位移
- **Fill handle**（選取右下角方塊拖曳）：偵測等差數列延續 / 單格複製 / 多格 pattern 循環 / 公式自動位移
- **Undo / Redo**（Ctrl+Z / Ctrl+Y / Ctrl+Shift+Z，最多保留 100 步），formula bar 也有按鈕
- **右鍵批量運算**：× ÷ + −、+N% / −N%、四捨五入到 N、取代為 N；預設四組百分比 preset；公式格會 wrap 保留反應性
- 公式 bar（最下方顯示 SUM / COUNT / AVG）
- A/1 座標與自訂 header 可同時顯示，可 toggle
- Active cell 所在的 row/column header 高亮
- 受控 / 非受控兩種模式

## 使用

```tsx
import { ExcelGrid, type GridData } from "@excel-grid";
import "@excel-grid/styles.css";

export function MyEditor() {
  const [data, setData] = useState<GridData>({
    A1: { raw: "100" },
    B1: { raw: "200" },
    C1: { raw: "=A1+B1" }, // 顯示 300
  });
  return <ExcelGrid rows={20} cols={10} data={data} onChange={setData} />;
}
```

## Props

| Prop | 型別 | 說明 |
| --- | --- | --- |
| `rows` | `number` | 列數 |
| `cols` | `number` | 行數 |
| `data` | `GridData` | 受控資料 (搭配 `onChange`) |
| `defaultData` | `GridData` | 非受控初始資料 |
| `onChange` | `(data) => void` | 資料改變時觸發 |
| `columnHeaders` | `string[]` | 自訂欄標題，長度需 = `cols`。不給就用 A, B, C... |
| `rowHeaders` | `string[]` | 自訂列標題，長度需 = `rows`。不給就用 1, 2, 3... |
| `columnWidths` | `number[]` | 每欄寬度 (px) |
| `defaultColWidth` | `number` | 預設欄寬，預設 110 |
| `defaultRowHeight` | `number` | 預設列高，預設 28 |
| `showFormulaBar` | `boolean` | 是否顯示公式 bar，預設 true |
| `showCoordHeaders` | `boolean` | 當有自訂 header 時，是否同時顯示 A/B/C、1/2/3 座標。省略則預設 `true`。使用者也可在 UI 中 toggle |
| `readOnly` | `boolean` | 唯讀 |
| `height` | `number \| string` | 最大高度 |

## GridData 格式

```ts
type GridData = Record<string, { raw: string }>;
// e.g. { A1: { raw: "100" }, B2: { raw: "=A1*2" } }
```

`raw` 就是使用者看到的原始字串；若以 `=` 開頭會被當作公式評估。

## 支援的公式

- 運算子：`+` `-` `*` `/` 與括號
- Cell reference：`A1`, `AB12`
- Range（限在函式參數內）：`A1:C3`
- 函式：`SUM`, `AVERAGE` (`AVG`), `MIN`, `MAX`, `COUNT`, `ROUND`, `ABS`, `IF`
- 常數：`TRUE` / `FALSE` (= 1 / 0)

範例：

```
=SUM(B2:B10)
=AVERAGE(A1:A5)*1.2
=IF(B5-B6, "正", 0)      # 注意: 本 engine 文字 literal 尚未支援，請純數字
=(A1+A2)/2
=ROUND(A1*1.05, 0)
```

## 錯誤代碼

| 代碼 | 意義 |
| --- | --- |
| `#SYNTAX!` | 公式語法錯誤 |
| `#DIV/0!` | 除以 0 |
| `#CIRC!` | 循環參照 |
| `#NAME?` | 未知函式 / 識別子 |
| `#NUM!` | 無法解析為數字 |
| `#REF!` | 複製貼上後的 cell 參照超出範圍 |

## 搬移成獨立 npm 套件

目前透過 root `tsconfig.json` 的 `paths` 以 `@excel-grid` 引用。要變成真正的 npm 套件：

1. 加入 `main` / `module` / `types` 並做 build (e.g. `tsup src/index.ts --format cjs,esm --dts`)
2. 改 root `tsconfig.json` 移除 `paths`
3. 在 root `package.json` 改成 `"@excel-grid/core": "^0.1.0"` 或 `"file:packages/excel-grid"`
