"use client";

import { useEffect, useMemo, useRef, useState } from "react";
import {
  ExcelGrid,
  colIndexToLetter,
  coordToId,
  evaluateAll,
  type CellCoord,
  type ContextMenuItem,
  type ExcelGridHandle,
  type GridData,
  type ComputedMap,
} from "@excel-grid";
import "@excel-grid/styles.css";

const CY_STORAGE_KEY = "budget-editor-v1";
const LY_STORAGE_KEY = "budget-editor-ly-v1";

// 預算類別 (Rows)
const ROW_LABELS = [
  "產品銷售收入", // 0
  "服務收入", // 1
  "▶ 總收入", // 2 (formula)
  "營業成本 (COGS)", // 3
  "▶ 毛利", // 4 (formula)
  "薪資", // 5
  "租金", // 6
  "行銷費用", // 7
  "辦公用品", // 8
  "其他費用", // 9
  "▶ 營業費用合計", // 10 (formula)
  "▶ 營業淨利", // 11 (formula)
];

const MONTH_LABELS = [
  "1 月",
  "2 月",
  "3 月",
  "4 月",
  "5 月",
  "6 月",
  "7 月",
  "8 月",
  "9 月",
  "10 月",
  "11 月",
  "12 月",
  "總計",
];

const ROWS = ROW_LABELS.length;
const COLS = MONTH_LABELS.length;

/** 今年 (CY) 月份原始數據 */
const CY_MONTHLY: Record<number, number[]> = {
  0: [450000, 480000, 520000, 500000, 550000, 600000, 620000, 610000, 580000, 570000, 590000, 650000], // 產品銷售
  1: [80000, 85000, 90000, 88000, 95000, 100000, 105000, 103000, 98000, 97000, 99000, 110000],         // 服務收入
  3: [200000, 210000, 230000, 220000, 240000, 260000, 270000, 265000, 250000, 245000, 255000, 285000], // COGS
  5: [120000, 120000, 120000, 120000, 125000, 125000, 125000, 125000, 125000, 130000, 130000, 130000], // 薪資
  6: [30000, 30000, 30000, 30000, 30000, 30000, 30000, 30000, 30000, 30000, 30000, 30000],             // 租金
  7: [15000, 20000, 25000, 30000, 40000, 50000, 50000, 45000, 40000, 35000, 35000, 60000],             // 行銷
  8: [5000, 4500, 5200, 4800, 5500, 6000, 5800, 5500, 5200, 5300, 5400, 6200],                         // 辦公
  9: [8000, 7500, 9000, 8500, 9500, 10000, 10500, 10200, 9800, 9500, 9600, 11000],                    // 其他
};

// LY: CY × 0.82 × 每月 noise，保留預算該有的季節性差異
const LY_BASE = 0.82;
const LY_MONTH_NOISE = [1.04, 0.97, 0.93, 1.02, 0.96, 1.01, 1.05, 1.00, 0.94, 0.99, 1.03, 0.92];

const LY_MONTHLY: Record<number, number[]> = Object.fromEntries(
  Object.entries(CY_MONTHLY).map(([rs, vals]) => [
    rs,
    vals.map(
      (v, c) => Math.round((v * LY_BASE * LY_MONTH_NOISE[c]) / 1000) * 1000
    ),
  ])
);

/** 給一份月份數據，產出完整含公式的 GridData */
function buildBudgetFrom(monthly: Record<number, number[]>): GridData {
  const data: GridData = {};
  for (const rs of Object.keys(monthly)) {
    const r = parseInt(rs, 10);
    const vals = monthly[r];
    for (let c = 0; c < 12; c++) {
      data[`${colIndexToLetter(c)}${r + 1}`] = { raw: String(vals[c]) };
    }
  }
  // 公式列
  for (let c = 0; c < 12; c++) {
    const col = colIndexToLetter(c);
    data[`${col}3`] = { raw: `=${col}1+${col}2` };
    data[`${col}5`] = { raw: `=${col}3-${col}4` };
    data[`${col}11`] = { raw: `=SUM(${col}6:${col}10)` };
    data[`${col}12`] = { raw: `=${col}5-${col}11` };
  }
  // 總計欄
  for (let r = 0; r < ROWS; r++) {
    data[`M${r + 1}`] = { raw: `=SUM(A${r + 1}:L${r + 1})` };
  }
  return data;
}

function buildInitialBudget(): GridData {
  return buildBudgetFrom(CY_MONTHLY);
}

function buildInitialLY(): GridData {
  return buildBudgetFrom(LY_MONTHLY);
}

function csvEscape(s: string): string {
  if (s === null || s === undefined) return "";
  const needsQuote = /[",\n]/.test(s);
  const escaped = s.replace(/"/g, '""');
  return needsQuote ? `"${escaped}"` : escaped;
}

function readCellNumber(
  data: GridData,
  id: string,
  computed: ComputedMap
): number {
  const raw = data[id]?.raw;
  if (!raw) return 0;
  if (raw.startsWith("=")) {
    const c = computed.get(id);
    return c && !c.error && typeof c.value === "number" ? c.value : 0;
  }
  const n = Number(raw);
  return Number.isFinite(n) ? n : 0;
}

const COL_WIDTHS = [
  ...Array.from({ length: 12 }, () => 100),
  130, // 總計
];

type LyView = "full" | "row" | "hidden";
type DeltaView = "full" | "row" | "hidden";

export default function BudgetEditor() {
  const [data, setData] = useState<GridData>(() => buildInitialBudget());
  const [lyData, setLyData] = useState<GridData>(() => buildInitialLY());
  const [loaded, setLoaded] = useState(false);

  const [lyView, setLyView] = useState<LyView>("full");
  const [deltaView, setDeltaView] = useState<DeltaView>("row");
  const [activeRow, setActiveRow] = useState(0);
  const [activeCol, setActiveCol] = useState(0);

  // Viewport refs 用於捲動同步 (CY 是 source，其他跟隨)
  const cyViewportRef = useRef<HTMLDivElement | null>(null);
  const lyViewportRef = useRef<HTMLDivElement | null>(null); // LY full or row 單例
  const deltaViewportRef = useRef<HTMLDivElement | null>(null);

  // CY 的命令式 ref — 讓對照表右鍵選單能叫 CY 跳格編輯
  const cyGridRef = useRef<ExcelGridHandle>(null);

  // LY / Δ full 模式的右鍵額外選單：同 row/col 跳到 CY
  const fullGridExtraMenu: ContextMenuItem[] = [
    {
      label: "➜ 跳到今年同格編輯",
      onClick: (coord: CellCoord) => cyGridRef.current?.startEdit(coord),
    },
  ];

  // LY / Δ row-only 模式的右鍵額外選單：row=0 映射回 activeRow
  const rowGridExtraMenu: ContextMenuItem[] = [
    {
      label: "➜ 跳到今年同格編輯",
      onClick: (coord: CellCoord) =>
        cyGridRef.current?.startEdit({ row: activeRow, col: coord.col }),
    },
  ];

  // 從 localStorage rehydrate
  useEffect(() => {
    try {
      const rawCy = localStorage.getItem(CY_STORAGE_KEY);
      if (rawCy) {
        const parsed = JSON.parse(rawCy);
        if (parsed && typeof parsed === "object" && !Array.isArray(parsed))
          setData(parsed as GridData);
      }
      const rawLy = localStorage.getItem(LY_STORAGE_KEY);
      if (rawLy) {
        const parsed = JSON.parse(rawLy);
        if (parsed && typeof parsed === "object" && !Array.isArray(parsed))
          setLyData(parsed as GridData);
      }
    } catch {
      /* ignore */
    }
    setLoaded(true);
  }, []);

  // auto-save CY
  useEffect(() => {
    if (!loaded) return;
    try {
      localStorage.setItem(CY_STORAGE_KEY, JSON.stringify(data));
    } catch {
      /* ignore */
    }
  }, [data, loaded]);

  // auto-save LY (就算 LY 唯讀，Reset 時會覆寫也要存)
  useEffect(() => {
    if (!loaded) return;
    try {
      localStorage.setItem(LY_STORAGE_KEY, JSON.stringify(lyData));
    } catch {
      /* ignore */
    }
  }, [lyData, loaded]);

  // CY → LY/strip/delta 水平捲動同步 (單向)
  useEffect(() => {
    const cy = cyViewportRef.current;
    if (!cy) return;
    const onScroll = () => {
      const sl = cy.scrollLeft;
      const targets = [lyViewportRef.current, deltaViewportRef.current];
      for (const t of targets) {
        if (t && t.scrollLeft !== sl) t.scrollLeft = sl;
      }
    };
    cy.addEventListener("scroll", onScroll, { passive: true });
    // 初始化：如果 CY 有現成 scrollLeft 也同步一次
    onScroll();
    return () => cy.removeEventListener("scroll", onScroll);
    // lyView / deltaView 變化時，LY / Δ grid 會 mount/unmount，需要重新綁
  }, [lyView, deltaView, loaded]);

  const cyComputed = useMemo(() => evaluateAll(data), [data]);
  const lyComputed = useMemo(() => evaluateAll(lyData), [lyData]);

  // Δ% 列 — active row 每欄的 CY/LY − 1
  const deltaRow = useMemo(() => {
    const items: Array<{
      col: number;
      cy: number;
      ly: number;
      pct: number | null;
    }> = [];
    for (let c = 0; c < COLS; c++) {
      const id = coordToId({ row: activeRow, col: c });
      const cy = readCellNumber(data, id, cyComputed);
      const ly = readCellNumber(lyData, id, lyComputed);
      const pct = ly === 0 ? null : ((cy - ly) / ly) * 100;
      items.push({ col: c, cy, ly, pct });
    }
    return items;
  }, [activeRow, data, lyData, cyComputed, lyComputed]);

  // 把 LY 的 active row 展平成一個 1-row GridData (公式值先算出來，strip 中沒有 ref 可解析)
  const lyRowGridData: GridData = useMemo(() => {
    const d: GridData = {};
    for (let c = 0; c < COLS; c++) {
      const targetId = coordToId({ row: 0, col: c });
      const srcId = coordToId({ row: activeRow, col: c });
      const srcRaw = lyData[srcId]?.raw;
      if (srcRaw === undefined || srcRaw === "") continue;
      if (srcRaw.startsWith("=")) {
        const c0 = lyComputed.get(srcId);
        if (c0 && !c0.error && typeof c0.value === "number") {
          d[targetId] = { raw: String(c0.value) };
        }
      } else {
        d[targetId] = { raw: srcRaw };
      }
    }
    return d;
  }, [activeRow, lyData, lyComputed]);

  // Δ% 1-row GridData (raw 用帶符號的百分比字串)
  const deltaGridData: GridData = useMemo(() => {
    const d: GridData = {};
    deltaRow.forEach((item, c) => {
      const id = coordToId({ row: 0, col: c });
      if (item.pct === null) {
        d[id] = { raw: "—" };
      } else {
        const sign = item.pct > 0 ? "+" : "";
        d[id] = { raw: `${sign}${item.pct.toFixed(1)}%` };
      }
    });
    return d;
  }, [deltaRow]);

  // Δ% 全表 GridData — 每個 cell 都算 CY/LY-1
  const deltaFullGridData: GridData = useMemo(() => {
    const d: GridData = {};
    for (let r = 0; r < ROWS; r++) {
      for (let c = 0; c < COLS; c++) {
        const id = coordToId({ row: r, col: c });
        const cyNum = readCellNumber(data, id, cyComputed);
        const lyNum = readCellNumber(lyData, id, lyComputed);
        if (lyNum === 0) {
          d[id] = { raw: "—" };
        } else {
          const pct = ((cyNum - lyNum) / lyNum) * 100;
          const sign = pct > 0 ? "+" : "";
          d[id] = { raw: `${sign}${pct.toFixed(1)}%` };
        }
      }
    }
    return d;
  }, [data, lyData, cyComputed, lyComputed]);

  // Δ% cell 樣式：正數綠、負數紅
  const deltaCellClass = (_coord: CellCoord, raw: string | undefined) => {
    if (!raw || raw === "—") return "budget-delta-zero";
    if (raw.startsWith("+")) return "budget-delta-pos";
    if (raw.startsWith("-")) return "budget-delta-neg";
    return "budget-delta-zero";
  };

  function handleReset() {
    if (
      typeof window !== "undefined" &&
      window.confirm("確定要重設為預設預算嗎？目前的編輯會被清除 (LY 也會重設)。")
    ) {
      setData(buildInitialBudget());
      setLyData(buildInitialLY());
    }
  }

  function handleCopyAllLyToCy() {
    if (
      typeof window !== "undefined" &&
      window.confirm(
        "要把整張「去年預算」複製到「今年預算」嗎？\n目前的 CY 編輯會被覆寫。\n(可按 Ctrl+Z 還原)"
      )
    ) {
      setData({ ...lyData });
    }
  }

  function handleCopyRowLyToCy() {
    const rowIdx = activeRow;
    setData((curr) => {
      const next = { ...curr };
      for (let c = 0; c < COLS; c++) {
        const id = coordToId({ row: rowIdx, col: c });
        const lyRaw = lyData[id]?.raw;
        if (lyRaw === undefined || lyRaw === "") {
          delete next[id];
        } else {
          next[id] = { raw: lyRaw };
        }
      }
      return next;
    });
  }

  function handleExportCSV() {
    const computed = evaluateAll(data);
    const lines: string[] = [];
    lines.push(["類別", ...MONTH_LABELS].map(csvEscape).join(","));
    for (let r = 0; r < ROWS; r++) {
      const line: string[] = [ROW_LABELS[r]];
      for (let c = 0; c < COLS; c++) {
        const id = `${colIndexToLetter(c)}${r + 1}`;
        const cell = data[id];
        if (!cell || !cell.raw) {
          line.push("");
          continue;
        }
        if (cell.raw.startsWith("=")) {
          const v = computed.get(id);
          if (!v) line.push("");
          else line.push(String(v.value));
        } else {
          line.push(cell.raw);
        }
      }
      lines.push(line.map(csvEscape).join(","));
    }
    const csv = "\ufeff" + lines.join("\n");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "budget.csv";
    a.click();
    URL.revokeObjectURL(url);
  }

  const summary = useMemo(() => {
    const read = (id: string): number => readCellNumber(data, id, cyComputed);
    return {
      totalRevenue: read("M3"),
      totalCOGS: read("M4"),
      totalGrossProfit: read("M5"),
      totalOpex: read("M11"),
      totalNetProfit: read("M12"),
    };
  }, [data, cyComputed]);

  const fmt = (n: number) =>
    "NT$" + Math.round(n).toLocaleString("zh-TW");

  return (
    <div>
      <div
        className="summary-row"
        style={{ gridTemplateColumns: "repeat(5, minmax(0, 1fr))" }}
      >
        <div className="summary-card">
          <div className="label">年度總收入</div>
          <div className="value">{fmt(summary.totalRevenue)}</div>
        </div>
        <div className="summary-card">
          <div className="label">年度營業成本</div>
          <div className="value">{fmt(summary.totalCOGS)}</div>
        </div>
        <div className="summary-card">
          <div className="label">年度毛利</div>
          <div className="value">{fmt(summary.totalGrossProfit)}</div>
        </div>
        <div className="summary-card">
          <div className="label">年度營業費用</div>
          <div className="value">{fmt(summary.totalOpex)}</div>
        </div>
        <div className="summary-card">
          <div className="label">年度營業淨利</div>
          <div
            className="value"
            style={{
              color: summary.totalNetProfit >= 0 ? "#059669" : "#dc2626",
            }}
          >
            {fmt(summary.totalNetProfit)}
          </div>
        </div>
      </div>

      {/* 控制列 */}
      <div className="budget-controls">
        <div className="budget-controls-group">
          <label>
            去年對照：
            <select
              value={lyView}
              onChange={(e) => setLyView(e.target.value as LyView)}
            >
              <option value="full">顯示整張 LY</option>
              <option value="row">只顯示本列</option>
              <option value="hidden">隱藏</option>
            </select>
          </label>
          <label>
            Δ% 對照：
            <select
              value={deltaView}
              onChange={(e) => setDeltaView(e.target.value as DeltaView)}
            >
              <option value="full">顯示整張</option>
              <option value="row">只顯示本列</option>
              <option value="hidden">隱藏</option>
            </select>
          </label>
        </div>
        <div className="budget-controls-group">
          <button
            className="btn btn-secondary"
            onClick={handleCopyAllLyToCy}
            title="把整張去年預算覆寫到今年"
          >
            ⇥ 複製整張 LY→CY
          </button>
          <button
            className="btn btn-secondary"
            onClick={handleCopyRowLyToCy}
            title={`把去年的「${ROW_LABELS[activeRow]}」複製到今年同一列 (可 Ctrl+Z 還原)`}
          >
            ⇥ 複製本列 LY→CY
          </button>
          <button className="btn" onClick={handleExportCSV}>
            匯出 CSV
          </button>
          <button className="btn btn-secondary" onClick={handleReset}>
            重設
          </button>
        </div>
      </div>

      {/* LY 整張對照表 */}
      {lyView === "full" && (
        <div className="ly-section">
          <div className="section-label">
            <span className="ly-badge">LY</span>
            去年預算 · 唯讀 · 當前 active：
            <span style={{ color: "#b45309", marginLeft: 4 }}>
              {ROW_LABELS[activeRow]} / {MONTH_LABELS[activeCol]}
            </span>
          </div>
          <div className="pivot-card" style={{ padding: 0, overflow: "hidden" }}>
            <ExcelGrid
              rows={ROWS}
              cols={COLS}
              data={lyData}
              rowHeaders={ROW_LABELS}
              columnHeaders={MONTH_LABELS}
              columnWidths={COL_WIDTHS}
              defaultRowHeight={26}
              showFormulaBar={false}
              readOnly
              highlightRow={activeRow}
              highlightCol={activeCol}
              viewportRef={lyViewportRef}
              extraContextMenuItems={fullGridExtraMenu}
              height={ROWS * 26 + 46}
            />
          </div>
        </div>
      )}

      {/* LY 單列 (同 ExcelGrid 格式，捲動會跟 CY 同步) */}
      {lyView === "row" && (
        <div className="ly-section">
          <div className="section-label">
            <span className="ly-badge">LY</span>
            去年 · {ROW_LABELS[activeRow]} (單列對照)
          </div>
          <div className="pivot-card" style={{ padding: 0, overflow: "hidden" }}>
            <ExcelGrid
              rows={1}
              cols={COLS}
              data={lyRowGridData}
              rowHeaders={[ROW_LABELS[activeRow]]}
              columnHeaders={MONTH_LABELS}
              columnWidths={COL_WIDTHS}
              defaultRowHeight={28}
              showFormulaBar={false}
              showCoordHeaders={false}
              readOnly
              highlightCol={activeCol}
              viewportRef={lyViewportRef}
              extraContextMenuItems={rowGridExtraMenu}
              className="budget-strip-grid"
            />
          </div>
        </div>
      )}

      {/* Δ% 整張 */}
      {deltaView === "full" && (
        <div className="cy-section">
          <div className="section-label">
            <span className="delta-badge">Δ%</span>
            整張差異 · 今年 vs 去年 · 當前 active：
            <span style={{ color: "#065f46", marginLeft: 4 }}>
              {ROW_LABELS[activeRow]} / {MONTH_LABELS[activeCol]}
            </span>
          </div>
          <div className="pivot-card" style={{ padding: 0, overflow: "hidden" }}>
            <ExcelGrid
              rows={ROWS}
              cols={COLS}
              data={deltaFullGridData}
              rowHeaders={ROW_LABELS}
              columnHeaders={MONTH_LABELS}
              columnWidths={COL_WIDTHS}
              defaultRowHeight={26}
              showFormulaBar={false}
              readOnly
              highlightRow={activeRow}
              highlightCol={activeCol}
              viewportRef={deltaViewportRef}
              cellClassName={deltaCellClass}
              extraContextMenuItems={fullGridExtraMenu}
              className="budget-strip-grid"
              height={ROWS * 26 + 46}
            />
          </div>
        </div>
      )}

      {/* Δ% 單列 */}
      {deltaView === "row" && (
        <div className="cy-section">
          <div className="section-label">
            <span className="delta-badge">Δ%</span>
            {ROW_LABELS[activeRow]} · 今年 vs 去年 (單列)
          </div>
          <div className="pivot-card" style={{ padding: 0, overflow: "hidden" }}>
            <ExcelGrid
              rows={1}
              cols={COLS}
              data={deltaGridData}
              rowHeaders={["Δ% vs 去年"]}
              columnHeaders={MONTH_LABELS}
              columnWidths={COL_WIDTHS}
              defaultRowHeight={28}
              showFormulaBar={false}
              showCoordHeaders={false}
              readOnly
              highlightCol={activeCol}
              viewportRef={deltaViewportRef}
              cellClassName={deltaCellClass}
              extraContextMenuItems={rowGridExtraMenu}
              className="budget-strip-grid"
            />
          </div>
        </div>
      )}

      {/* CY 編輯表 */}
      <div className="cy-section">
        <div className="section-label">
          <span className="cy-badge">CY</span>
          今年預算 · 編輯中
        </div>
        <div className="pivot-card" style={{ padding: 0, overflow: "hidden" }}>
          <ExcelGrid
            ref={cyGridRef}
            rows={ROWS}
            cols={COLS}
            data={data}
            onChange={setData}
            onSelectionChange={(_sel, active) => {
              setActiveRow(active.row);
              setActiveCol(active.col);
            }}
            viewportRef={cyViewportRef}
            rowHeaders={ROW_LABELS}
            columnHeaders={MONTH_LABELS}
            columnWidths={COL_WIDTHS}
            defaultRowHeight={32}
            height={ROWS * 32 + 80}
          />
        </div>
      </div>
    </div>
  );
}
