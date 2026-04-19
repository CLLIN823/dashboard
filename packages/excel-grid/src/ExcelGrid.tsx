"use client";

import * as React from "react";
import {
  forwardRef,
  useCallback,
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";

// SSR 安全：在瀏覽器用 useLayoutEffect (同步測量避免 flash)，server side 退回 useEffect
const useIsoLayoutEffect =
  typeof window !== "undefined" ? useLayoutEffect : useEffect;
import {
  colIndexToLetter,
  colLetterToIndex,
  coordToId,
  idToCoord,
  isInRange,
  normalizeRange,
  rangeCoords,
} from "./utils";
import { evaluateAll } from "./formula";
import type {
  CellCoord,
  CellRange,
  ComputedMap,
  ContextMenuItem,
  ExcelGridHandle,
  ExcelGridProps,
  GridData,
} from "./types";

type EditingState = {
  row: number;
  col: number;
  value: string;
  mode: "edit" | "replace";
};

type CopyState = {
  range: CellRange;
  cells: (string | undefined)[][];
};

type HistoryEntry = {
  data: GridData;
  anchor: CellCoord;
  active: CellCoord;
};

const HISTORY_LIMIT = 100;

type BatchOpKind =
  | "multiply"
  | "divide"
  | "add"
  | "subtract"
  | "percentAdd"
  | "percentSub"
  | "roundTo"
  | "replace";

type ContextMenuState = {
  x: number;
  y: number;
  coord: CellCoord; // 右鍵當下的 cell 座標 (傳給外部 extra items)
};

type BatchDialogState = {
  op: BatchOpKind;
  value: string;
};

const BATCH_OP_LABELS: Record<BatchOpKind, string> = {
  multiply: "× 乘以",
  divide: "÷ 除以",
  add: "+ 加上",
  subtract: "− 減去",
  percentAdd: "+ N%  加百分比",
  percentSub: "− N%  減百分比",
  roundTo: "四捨五入到 N 的倍數",
  replace: "取代為 N",
};

/**
 * Excel-like editable grid.
 *
 * 鍵盤：
 *   Arrow: 移動
 *   Shift+Arrow: 擴大選取範圍
 *   Tab / Shift+Tab: 右 / 左
 *   Enter / F2: 進入編輯
 *   Shift+Enter: 編輯後往上
 *   Escape: 取消編輯 / 清除複製標記
 *   Delete / Backspace: 清除選取範圍
 *   Ctrl+C / Ctrl+V / Ctrl+X: 複製 / 貼上 / 剪下
 *   Ctrl+A: 全選
 *   Ctrl+Z / Ctrl+Y (或 Ctrl+Shift+Z): 復原 / 取消復原
 *   直接打字: 覆寫並進入編輯
 */
export const ExcelGrid = forwardRef<ExcelGridHandle, ExcelGridProps>(
  function ExcelGrid(props, ref) {
  const {
    rows,
    cols,
    data: controlledData,
    defaultData,
    onChange,
    columnHeaders,
    rowHeaders,
    columnWidths,
    defaultColWidth = 110,
    defaultRowHeight = 28,
    showFormulaBar = true,
    showCoordHeaders: showCoordProp,
    readOnly = false,
    height,
    onSelectionChange,
    highlightRow,
    highlightCol,
    viewportRef,
    cellClassName,
    className,
    onCellDoubleClick: onCellDoubleClickProp,
    extraContextMenuItems,
  } = props;

  // keep latest callback in a ref so we don't thrash effects
  const onSelectionChangeRef = useRef(onSelectionChange);
  useEffect(() => {
    onSelectionChangeRef.current = onSelectionChange;
  });

  // 把內部 containerRef 和外部 viewportRef 合併成一個 callback ref
  const mergedViewportRef = useMemo(() => {
    return (el: HTMLDivElement | null) => {
      containerRef.current = el;
      if (!viewportRef) return;
      if (typeof viewportRef === "function") {
        viewportRef(el);
      } else {
        (viewportRef as React.MutableRefObject<HTMLDivElement | null>).current = el;
      }
    };
  }, [viewportRef]);

  const hasCustomCol = !!columnHeaders && columnHeaders.length === cols;
  const hasCustomRow = !!rowHeaders && rowHeaders.length === rows;

  // 是否要在自訂 header 旁同時顯示 A/B/C、1/2/3 座標
  // 省略時：有自訂 header 的維度預設顯示座標
  const [showCoord, setShowCoord] = useState<boolean>(
    showCoordProp !== undefined ? showCoordProp : hasCustomCol || hasCustomRow
  );
  // 若外部 prop 改變，同步內部狀態
  useEffect(() => {
    if (showCoordProp !== undefined) setShowCoord(showCoordProp);
  }, [showCoordProp]);

  // --- Data (受控 / 非受控) -----------------------------------------------
  const [uncontrolledData, setUncontrolledData] = useState<GridData>(
    defaultData ?? {}
  );
  const isControlled = controlledData !== undefined;
  const data: GridData = isControlled ? (controlledData as GridData) : uncontrolledData;

  // dataRef 讓 async callbacks 能讀到最新值
  const dataRef = useRef(data);
  useEffect(() => {
    dataRef.current = data;
  }, [data]);

  const setData = useCallback(
    (next: GridData | ((prev: GridData) => GridData)) => {
      if (isControlled) {
        const resolved =
          typeof next === "function"
            ? (next as (p: GridData) => GridData)(dataRef.current)
            : next;
        onChange?.(resolved);
      } else {
        setUncontrolledData((prev) => {
          const resolved =
            typeof next === "function"
              ? (next as (p: GridData) => GridData)(prev)
              : next;
          onChange?.(resolved);
          return resolved;
        });
      }
    },
    [isControlled, onChange]
  );

  // --- Computed formulas ---------------------------------------------------
  const computed = useMemo<ComputedMap>(() => evaluateAll(data), [data]);

  // --- Selection state ----------------------------------------------------
  const [anchor, setAnchor] = useState<CellCoord>({ row: 0, col: 0 });
  const [active, setActive] = useState<CellCoord>({ row: 0, col: 0 });
  const selection: CellRange = useMemo(
    () => normalizeRange(anchor, active),
    [anchor, active]
  );

  // 當 selection 變化通知外部 (如 BudgetEditor 要跟著 active row 顯示 LY 對照)
  useEffect(() => {
    onSelectionChangeRef.current?.(selection, active);
  }, [selection, active]);

  // --- Editing state ------------------------------------------------------
  const [editing, setEditing] = useState<EditingState | null>(null);

  // --- Copy state ---------------------------------------------------------
  const [copyState, setCopyState] = useState<CopyState | null>(null);

  // --- Context menu & batch dialog ---------------------------------------
  const [contextMenu, setContextMenu] = useState<ContextMenuState | null>(null);
  const [batchDialog, setBatchDialog] = useState<BatchDialogState | null>(null);
  // Menu 實際顯示位置 (自動邊界偵測後的座標)；key 用來辨識屬於哪次開啟
  const menuRef = useRef<HTMLDivElement | null>(null);
  const [menuPos, setMenuPos] = useState<
    { x: number; y: number; key: ContextMenuState } | null
  >(null);

  useIsoLayoutEffect(() => {
    if (!contextMenu) {
      if (menuPos !== null) setMenuPos(null);
      return;
    }
    const el = menuRef.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const MARGIN = 8;

    let x = contextMenu.x;
    let y = contextMenu.y;

    // 超出右緣 → 翻到滑鼠左側；若仍不夠就靠右邊界
    if (x + rect.width > vw - MARGIN) {
      const flipped = contextMenu.x - rect.width;
      x =
        flipped >= MARGIN
          ? flipped
          : Math.max(MARGIN, vw - rect.width - MARGIN);
    }
    // 超出下緣 → 翻到滑鼠上方；若仍不夠就靠下邊界
    if (y + rect.height > vh - MARGIN) {
      const flipped = contextMenu.y - rect.height;
      y =
        flipped >= MARGIN
          ? flipped
          : Math.max(MARGIN, vh - rect.height - MARGIN);
    }

    setMenuPos({ x, y, key: contextMenu });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [contextMenu]);

  // --- Fill handle state --------------------------------------------------
  const [fillRange, setFillRange] = useState<CellRange | null>(null);
  const isFillingRef = useRef(false);
  const selectionRef = useRef(selection);
  useEffect(() => {
    selectionRef.current = selection;
  }, [selection]);

  // --- History (undo / redo) ----------------------------------------------
  const undoStackRef = useRef<HistoryEntry[]>([]);
  const redoStackRef = useRef<HistoryEntry[]>([]);
  const [, setHistoryTick] = useState(0);
  // 避免 formula bar 的 Enter 先寫入後，隨之 blur 又寫一筆造成兩筆 history
  const formulaBarCommittingRef = useRef(false);

  function recordHistory() {
    const snap: HistoryEntry = {
      data: dataRef.current,
      anchor,
      active,
    };
    const u = [...undoStackRef.current, snap];
    undoStackRef.current =
      u.length > HISTORY_LIMIT ? u.slice(-HISTORY_LIMIT) : u;
    redoStackRef.current = [];
    setHistoryTick((t) => t + 1);
  }

  function undo() {
    const u = undoStackRef.current;
    if (u.length === 0) return;
    const last = u[u.length - 1];
    const current: HistoryEntry = {
      data: dataRef.current,
      anchor,
      active,
    };
    undoStackRef.current = u.slice(0, -1);
    redoStackRef.current = [...redoStackRef.current, current];
    setData(last.data);
    setAnchor(last.anchor);
    setActive(last.active);
    setEditing(null);
    setCopyState(null);
    setFillRange(null);
    setHistoryTick((t) => t + 1);
    requestAnimationFrame(() => containerRef.current?.focus());
  }

  function redo() {
    const r = redoStackRef.current;
    if (r.length === 0) return;
    const last = r[r.length - 1];
    const current: HistoryEntry = {
      data: dataRef.current,
      anchor,
      active,
    };
    redoStackRef.current = r.slice(0, -1);
    undoStackRef.current = [...undoStackRef.current, current];
    setData(last.data);
    setAnchor(last.anchor);
    setActive(last.active);
    setEditing(null);
    setCopyState(null);
    setFillRange(null);
    setHistoryTick((t) => t + 1);
    requestAnimationFrame(() => containerRef.current?.focus());
  }

  const canUndo = undoStackRef.current.length > 0;
  const canRedo = redoStackRef.current.length > 0;

  // --- Refs ---------------------------------------------------------------
  const containerRef = useRef<HTMLDivElement | null>(null);
  const editorRef = useRef<HTMLInputElement | null>(null);

  // Initial focus
  useEffect(() => {
    containerRef.current?.focus();
  }, []);

  // Focus / select in editor
  useEffect(() => {
    if (!editing || !editorRef.current) return;
    editorRef.current.focus();
    if (editing.mode === "edit") {
      editorRef.current.select();
    } else {
      const n = editorRef.current.value.length;
      editorRef.current.setSelectionRange(n, n);
    }
  }, [editing?.row, editing?.col, editing?.mode]);

  // --- Helpers ------------------------------------------------------------
  const clamp = (v: number, lo: number, hi: number) =>
    Math.max(lo, Math.min(hi, v));

  const displayValue = useCallback(
    (
      coord: CellCoord
    ): { text: string; numeric: boolean; error: boolean } => {
      const id = coordToId(coord);
      const raw = data[id]?.raw ?? "";
      if (raw === "") return { text: "", numeric: false, error: false };
      if (raw.startsWith("=")) {
        const c = computed.get(id);
        if (!c) return { text: "", numeric: false, error: false };
        if (c.error)
          return { text: String(c.value), numeric: false, error: true };
        if (typeof c.value === "number") {
          return { text: formatNumber(c.value), numeric: true, error: false };
        }
        return { text: String(c.value), numeric: false, error: false };
      }
      const n = Number(raw);
      if (Number.isFinite(n) && raw.trim() !== "") {
        return { text: formatNumber(n), numeric: true, error: false };
      }
      return { text: raw, numeric: false, error: false };
    },
    [data, computed]
  );

  // --- Edit actions -------------------------------------------------------
  function startEdit(
    coord: CellCoord = active,
    initialValue?: string,
    mode: "edit" | "replace" = "edit"
  ) {
    if (readOnly) return;
    const id = coordToId(coord);
    const currentRaw = data[id]?.raw ?? "";
    setEditing({
      row: coord.row,
      col: coord.col,
      value: initialValue ?? currentRaw,
      mode,
    });
  }

  function commitEdit(move: "none" | "down" | "up" | "left" | "right") {
    if (!editing) return;
    const id = coordToId({ row: editing.row, col: editing.col });
    const oldRaw = dataRef.current[id]?.raw ?? "";
    if (editing.value !== oldRaw) {
      recordHistory();
      setData((curr) => {
        const next = { ...curr };
        if (editing.value === "") {
          delete next[id];
        } else {
          next[id] = { raw: editing.value };
        }
        return next;
      });
    }
    setEditing(null);
    if (move !== "none") moveActiveBy(move);
    // Refocus container
    requestAnimationFrame(() => containerRef.current?.focus());
  }

  function cancelEdit() {
    setEditing(null);
    requestAnimationFrame(() => containerRef.current?.focus());
  }

  function moveActiveBy(dir: "up" | "down" | "left" | "right") {
    setActive((a) => {
      let r = a.row,
        c = a.col;
      if (dir === "up") r = clamp(r - 1, 0, rows - 1);
      else if (dir === "down") r = clamp(r + 1, 0, rows - 1);
      else if (dir === "left") c = clamp(c - 1, 0, cols - 1);
      else if (dir === "right") c = clamp(c + 1, 0, cols - 1);
      setAnchor({ row: r, col: c });
      return { row: r, col: c };
    });
  }

  // --- Copy / Paste -------------------------------------------------------
  function doCopy(cut: boolean) {
    const range = selection;
    const cells: (string | undefined)[][] = [];
    for (let r = range.start.row; r <= range.end.row; r++) {
      const row: (string | undefined)[] = [];
      for (let c = range.start.col; c <= range.end.col; c++) {
        row.push(data[coordToId({ row: r, col: c })]?.raw);
      }
      cells.push(row);
    }
    setCopyState({ range, cells });
    if (cut && !readOnly) {
      recordHistory();
      setData((curr) => {
        const next = { ...curr };
        for (const coord of rangeCoords(range)) delete next[coordToId(coord)];
        return next;
      });
    }
    // Write to system clipboard as TSV (bonus)
    try {
      const tsv = cells
        .map((row) => row.map((v) => (v ?? "").replace(/\t|\n/g, " ")).join("\t"))
        .join("\n");
      navigator.clipboard?.writeText(tsv).catch(() => {});
    } catch {
      /* ignore */
    }
  }

  function doPaste() {
    if (!copyState || readOnly) return;
    const dRow = active.row - copyState.range.start.row;
    const dCol = active.col - copyState.range.start.col;
    recordHistory();
    setData((curr) => {
      const next = { ...curr };
      for (let i = 0; i < copyState.cells.length; i++) {
        for (let j = 0; j < copyState.cells[i].length; j++) {
          const srcRaw = copyState.cells[i][j];
          const destR = active.row + i;
          const destC = active.col + j;
          if (destR < 0 || destR >= rows || destC < 0 || destC >= cols) continue;
          const destId = coordToId({ row: destR, col: destC });
          if (srcRaw === undefined || srcRaw === "") {
            delete next[destId];
            continue;
          }
          let adjusted = srcRaw;
          if (srcRaw.startsWith("=")) {
            adjusted = shiftFormulaRefs(srcRaw, dRow, dCol);
          }
          next[destId] = { raw: adjusted };
        }
      }
      return next;
    });
  }

  // --- Fill handle --------------------------------------------------------
  function startFill(e: React.MouseEvent) {
    if (readOnly) return;
    e.preventDefault();
    e.stopPropagation();
    isFillingRef.current = true;
    const startSel = selectionRef.current;
    let currentFill: CellRange | null = null;

    const onMove = (ev: MouseEvent) => {
      const el = document.elementFromPoint(ev.clientX, ev.clientY);
      const cellEl = (el as HTMLElement | null)?.closest(
        ".eg-cell"
      ) as HTMLElement | null;
      const id = cellEl?.getAttribute("data-cell-id");
      if (!cellEl || !id) return;
      const coord = idToCoord(id);
      if (!coord) return;

      // 游標超出 selection 的垂直或水平距離 (取較大方向作為 fill 軸向)
      const vExt =
        coord.row < startSel.start.row
          ? startSel.start.row - coord.row
          : coord.row > startSel.end.row
          ? coord.row - startSel.end.row
          : 0;
      const hExt =
        coord.col < startSel.start.col
          ? startSel.start.col - coord.col
          : coord.col > startSel.end.col
          ? coord.col - startSel.end.col
          : 0;

      if (vExt === 0 && hExt === 0) {
        currentFill = null;
      } else if (vExt >= hExt) {
        // 垂直 fill
        if (coord.row > startSel.end.row) {
          currentFill = {
            start: { row: startSel.end.row + 1, col: startSel.start.col },
            end: { row: coord.row, col: startSel.end.col },
          };
        } else {
          currentFill = {
            start: { row: coord.row, col: startSel.start.col },
            end: { row: startSel.start.row - 1, col: startSel.end.col },
          };
        }
      } else {
        // 水平 fill
        if (coord.col > startSel.end.col) {
          currentFill = {
            start: { row: startSel.start.row, col: startSel.end.col + 1 },
            end: { row: startSel.end.row, col: coord.col },
          };
        } else {
          currentFill = {
            start: { row: startSel.start.row, col: coord.col },
            end: { row: startSel.end.row, col: startSel.start.col - 1 },
          };
        }
      }
      setFillRange(currentFill);
    };

    const onUp = () => {
      document.removeEventListener("mousemove", onMove);
      document.removeEventListener("mouseup", onUp);
      isFillingRef.current = false;
      if (currentFill) {
        applyFill(startSel, currentFill);
      }
      setFillRange(null);
    };

    document.addEventListener("mousemove", onMove);
    document.addEventListener("mouseup", onUp);
  }

  /**
   * 把 source 的值「延伸」到 fill 範圍。
   * - 若 source 是單列/單行且全為數字且 ≥ 2 格，偵測等差數列並延續
   * - 否則以 source pattern 循環填入 (公式 refs 自動位移)
   * 填入後將 selection 擴充為 source ∪ fill
   */
  function applyFill(source: CellRange, fill: CellRange) {
    const src = dataRef.current;
    const srcRows = source.end.row - source.start.row + 1;
    const srcCols = source.end.col - source.start.col + 1;

    const isDown = fill.start.row > source.end.row;
    const isUp = fill.end.row < source.start.row;
    const isRight = fill.start.col > source.end.col;
    // const isLeft = fill.end.col < source.start.col;

    const readSrc = (r: number, c: number): string | undefined => {
      return src[coordToId({ row: source.start.row + r, col: source.start.col + c })]?.raw;
    };

    recordHistory();
    setData((curr) => {
      const next = { ...curr };

      const fillAt = (targetR: number, targetC: number, srcR: number, srcC: number) => {
        const targetId = coordToId({ row: targetR, col: targetC });
        const srcRaw = readSrc(srcR, srcC);
        if (srcRaw === undefined || srcRaw === "") {
          delete next[targetId];
          return;
        }
        if (srcRaw.startsWith("=")) {
          const dRow = targetR - (source.start.row + srcR);
          const dCol = targetC - (source.start.col + srcC);
          next[targetId] = { raw: shiftFormulaRefs(srcRaw, dRow, dCol) };
        } else {
          next[targetId] = { raw: srcRaw };
        }
      };

      if (isDown || isUp) {
        // 對 source 的每一欄做垂直 fill
        for (let c = 0; c < srcCols; c++) {
          const colVals: (string | undefined)[] = [];
          for (let r = 0; r < srcRows; r++) colVals.push(readSrc(r, c));
          const arith = detectArith(colVals);

          const fillLen = fill.end.row - fill.start.row + 1;
          for (let i = 0; i < fillLen; i++) {
            const targetR = isDown ? fill.start.row + i : fill.end.row - i;
            const targetC = source.start.col + c;
            const targetId = coordToId({ row: targetR, col: targetC });

            if (arith) {
              // 延續等差數列
              const pos = isDown ? srcRows + i : -1 - i;
              const value = arith.start + arith.step * pos;
              next[targetId] = { raw: formatFilledNumber(value) };
            } else {
              const srcIdx = isDown
                ? i % srcRows
                : srcRows - 1 - (i % srcRows);
              fillAt(targetR, targetC, srcIdx, c);
            }
          }
        }
      } else if (isRight /* || isLeft */) {
        // 對 source 的每一列做水平 fill
        for (let r = 0; r < srcRows; r++) {
          const rowVals: (string | undefined)[] = [];
          for (let c = 0; c < srcCols; c++) rowVals.push(readSrc(r, c));
          const arith = detectArith(rowVals);

          const fillLen = fill.end.col - fill.start.col + 1;
          for (let i = 0; i < fillLen; i++) {
            const targetC = isRight ? fill.start.col + i : fill.end.col - i;
            const targetR = source.start.row + r;
            const targetId = coordToId({ row: targetR, col: targetC });

            if (arith) {
              const pos = isRight ? srcCols + i : -1 - i;
              const value = arith.start + arith.step * pos;
              next[targetId] = { raw: formatFilledNumber(value) };
            } else {
              const srcIdx = isRight
                ? i % srcCols
                : srcCols - 1 - (i % srcCols);
              fillAt(targetR, targetC, r, srcIdx);
            }
          }
        }
      } else {
        // 左側 fill
        for (let r = 0; r < srcRows; r++) {
          const rowVals: (string | undefined)[] = [];
          for (let c = 0; c < srcCols; c++) rowVals.push(readSrc(r, c));
          const arith = detectArith(rowVals);

          const fillLen = fill.end.col - fill.start.col + 1;
          for (let i = 0; i < fillLen; i++) {
            const targetC = fill.end.col - i;
            const targetR = source.start.row + r;
            const targetId = coordToId({ row: targetR, col: targetC });

            if (arith) {
              const pos = -1 - i;
              const value = arith.start + arith.step * pos;
              next[targetId] = { raw: formatFilledNumber(value) };
            } else {
              const srcIdx = srcCols - 1 - (i % srcCols);
              fillAt(targetR, targetC, r, srcIdx);
            }
          }
        }
      }

      return next;
    });

    // 擴充 selection 包含 fill 範圍
    const combinedStart = {
      row: Math.min(source.start.row, fill.start.row),
      col: Math.min(source.start.col, fill.start.col),
    };
    const combinedEnd = {
      row: Math.max(source.end.row, fill.end.row),
      col: Math.max(source.end.col, fill.end.col),
    };
    setAnchor(combinedStart);
    setActive(combinedEnd);
  }

  // --- Batch operation ----------------------------------------------------
  function applyBatchOp(op: BatchOpKind, value: number) {
    // 找出將要變動的 cell (數字 cell + 公式 cell；空白/非數字略過)
    const targets: string[] = [];
    for (const coord of rangeCoords(selection)) {
      const id = coordToId(coord);
      const raw = dataRef.current[id]?.raw;
      if (!raw) continue;
      if (raw.startsWith("=")) {
        targets.push(id);
      } else {
        const n = Number(raw);
        if (Number.isFinite(n)) targets.push(id);
      }
    }
    if (targets.length === 0) return;

    recordHistory();
    setData((curr) => {
      const next = { ...curr };
      for (const id of targets) {
        const raw = curr[id]?.raw ?? "";
        if (raw.startsWith("=")) {
          // Replace 直接覆寫；其他用 wrap 保留反應性
          if (op === "replace") {
            next[id] = { raw: formatFilledNumber(value) };
          } else {
            const inner = raw.slice(1);
            next[id] = { raw: "=" + wrapFormulaForOp(inner, op, value) };
          }
        } else {
          const n = Number(raw);
          if (!Number.isFinite(n)) continue;
          const result = applyOpToNumber(n, op, value);
          next[id] = { raw: formatFilledNumber(result) };
        }
      }
      return next;
    });
  }

  /** 計算 dialog 的預覽資料 */
  function computeBatchPreview(op: BatchOpKind, value: number) {
    const items: Array<{
      id: string;
      before: string;
      after: string;
      isFormula: boolean;
    }> = [];
    let total = 0;
    let formulaCount = 0;
    let skipped = 0;

    for (const coord of rangeCoords(selection)) {
      const id = coordToId(coord);
      const raw = data[id]?.raw;
      if (!raw) {
        skipped++;
        continue;
      }
      if (raw.startsWith("=")) {
        formulaCount++;
        total++;
        const c = computed.get(id);
        const beforeNum =
          c && !c.error && typeof c.value === "number" ? c.value : NaN;
        const afterNum = Number.isFinite(beforeNum)
          ? op === "replace"
            ? value
            : applyOpToNumber(beforeNum, op, value)
          : NaN;
        items.push({
          id,
          before: raw,
          after:
            op === "replace"
              ? formatFilledNumber(value)
              : "=" + wrapFormulaForOp(raw.slice(1), op, value),
          isFormula: true,
        });
      } else {
        const n = Number(raw);
        if (!Number.isFinite(n)) {
          skipped++;
          continue;
        }
        total++;
        const result = applyOpToNumber(n, op, value);
        items.push({
          id,
          before: formatNumber(n),
          after: formatNumber(result),
          isFormula: false,
        });
      }
    }
    return { items, total, formulaCount, skipped };
  }

  function openBatchDialog() {
    setContextMenu(null);
    setBatchDialog({ op: "multiply", value: "1" });
  }

  function handleCellContextMenu(e: React.MouseEvent, coord: CellCoord) {
    e.preventDefault();
    e.stopPropagation();
    if (editing) commitEdit("none");
    // 右鍵點在選取範圍外 → 把該格變成唯一選取
    if (!isInRange(coord, selection)) {
      setAnchor(coord);
      setActive(coord);
    }
    setContextMenu({ x: e.clientX, y: e.clientY, coord });
  }

  // 點擊外面或 Esc 關閉 menu / dialog
  useEffect(() => {
    if (!contextMenu && !batchDialog) return;
    const onDocMouseDown = (ev: MouseEvent) => {
      const target = ev.target as HTMLElement | null;
      if (target?.closest(".eg-context-menu")) return;
      if (target?.closest(".eg-dialog")) return;
      setContextMenu(null);
    };
    const onKey = (ev: KeyboardEvent) => {
      if (ev.key === "Escape") {
        setContextMenu(null);
        setBatchDialog(null);
      }
    };
    document.addEventListener("mousedown", onDocMouseDown);
    document.addEventListener("keydown", onKey);
    return () => {
      document.removeEventListener("mousedown", onDocMouseDown);
      document.removeEventListener("keydown", onKey);
    };
  }, [contextMenu, batchDialog]);

  // --- Imperative handle (對外命令 API) ----------------------------------
  useImperativeHandle(
    ref,
    () => {
      // 在「自己這張 grid 的 DOM 範圍內」找 cell — 避免撿到別張 grid 的同名 cell
      const findOwnCell = (id: string): HTMLElement | null => {
        return (
          (containerRef.current?.querySelector(
            `[data-cell-id="${id}"]`
          ) as HTMLElement | null) || null
        );
      };
      return {
        startEdit: (coord: CellCoord) => {
          setAnchor(coord);
          setActive(coord);
          if (readOnly) {
            requestAnimationFrame(() => {
              const cellEl = findOwnCell(coordToId(coord));
              cellEl?.scrollIntoView({ block: "nearest", inline: "nearest" });
              containerRef.current?.focus();
            });
            return;
          }
          const id = coordToId(coord);
          const currentRaw = dataRef.current[id]?.raw ?? "";
          setEditing({
            row: coord.row,
            col: coord.col,
            value: currentRaw,
            mode: "edit",
          });
          requestAnimationFrame(() => {
            const cellEl = findOwnCell(id);
            cellEl?.scrollIntoView({ block: "nearest", inline: "nearest" });
          });
        },
        focusCell: (coord: CellCoord) => {
          setAnchor(coord);
          setActive(coord);
          requestAnimationFrame(() => {
            const cellEl = findOwnCell(coordToId(coord));
            cellEl?.scrollIntoView({ block: "nearest", inline: "nearest" });
            containerRef.current?.focus();
          });
        },
      };
    },
    [readOnly]
  );

  // --- Keyboard (grid level) ---------------------------------------------
  function onGridKeyDown(e: React.KeyboardEvent<HTMLDivElement>) {
    if (editing) return; // editor has its own handler
    const k = e.key;
    const shift = e.shiftKey;
    const ctrl = e.ctrlKey || e.metaKey;

    if (ctrl && (k === "c" || k === "C")) {
      e.preventDefault();
      doCopy(false);
      return;
    }
    if (ctrl && (k === "x" || k === "X")) {
      e.preventDefault();
      doCopy(true);
      return;
    }
    if (ctrl && (k === "v" || k === "V")) {
      e.preventDefault();
      doPaste();
      return;
    }
    if (ctrl && (k === "a" || k === "A")) {
      e.preventDefault();
      setAnchor({ row: 0, col: 0 });
      setActive({ row: rows - 1, col: cols - 1 });
      return;
    }
    // Undo / Redo — Ctrl+Z, Ctrl+Y, Ctrl+Shift+Z
    if (ctrl && !shift && (k === "z" || k === "Z")) {
      e.preventDefault();
      undo();
      return;
    }
    if (ctrl && ((k === "y" || k === "Y") || (shift && (k === "z" || k === "Z")))) {
      e.preventDefault();
      redo();
      return;
    }

    const arrow = (dr: number, dc: number) => {
      e.preventDefault();
      if (shift) {
        setActive((a) => ({
          row: clamp(a.row + dr, 0, rows - 1),
          col: clamp(a.col + dc, 0, cols - 1),
        }));
      } else {
        setActive((a) => {
          const nc = {
            row: clamp(a.row + dr, 0, rows - 1),
            col: clamp(a.col + dc, 0, cols - 1),
          };
          setAnchor(nc);
          return nc;
        });
      }
    };

    switch (k) {
      case "ArrowUp":
        return arrow(-1, 0);
      case "ArrowDown":
        return arrow(1, 0);
      case "ArrowLeft":
        return arrow(0, -1);
      case "ArrowRight":
        return arrow(0, 1);
      case "Tab":
        e.preventDefault();
        moveActiveBy(shift ? "left" : "right");
        return;
      case "Enter":
        e.preventDefault();
        if (!readOnly) startEdit(active, undefined, "edit");
        return;
      case "F2":
        e.preventDefault();
        if (!readOnly) startEdit(active, undefined, "edit");
        return;
      case "Escape":
        e.preventDefault();
        setCopyState(null);
        return;
      case "Delete":
      case "Backspace":
        e.preventDefault();
        if (readOnly) return;
        // 只在有東西要刪時才記 history
        let hasAnyValue = false;
        for (const coord of rangeCoords(selection)) {
          if (dataRef.current[coordToId(coord)]?.raw) {
            hasAnyValue = true;
            break;
          }
        }
        if (hasAnyValue) {
          recordHistory();
          setData((curr) => {
            const next = { ...curr };
            for (const coord of rangeCoords(selection))
              delete next[coordToId(coord)];
            return next;
          });
        }
        return;
      case "Home":
        e.preventDefault();
        if (ctrl) {
          setAnchor({ row: 0, col: 0 });
          setActive({ row: 0, col: 0 });
        } else {
          setAnchor({ row: active.row, col: 0 });
          setActive({ row: active.row, col: 0 });
        }
        return;
      case "End":
        e.preventDefault();
        if (ctrl) {
          setAnchor({ row: rows - 1, col: cols - 1 });
          setActive({ row: rows - 1, col: cols - 1 });
        } else {
          setAnchor({ row: active.row, col: cols - 1 });
          setActive({ row: active.row, col: cols - 1 });
        }
        return;
    }

    // 直接打字 → 覆寫進入編輯
    if (!ctrl && !e.altKey && k.length === 1 && !readOnly) {
      e.preventDefault();
      startEdit(active, k, "replace");
    }
  }

  // --- Mouse --------------------------------------------------------------
  function onCellMouseDown(coord: CellCoord, e: React.MouseEvent) {
    if (editing) commitEdit("none");
    if (e.shiftKey) {
      setActive(coord);
    } else {
      setAnchor(coord);
      setActive(coord);
    }
    requestAnimationFrame(() => containerRef.current?.focus());
  }

  function onCellMouseEnter(coord: CellCoord, e: React.MouseEvent) {
    if (isFillingRef.current) return; // fill 拖曳中不要動 selection
    if (e.buttons === 1 && !editing) {
      setActive(coord);
    }
  }

  function handleCellDoubleClick(coord: CellCoord) {
    // 先讓外部有機會處理 (例如 LY 雙擊跳到 CY)
    const prevented = onCellDoubleClickProp?.(coord);
    if (prevented === true) return;
    if (readOnly) return;
    setAnchor(coord);
    setActive(coord);
    startEdit(coord, undefined, "edit");
  }

  // --- Headers ------------------------------------------------------------
  const colW = (i: number) =>
    (columnWidths && columnWidths[i]) || defaultColWidth;

  const activeId = coordToId(active);
  const activeRaw = data[activeId]?.raw ?? "";
  const rowHeaderWidth = hasCustomRow ? (showCoord ? 156 : 140) : 48;
  const colHeaderHeight =
    hasCustomCol && showCoord ? defaultRowHeight + 16 : defaultRowHeight;

  const renderColHeader = (i: number) => {
    const coord = colIndexToLetter(i);
    if (hasCustomCol && showCoord) {
      return (
        <div className="eg-header-stack">
          <span className="eg-header-primary">{columnHeaders![i]}</span>
          <span className="eg-header-coord">{coord}</span>
        </div>
      );
    }
    return hasCustomCol ? columnHeaders![i] : coord;
  };

  const renderRowHeader = (r: number) => {
    const coord = String(r + 1);
    if (hasCustomRow && showCoord) {
      return (
        <div className="eg-header-inline">
          <span className="eg-header-coord">{coord}</span>
          <span className="eg-header-primary">{rowHeaders![r]}</span>
        </div>
      );
    }
    return hasCustomRow ? rowHeaders![r] : coord;
  };

  return (
    <div
      className={`eg-root${className ? " " + className : ""}`}
      style={{ height }}
    >
      {showFormulaBar && (
        <div className="eg-formula-bar">
          <span className="eg-cell-ref">{activeId}</span>
          <button
            type="button"
            className="eg-icon-btn"
            onClick={undo}
            disabled={!canUndo || readOnly}
            title="復原 (Ctrl+Z)"
            aria-label="Undo"
          >
            ↶
          </button>
          <button
            type="button"
            className="eg-icon-btn"
            onClick={redo}
            disabled={!canRedo || readOnly}
            title="取消復原 (Ctrl+Y / Ctrl+Shift+Z)"
            aria-label="Redo"
          >
            ↷
          </button>
          <span className="eg-fx-label">fx</span>
          <input
            key={activeId /* remount on selection change */}
            defaultValue={activeRaw}
            readOnly={readOnly}
            onKeyDown={(e) => {
              if (e.key === "Enter") {
                e.preventDefault();
                const v = (e.currentTarget as HTMLInputElement).value;
                const current = dataRef.current[activeId]?.raw ?? "";
                if (v !== current) {
                  recordHistory();
                  setData((curr) => {
                    const next = { ...curr };
                    if (v === "") delete next[activeId];
                    else next[activeId] = { raw: v };
                    return next;
                  });
                }
                formulaBarCommittingRef.current = true;
                containerRef.current?.focus();
              } else if (e.key === "Escape") {
                (e.currentTarget as HTMLInputElement).value = activeRaw;
                formulaBarCommittingRef.current = true;
                containerRef.current?.focus();
              }
            }}
            onBlur={(e) => {
              if (formulaBarCommittingRef.current) {
                formulaBarCommittingRef.current = false;
                return;
              }
              const v = e.currentTarget.value;
              const current = dataRef.current[activeId]?.raw ?? "";
              if (v === current) return;
              recordHistory();
              setData((curr) => {
                const next = { ...curr };
                if (v === "") delete next[activeId];
                else next[activeId] = { raw: v };
                return next;
              });
            }}
          />
          {(hasCustomCol || hasCustomRow) && (
            <label
              className="eg-coord-toggle"
              title="顯示 Excel 座標 (A/B/C 欄號、1/2/3 列號)"
            >
              <input
                type="checkbox"
                checked={showCoord}
                onChange={(e) => setShowCoord(e.target.checked)}
              />
              <span>A/1 座標</span>
            </label>
          )}
        </div>
      )}

      <div
        ref={mergedViewportRef}
        className="eg-viewport"
        tabIndex={0}
        onKeyDown={onGridKeyDown}
        style={{ outline: "none" }}
      >
        <table className="eg-table">
          <colgroup>
            <col style={{ width: rowHeaderWidth }} />
            {Array.from({ length: cols }, (_, i) => (
              <col key={i} style={{ width: colW(i) }} />
            ))}
          </colgroup>
          <thead>
            <tr>
              <th
                className="eg-corner"
                style={{ width: rowHeaderWidth, height: colHeaderHeight }}
              />
              {Array.from({ length: cols }, (_, i) => {
                const isActiveCol = active.col === i;
                const isHighlightCol = highlightCol === i;
                const cls = [
                  isActiveCol ? "eg-header-active" : "",
                  isHighlightCol ? "eg-col-highlight" : "",
                ]
                  .filter(Boolean)
                  .join(" ");
                return (
                  <th
                    key={i}
                    className={cls}
                    style={{ height: colHeaderHeight }}
                  >
                    {renderColHeader(i)}
                  </th>
                );
              })}
            </tr>
          </thead>
          <tbody>
            {Array.from({ length: rows }, (_, r) => (
              <tr key={r}>
                <th
                  className={`eg-row-header ${active.row === r ? "eg-header-active" : ""} ${highlightRow === r ? "eg-row-highlight" : ""}`}
                  style={{ width: rowHeaderWidth, height: defaultRowHeight }}
                >
                  {renderRowHeader(r)}
                </th>
                {Array.from({ length: cols }, (_, c) => {
                  const coord: CellCoord = { row: r, col: c };
                  const id = coordToId(coord);
                  const isActive =
                    active.row === r && active.col === c && !editing;
                  const inSel = isInRange(coord, selection);
                  const inCopy =
                    copyState && isInRange(coord, copyState.range);
                  const inFillPreview =
                    fillRange && isInRange(coord, fillRange);
                  const isHighlightRow = highlightRow === r;
                  const isHighlightCol = highlightCol === c;
                  const isFillHandleCorner =
                    !readOnly &&
                    !editing &&
                    !fillRange &&
                    selection.end.row === r &&
                    selection.end.col === c;
                  const isEditingThis =
                    !!editing && editing.row === r && editing.col === c;
                  const dv = displayValue(coord);
                  const extraCls = cellClassName?.(coord, data[id]?.raw);
                  const classes = [
                    "eg-cell",
                    dv.numeric ? "eg-num" : "",
                    isActive ? "eg-selected" : "",
                    !isActive && inSel ? "eg-in-range" : "",
                    inCopy ? "eg-copy-marked" : "",
                    inFillPreview ? "eg-fill-preview" : "",
                    isHighlightRow && !isActive && !inSel
                      ? "eg-row-highlight"
                      : "",
                    isHighlightCol && !isActive && !inSel
                      ? "eg-col-highlight"
                      : "",
                    dv.error ? "eg-error" : "",
                    extraCls || "",
                  ]
                    .filter(Boolean)
                    .join(" ");

                  return (
                    <td
                      key={c}
                      data-cell-id={id}
                      className={classes}
                      style={{ height: defaultRowHeight }}
                      onMouseDown={(e) => onCellMouseDown(coord, e)}
                      onMouseEnter={(e) => onCellMouseEnter(coord, e)}
                      onDoubleClick={() => handleCellDoubleClick(coord)}
                      onContextMenu={(e) => handleCellContextMenu(e, coord)}
                      title={dv.error ? dv.text : undefined}
                    >
                      {isEditingThis ? (
                        <input
                          ref={editorRef}
                          className="eg-cell-editor"
                          value={editing!.value}
                          onChange={(e) =>
                            setEditing((prev) =>
                              prev ? { ...prev, value: e.target.value } : prev
                            )
                          }
                          onKeyDown={(e) => {
                            const k = e.key;
                            if (k === "Enter") {
                              e.preventDefault();
                              e.stopPropagation();
                              commitEdit(e.shiftKey ? "up" : "down");
                            } else if (k === "Tab") {
                              e.preventDefault();
                              e.stopPropagation();
                              commitEdit(e.shiftKey ? "left" : "right");
                            } else if (k === "Escape") {
                              e.preventDefault();
                              e.stopPropagation();
                              cancelEdit();
                            }
                          }}
                          onBlur={() => {
                            // 只有在還在編輯且 focus 真的離開時才 commit
                            // (由 commitEdit 呼叫後 editing=null，不會再進來)
                            commitEdit("none");
                          }}
                          onMouseDown={(e) => e.stopPropagation()}
                          onDoubleClick={(e) => e.stopPropagation()}
                        />
                      ) : (
                        <>
                          {dv.text}
                          {isFillHandleCorner && (
                            <div
                              className="eg-fill-handle"
                              onMouseDown={startFill}
                              title="拖曳以延伸 (等差數列或複製)"
                            />
                          )}
                        </>
                      )}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <div className="eg-footer">
        <span>{selectionInfo(selection, data, computed)}</span>
        <span>
          方向鍵移動 · Enter/F2 編輯 · Ctrl+C/V 複製貼上 · 右下角拖曳延伸 · 右鍵批量運算 · Ctrl+Z/Y 復原
        </span>
      </div>

      {/* 右鍵選單 (自動邊界偵測，初次渲染 hidden 以便測量後再顯示) */}
      {contextMenu &&
        (() => {
          const posReady = menuPos && menuPos.key === contextMenu;
          return (
            <div
              ref={menuRef}
              className="eg-context-menu"
              style={{
                left: posReady ? menuPos!.x : contextMenu.x,
                top: posReady ? menuPos!.y : contextMenu.y,
                visibility: posReady ? "visible" : "hidden",
              }}
              onMouseDown={(e) => e.stopPropagation()}
            >
          {extraContextMenuItems && extraContextMenuItems.length > 0 && (
            <>
              {extraContextMenuItems.map((item, idx) => (
                <button
                  key={`extra-${idx}`}
                  className="eg-cm-item"
                  disabled={item.disabled}
                  onClick={() => {
                    item.onClick(contextMenu.coord);
                    setContextMenu(null);
                  }}
                >
                  <span>{item.label}</span>
                  {item.shortcut && (
                    <span className="eg-cm-shortcut">{item.shortcut}</span>
                  )}
                </button>
              ))}
              <div className="eg-cm-sep" />
            </>
          )}
          <button
            className="eg-cm-item"
            onClick={() => {
              doCopy(true);
              setContextMenu(null);
            }}
            disabled={readOnly}
          >
            <span>剪下</span>
            <span className="eg-cm-shortcut">Ctrl+X</span>
          </button>
          <button
            className="eg-cm-item"
            onClick={() => {
              doCopy(false);
              setContextMenu(null);
            }}
          >
            <span>複製</span>
            <span className="eg-cm-shortcut">Ctrl+C</span>
          </button>
          <button
            className="eg-cm-item"
            onClick={() => {
              doPaste();
              setContextMenu(null);
            }}
            disabled={readOnly || !copyState}
          >
            <span>貼上</span>
            <span className="eg-cm-shortcut">Ctrl+V</span>
          </button>
          <div className="eg-cm-sep" />
          <button
            className="eg-cm-item"
            onClick={() => {
              let hasAnyValue = false;
              for (const coord of rangeCoords(selection)) {
                if (dataRef.current[coordToId(coord)]?.raw) {
                  hasAnyValue = true;
                  break;
                }
              }
              if (hasAnyValue) {
                recordHistory();
                setData((curr) => {
                  const n = { ...curr };
                  for (const coord of rangeCoords(selection))
                    delete n[coordToId(coord)];
                  return n;
                });
              }
              setContextMenu(null);
            }}
            disabled={readOnly}
          >
            <span>清除內容</span>
            <span className="eg-cm-shortcut">Delete</span>
          </button>
          <div className="eg-cm-sep" />
          <div className="eg-cm-section-label">批量運算</div>
          <button
            className="eg-cm-item"
            onClick={() => {
              applyBatchOp("multiply", 1.1);
              setContextMenu(null);
            }}
            disabled={readOnly}
          >
            × 1.1 <span className="eg-cm-hint">(+10%)</span>
          </button>
          <button
            className="eg-cm-item"
            onClick={() => {
              applyBatchOp("multiply", 1.2);
              setContextMenu(null);
            }}
            disabled={readOnly}
          >
            × 1.2 <span className="eg-cm-hint">(+20%)</span>
          </button>
          <button
            className="eg-cm-item"
            onClick={() => {
              applyBatchOp("multiply", 0.9);
              setContextMenu(null);
            }}
            disabled={readOnly}
          >
            × 0.9 <span className="eg-cm-hint">(−10%)</span>
          </button>
          <button
            className="eg-cm-item"
            onClick={() => {
              applyBatchOp("multiply", 0.8);
              setContextMenu(null);
            }}
            disabled={readOnly}
          >
            × 0.8 <span className="eg-cm-hint">(−20%)</span>
          </button>
          <button
            className="eg-cm-item"
            onClick={openBatchDialog}
            disabled={readOnly}
          >
            自訂運算...
          </button>
            </div>
          );
        })()}

      {/* 自訂批量運算 dialog */}
      {batchDialog && (
        <BatchDialog
          state={batchDialog}
          setState={setBatchDialog}
          selection={selection}
          computePreview={computeBatchPreview}
          onApply={(op, value) => {
            applyBatchOp(op, value);
            setBatchDialog(null);
          }}
          onCancel={() => setBatchDialog(null)}
        />
      )}
    </div>
  );
  }
);

/* ---------------- BatchDialog component ---------------- */

type BatchDialogProps = {
  state: BatchDialogState;
  setState: (s: BatchDialogState) => void;
  selection: CellRange;
  computePreview: (
    op: BatchOpKind,
    value: number
  ) => {
    items: Array<{
      id: string;
      before: string;
      after: string;
      isFormula: boolean;
    }>;
    total: number;
    formulaCount: number;
    skipped: number;
  };
  onApply: (op: BatchOpKind, value: number) => void;
  onCancel: () => void;
};

function BatchDialog({
  state,
  setState,
  selection,
  computePreview,
  onApply,
  onCancel,
}: BatchDialogProps) {
  const valueNum = parseFloat(state.value);
  const validationError = Number.isFinite(valueNum)
    ? validateBatchOp(state.op, valueNum)
    : "請輸入有效數字";
  const canApply = validationError === null;

  const preview = canApply
    ? computePreview(state.op, valueNum)
    : { items: [], total: 0, formulaCount: 0, skipped: 0 };

  const rangeStr =
    coordToId(selection.start) === coordToId(selection.end)
      ? coordToId(selection.start)
      : `${coordToId(selection.start)}:${coordToId(selection.end)}`;

  return (
    <div className="eg-dialog-overlay" onMouseDown={onCancel}>
      <div
        className="eg-dialog"
        onMouseDown={(e) => e.stopPropagation()}
        onKeyDown={(e) => {
          if (e.key === "Enter" && canApply) {
            e.preventDefault();
            onApply(state.op, valueNum);
          }
        }}
      >
        <div className="eg-dialog-header">批量運算</div>
        <div className="eg-dialog-body">
          <div className="eg-dialog-row">
            <span className="eg-dialog-label">選取範圍</span>
            <span className="eg-dialog-value">{rangeStr}</span>
          </div>

          <div className="eg-dialog-row">
            <span className="eg-dialog-label">運算</span>
            <select
              className="eg-dialog-input"
              value={state.op}
              onChange={(e) =>
                setState({ ...state, op: e.target.value as BatchOpKind })
              }
            >
              {(Object.keys(BATCH_OP_LABELS) as BatchOpKind[]).map((k) => (
                <option key={k} value={k}>
                  {BATCH_OP_LABELS[k]}
                </option>
              ))}
            </select>
          </div>

          <div className="eg-dialog-row">
            <span className="eg-dialog-label">數值</span>
            <input
              type="number"
              className="eg-dialog-input"
              value={state.value}
              autoFocus
              onChange={(e) => setState({ ...state, value: e.target.value })}
              step="any"
            />
          </div>

          <div className="eg-dialog-row">
            <span className="eg-dialog-label">快速</span>
            <div className="eg-dialog-presets">
              <button
                onClick={() =>
                  setState({ op: "percentAdd", value: "10" })
                }
              >
                +10%
              </button>
              <button
                onClick={() =>
                  setState({ op: "percentAdd", value: "20" })
                }
              >
                +20%
              </button>
              <button
                onClick={() =>
                  setState({ op: "percentSub", value: "10" })
                }
              >
                −10%
              </button>
              <button
                onClick={() =>
                  setState({ op: "percentSub", value: "20" })
                }
              >
                −20%
              </button>
              <button
                onClick={() => setState({ op: "roundTo", value: "1000" })}
              >
                取整到 1000
              </button>
            </div>
          </div>

          <div className="eg-dialog-preview">
            <div className="eg-dialog-label" style={{ marginBottom: 6 }}>
              預覽
            </div>
            {validationError ? (
              <div className="eg-dialog-error">{validationError}</div>
            ) : preview.total === 0 ? (
              <div className="eg-dialog-error">
                選取範圍內沒有數字或公式格子
              </div>
            ) : (
              <>
                <div className="eg-preview-list">
                  {preview.items.slice(0, 4).map((it) => (
                    <div
                      key={it.id}
                      className={`eg-preview-item ${it.isFormula ? "is-formula" : ""}`}
                    >
                      <span className="eg-preview-id">{it.id}</span>
                      <span className="eg-preview-before">{it.before}</span>
                      <span className="eg-preview-arrow">→</span>
                      <span className="eg-preview-after">{it.after}</span>
                    </div>
                  ))}
                  {preview.items.length > 4 && (
                    <div className="eg-preview-more">
                      ... 還有 {preview.items.length - 4} 格
                    </div>
                  )}
                </div>
                <div className="eg-preview-summary">
                  共 {preview.total} 格將更新
                  {preview.formulaCount > 0 &&
                    ` (${preview.formulaCount} 格公式會 wrap)`}
                  {preview.skipped > 0 && ` · ${preview.skipped} 格跳過`}
                </div>
              </>
            )}
          </div>
        </div>
        <div className="eg-dialog-footer">
          <button className="eg-dialog-btn" onClick={onCancel}>
            取消
          </button>
          <button
            className="eg-dialog-btn eg-dialog-btn-primary"
            onClick={() => onApply(state.op, valueNum)}
            disabled={!canApply || preview.total === 0}
          >
            套用
          </button>
        </div>
      </div>
    </div>
  );
}

/* ---------------- utilities ---------------- */

function formatNumber(n: number): string {
  if (!Number.isFinite(n)) return String(n);
  const rounded = Math.round(n * 1e4) / 1e4;
  return rounded.toLocaleString("en-US", { maximumFractionDigits: 4 });
}

function selectionInfo(
  range: CellRange,
  data: GridData,
  computed: ComputedMap
): string {
  const coords = rangeCoords(range);
  if (coords.length === 1) return coordToId(coords[0]);

  let sum = 0;
  let count = 0;
  for (const coord of coords) {
    const id = coordToId(coord);
    const raw = data[id]?.raw;
    if (!raw) continue;
    let n: number | undefined;
    if (raw.startsWith("=")) {
      const c = computed.get(id);
      if (c && !c.error && typeof c.value === "number") n = c.value;
    } else {
      const parsed = Number(raw);
      if (Number.isFinite(parsed) && raw.trim() !== "") n = parsed;
    }
    if (n !== undefined) {
      sum += n;
      count++;
    }
  }
  const rangeStr = `${coordToId(range.start)}:${coordToId(range.end)}`;
  if (count === 0) return rangeStr;
  return `${rangeStr}  ·  SUM=${formatNumber(sum)}  ·  COUNT=${count}  ·  AVG=${formatNumber(sum / count)}`;
}

/**
 * 若 values 是一串純數字（非公式）且 ≥ 2 格成等差，回傳 {start, step}；否則 null。
 */
function detectArith(
  values: (string | undefined)[]
): { start: number; step: number } | null {
  if (values.length < 2) return null;
  const nums: number[] = [];
  for (const v of values) {
    if (v === undefined || v === "" || v.startsWith("=")) return null;
    const n = Number(v);
    if (!Number.isFinite(n)) return null;
    nums.push(n);
  }
  const step = nums[1] - nums[0];
  for (let i = 2; i < nums.length; i++) {
    if (Math.abs(nums[i] - nums[i - 1] - step) > 1e-9) return null;
  }
  return { start: nums[0], step };
}

/** fill 時輸出數字的格式。避免 0.1+0.2 = 0.30000000000000004 之類浮點雜訊。 */
function formatFilledNumber(n: number): string {
  if (Number.isInteger(n)) return String(n);
  // 去掉多餘尾零，最多 10 位小數
  return parseFloat(n.toFixed(10)).toString();
}

/** 把公式內的每個 cell ref 位移 dRow/dCol。超界回傳 #REF!。 */
function shiftFormulaRefs(formula: string, dRow: number, dCol: number): string {
  return formula.replace(/([A-Z]+)([0-9]+)/g, (_m, letters, digits) => {
    const col = colLetterToIndex(letters as string);
    const row = parseInt(digits as string, 10) - 1;
    const nc = col + dCol;
    const nr = row + dRow;
    if (nc < 0 || nr < 0) return "#REF!";
    return colIndexToLetter(nc) + (nr + 1);
  });
}

/** 把一個數字 n 套用指定運算與值，回傳新數字 (不處理公式) */
function applyOpToNumber(n: number, op: BatchOpKind, v: number): number {
  switch (op) {
    case "multiply":
      return n * v;
    case "divide":
      return n / v;
    case "add":
      return n + v;
    case "subtract":
      return n - v;
    case "percentAdd":
      return n * (1 + v / 100);
    case "percentSub":
      return n * (1 - v / 100);
    case "roundTo":
      return Math.round(n / v) * v;
    case "replace":
      return v;
  }
}

/** 把公式字串 (不含 '=') 依運算包起來。保留原本 formula 反應性。 */
function wrapFormulaForOp(inner: string, op: BatchOpKind, v: number): string {
  switch (op) {
    case "multiply":
      return `(${inner})*${v}`;
    case "divide":
      return `(${inner})/${v}`;
    case "add":
      return `(${inner})+${v}`;
    case "subtract":
      return `(${inner})-${v}`;
    case "percentAdd":
      return `(${inner})*${1 + v / 100}`;
    case "percentSub":
      return `(${inner})*${1 - v / 100}`;
    case "roundTo":
      return `ROUND((${inner})/${v},0)*${v}`;
    case "replace":
      return String(v); // replace 時直接覆寫，不保留公式
  }
}

/** 驗證運算值是否合法 */
function validateBatchOp(op: BatchOpKind, value: number): string | null {
  if (!Number.isFinite(value)) return "請輸入有效數字";
  if (op === "divide" && value === 0) return "除數不能為 0";
  if (op === "roundTo" && value <= 0) return "四捨五入單位需 > 0";
  return null;
}

export default ExcelGrid;
