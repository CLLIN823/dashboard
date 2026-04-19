import type * as React from "react";

/**
 * 一個儲存格。raw 是使用者輸入的字串 (可能是 "=A1+B1"、"100"、"台北")。
 * 計算後的值由 formula engine 產出，不存在 Cell 結構本身。
 */
export interface Cell {
  raw: string;
}

/** key 是 A1 notation ("A1", "B3")；沒有值的格子可以不存在於物件中。 */
export type GridData = Record<string, Cell>;

export interface ComputedCell {
  /** 顯示值。數字為 number，文字或錯誤為 string。 */
  value: number | string;
  /** 若評估出錯（#REF!, #DIV/0!, #CIRC!, #SYNTAX!, #NAME?），error === value。 */
  error?: string;
}

export type ComputedMap = Map<string, ComputedCell>;

export interface CellCoord {
  row: number; // 0-based
  col: number; // 0-based
}

export interface CellRange {
  start: CellCoord;
  end: CellCoord;
}

export interface ExcelGridProps {
  /** 列數 (不含 header 列) */
  rows: number;
  /** 行數 (不含 row-number 行) */
  cols: number;
  /** 受控資料；若沒給會 fallback 成 uncontrolled */
  data?: GridData;
  defaultData?: GridData;
  onChange?: (data: GridData) => void;
  /** 自訂欄位標題，長度 = cols。不給就用 A, B, C, ... */
  columnHeaders?: string[];
  /** 自訂列標題，長度 = rows。不給就用 1, 2, 3, ... */
  rowHeaders?: string[];
  /** 每欄寬度 px，不給用 defaultColWidth */
  columnWidths?: number[];
  defaultColWidth?: number;
  /** 每列高度 px，不給用 defaultRowHeight */
  defaultRowHeight?: number;
  /** 是否顯示最下方公式 bar */
  showFormulaBar?: boolean;
  /**
   * 當你提供了 columnHeaders / rowHeaders 時，是否額外顯示原始的 A/B/C、1/2/3 座標。
   * true = 同時顯示自訂 header 與 A/1 座標 (方便對應公式)
   * false = 只顯示自訂 header
   * 省略 = 有自訂 header 時預設 true
   */
  showCoordHeaders?: boolean;
  /** 唯讀 */
  readOnly?: boolean;
  /** 表格外觀高度；不給會自適應 */
  height?: number | string;
  /**
   * 當選取變化 (active cell 或範圍) 會呼叫此 callback。
   * 用途例如：讓外部元件跟著 active row 顯示其他資料 (例如 LY 對照)。
   */
  onSelectionChange?: (selection: CellRange, active: CellCoord) => void;
  /**
   * 指定某一列 (0-based) 外部高亮 — 不影響選取，只是視覺標記。
   * 典型用法：唯讀 LY 對照表要跟著主表的 active row 一起高亮。
   */
  highlightRow?: number;
  /**
   * 指定某一欄 (0-based) 外部高亮 — 同 highlightRow。
   * 當 highlightRow 與 highlightCol 都給時，交叉那一格背景色會更深。
   */
  highlightCol?: number;
  /**
   * 外部用來抓 viewport 元素的 ref (例如做 scroll 同步)。
   * 支援 RefObject 與 callback ref 兩種形式。
   */
  viewportRef?: React.Ref<HTMLDivElement>;
  /**
   * 對每個 cell 回傳額外要加的 class name (多個用空白分隔)。
   * 讓外部以 data 內容決定 cell 樣式，例如 "正數變綠色"、"超過閾值加粗"。
   * coord: 該 cell 座標；raw: 該 cell 原始字串 (未計算)。
   */
  cellClassName?: (
    coord: CellCoord,
    raw: string | undefined
  ) => string | undefined;
  /** 套用到 .eg-root 根元素的 class name，方便外部做 CSS 局部覆寫 */
  className?: string;
  /**
   * 雙擊 cell 時呼叫。回傳 true 代表由外部處理，跳過內建的「進入編輯」行為。
   * 典型用法：唯讀的對照表要把雙擊變成「跳到另一張編輯表對應格」。
   */
  onCellDoubleClick?: (coord: CellCoord) => boolean | void;
  /**
   * 附加到右鍵選單最前面的項目 (在內建剪下/複製/貼上之前)。
   * 用途例如：「跳到其他表對應格」、「送審」、「加入備註」等 domain-specific action。
   */
  extraContextMenuItems?: ContextMenuItem[];
}

/**
 * 透過 ref 對外暴露的命令式 API — 讓外部能主動指揮 grid 做動作。
 * 例：另一張對照表雙擊時呼叫 `startEdit({row, col})` 讓主表跳過去進編輯。
 */
export interface ExcelGridHandle {
  /** 移動 active + 進入編輯模式 (若 readOnly 則只移動不編輯) */
  startEdit: (coord: CellCoord) => void;
  /** 只移動 active + 讓那一格捲入視野 + focus 容器 (不進編輯) */
  focusCell: (coord: CellCoord) => void;
}

/** 外部附加到右鍵選單的項目 */
export interface ContextMenuItem {
  /** 顯示文字 */
  label: string;
  /** 顯示在項目右側的輔助文字 (例如 shortcut 或說明) */
  shortcut?: string;
  /** 點擊時呼叫，coord 是右鍵當下的 cell 座標 */
  onClick: (coord: CellCoord) => void;
  /** 是否 disabled */
  disabled?: boolean;
}
