import type { CellCoord, CellRange } from "./types";

/** 把 0-based col index 轉成 Excel 字母 (0->A, 25->Z, 26->AA)。 */
export function colIndexToLetter(index: number): string {
  let s = "";
  let n = index;
  while (n >= 0) {
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

/** 把 "A" / "AA" 轉成 0-based col index。 */
export function colLetterToIndex(letters: string): number {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.charCodeAt(i) - 64);
  }
  return n - 1;
}

/** (0,0) -> "A1" */
export function coordToId(coord: CellCoord): string {
  return colIndexToLetter(coord.col) + (coord.row + 1);
}

/** "A1" -> {row:0,col:0} ；不合法回傳 null */
export function idToCoord(id: string): CellCoord | null {
  const m = /^([A-Z]+)([0-9]+)$/.exec(id.toUpperCase());
  if (!m) return null;
  return {
    col: colLetterToIndex(m[1]),
    row: parseInt(m[2], 10) - 1,
  };
}

/** 把任意兩個座標變成 left-top / right-bottom 的 normalized range */
export function normalizeRange(a: CellCoord, b: CellCoord): CellRange {
  return {
    start: {
      row: Math.min(a.row, b.row),
      col: Math.min(a.col, b.col),
    },
    end: {
      row: Math.max(a.row, b.row),
      col: Math.max(a.col, b.col),
    },
  };
}

/** 判斷座標是否在 range 內 */
export function isInRange(coord: CellCoord, range: CellRange): boolean {
  return (
    coord.row >= range.start.row &&
    coord.row <= range.end.row &&
    coord.col >= range.start.col &&
    coord.col <= range.end.col
  );
}

/** 取得 range 內所有座標 */
export function rangeCoords(range: CellRange): CellCoord[] {
  const out: CellCoord[] = [];
  for (let r = range.start.row; r <= range.end.row; r++) {
    for (let c = range.start.col; c <= range.end.col; c++) {
      out.push({ row: r, col: c });
    }
  }
  return out;
}
