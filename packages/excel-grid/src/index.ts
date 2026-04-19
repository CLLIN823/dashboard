export { ExcelGrid, default } from "./ExcelGrid";
export { evaluateAll, evaluateFormula } from "./formula";
export {
  colIndexToLetter,
  colLetterToIndex,
  coordToId,
  idToCoord,
  normalizeRange,
  isInRange,
  rangeCoords,
} from "./utils";
export type {
  Cell,
  CellCoord,
  CellRange,
  ComputedCell,
  ComputedMap,
  ContextMenuItem,
  ExcelGridHandle,
  ExcelGridProps,
  GridData,
} from "./types";
