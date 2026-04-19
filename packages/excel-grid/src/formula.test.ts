/**
 * 輕量測試 — 以 `npx tsx packages/excel-grid/src/formula.test.ts` 執行。
 * 只檢查 formula engine 的輸出，不依賴 React。
 */
import { evaluateAll, evaluateFormula } from "./formula";
import type { GridData } from "./types";

let passed = 0;
let failed = 0;

function eq(name: string, got: unknown, want: unknown) {
  if (JSON.stringify(got) === JSON.stringify(want)) {
    console.log(`  \u2713 ${name}`);
    passed++;
  } else {
    console.error(`  \u2717 ${name}\n    got: ${JSON.stringify(got)}\n    want: ${JSON.stringify(want)}`);
    failed++;
  }
}

function run(name: string, fn: () => void) {
  console.log(`\n${name}`);
  fn();
}

run("arithmetic", () => {
  eq("1+2", evaluateFormula("=1+2"), 3);
  eq("1+2*3", evaluateFormula("=1+2*3"), 7);
  eq("(1+2)*3", evaluateFormula("=(1+2)*3"), 9);
  eq("10-3-2", evaluateFormula("=10-3-2"), 5);
  eq("10/4", evaluateFormula("=10/4"), 2.5);
  eq("unary minus", evaluateFormula("=-5+10"), 5);
  eq("decimal", evaluateFormula("=1.5*2"), 3);
});

run("cell refs", () => {
  const data: GridData = {
    A1: { raw: "10" },
    B1: { raw: "20" },
    C1: { raw: "=A1+B1" },
  };
  const map = evaluateAll(data);
  eq("C1 = 30", map.get("C1")?.value, 30);
});

run("ranges", () => {
  const data: GridData = {
    A1: { raw: "1" },
    A2: { raw: "2" },
    A3: { raw: "3" },
    A4: { raw: "4" },
    B1: { raw: "=SUM(A1:A4)" },
    B2: { raw: "=AVERAGE(A1:A4)" },
    B3: { raw: "=MAX(A1:A4)" },
    B4: { raw: "=MIN(A1:A4)" },
    B5: { raw: "=COUNT(A1:A4)" },
  };
  const m = evaluateAll(data);
  eq("SUM", m.get("B1")?.value, 10);
  eq("AVERAGE", m.get("B2")?.value, 2.5);
  eq("MAX", m.get("B3")?.value, 4);
  eq("MIN", m.get("B4")?.value, 1);
  eq("COUNT", m.get("B5")?.value, 4);
});

run("nested formulas + chain", () => {
  const data: GridData = {
    A1: { raw: "10" },
    A2: { raw: "=A1*2" }, // 20
    A3: { raw: "=A2+5" }, // 25
    A4: { raw: "=SUM(A1:A3)*2" }, // (10+20+25)*2 = 110
  };
  const m = evaluateAll(data);
  eq("A2", m.get("A2")?.value, 20);
  eq("A3", m.get("A3")?.value, 25);
  eq("A4", m.get("A4")?.value, 110);
});

run("errors", () => {
  const data: GridData = {
    A1: { raw: "=1/0" },
    A2: { raw: "=A3" },
    A3: { raw: "=A2" }, // circular
    A4: { raw: "=FOO(1)" },
    A5: { raw: "=((" },
  };
  const m = evaluateAll(data);
  eq("div 0", m.get("A1")?.error, "#DIV/0!");
  const circ = m.get("A2")?.error || m.get("A3")?.error;
  eq("circular detected", circ, "#CIRC!");
  eq("unknown func", m.get("A4")?.error, "#NAME?");
  eq("syntax", m.get("A5")?.error, "#SYNTAX!");
});

run("budget-like scenario", () => {
  // 1 月收入 = 450000 (A1), 服務 = 80000 (A2), 總收入 = A3
  const data: GridData = {
    A1: { raw: "450000" },
    A2: { raw: "80000" },
    A3: { raw: "=A1+A2" }, // 530000
    A4: { raw: "200000" }, // COGS
    A5: { raw: "=A3-A4" }, // 毛利 330000
    A6: { raw: "120000" }, // 薪資
    A7: { raw: "30000" }, // 租金
    A8: { raw: "15000" }, // 行銷
    A9: { raw: "5000" }, // 辦公
    A10: { raw: "8000" }, // 其他
    A11: { raw: "=SUM(A6:A10)" }, // 178000
    A12: { raw: "=A5-A11" }, // 152000
  };
  const m = evaluateAll(data);
  eq("總收入", m.get("A3")?.value, 530000);
  eq("毛利", m.get("A5")?.value, 330000);
  eq("營業費用合計", m.get("A11")?.value, 178000);
  eq("營業淨利", m.get("A12")?.value, 152000);
});

console.log(`\n${passed} passed, ${failed} failed`);
if (failed > 0) process.exit(1);
