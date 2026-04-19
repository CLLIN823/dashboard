// Mock 銷售資料產生器
// 第一筆物件是 WebDataRocks 的欄位 schema，後續為資料列。
// 參考：https://www.webdatarocks.com/doc/data-types-in-json/

export type SalesRecord = {
  date: string;        // "yyyy-MM-dd"
  region: string;      // 區域
  category: string;    // 產品類別
  product: string;     // 產品名稱
  salesperson: string; // 業務員
  quantity: number;    // 數量
  unitPrice: number;   // 單價
  salesAmount: number; // 銷售額 = quantity * unitPrice
  cost: number;        // 成本
  profit: number;      // 利潤 = salesAmount - cost
};

export type FieldSchema = {
  [key: string]: { type: string; caption?: string };
};

const regions = ["北部", "中部", "南部", "東部", "離島"] as const;

const categoryProducts: Record<string, string[]> = {
  電子產品: ["筆記型電腦", "智慧型手機", "平板電腦", "無線耳機"],
  家電: ["冰箱", "洗衣機", "冷氣", "液晶電視"],
  辦公用品: ["雷射印表機", "辦公椅", "電腦螢幕", "文具組"],
  運動用品: ["跑步鞋", "網球拍", "瑜珈墊", "啞鈴組"],
};

const salespeople = [
  "王小明",
  "林美麗",
  "張志豪",
  "陳怡君",
  "李家豪",
  "黃雅婷",
];

// 不同類別的單價範圍 (讓資料更真實)
const priceRange: Record<string, [number, number]> = {
  電子產品: [5000, 60000],
  家電: [8000, 45000],
  辦公用品: [500, 15000],
  運動用品: [300, 12000],
};

// 簡易的可重現 PRNG (seed 固定，使 SSR / CSR 結果一致，避免 hydration mismatch)
function mulberry32(seed: number) {
  return function () {
    let t = (seed += 0x6d2b79f5);
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function pick<T>(arr: readonly T[] | T[], rand: () => number): T {
  return arr[Math.floor(rand() * arr.length)];
}

function formatDate(d: Date): string {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return `${y}-${m}-${day}`;
}

/**
 * 產生 mock 銷售資料。
 * 回傳格式符合 WebDataRocks dataSource.data 需求：
 *   [fieldSchema, ...records]
 */
export function generateMockSalesData(
  count = 300,
  seed = 20260419
): Array<FieldSchema | SalesRecord> {
  const rand = mulberry32(seed);
  const categories = Object.keys(categoryProducts);
  const records: SalesRecord[] = [];

  const start = new Date("2024-01-01").getTime();
  const end = new Date("2025-12-31").getTime();

  for (let i = 0; i < count; i++) {
    const category = pick(categories, rand);
    const product = pick(categoryProducts[category], rand);
    const [low, high] = priceRange[category];
    const unitPrice = Math.round(low + rand() * (high - low));
    const quantity = 1 + Math.floor(rand() * 20);
    const salesAmount = unitPrice * quantity;
    const cost = Math.round(salesAmount * (0.5 + rand() * 0.3));
    const profit = salesAmount - cost;
    const dateMs = start + rand() * (end - start);

    records.push({
      date: formatDate(new Date(dateMs)),
      region: pick(regions, rand),
      category,
      product,
      salesperson: pick(salespeople, rand),
      quantity,
      unitPrice,
      salesAmount,
      cost,
      profit,
    });
  }

  const fieldSchema: FieldSchema = {
    date: { type: "date string", caption: "日期" },
    region: { type: "string", caption: "區域" },
    category: { type: "string", caption: "產品類別" },
    product: { type: "string", caption: "產品" },
    salesperson: { type: "string", caption: "業務員" },
    quantity: { type: "number", caption: "數量" },
    unitPrice: { type: "number", caption: "單價" },
    salesAmount: { type: "number", caption: "銷售額" },
    cost: { type: "number", caption: "成本" },
    profit: { type: "number", caption: "利潤" },
  };

  return [fieldSchema, ...records];
}
