import PivotTable from "@/components/PivotTable";
import { generateMockSalesData } from "@/data/mockSalesData";

export default function Home() {
  const data = generateMockSalesData(300);

  // 計算摘要卡片資料 (不影響樞紐表本身)
  const rows = data.slice(1) as Array<{
    salesAmount: number;
    profit: number;
    quantity: number;
  }>;
  const totalSales = rows.reduce((s, r) => s + r.salesAmount, 0);
  const totalProfit = rows.reduce((s, r) => s + r.profit, 0);
  const totalQty = rows.reduce((s, r) => s + r.quantity, 0);
  const avgOrder = totalSales / rows.length;

  const fmt = (n: number) =>
    "NT$" + Math.round(n).toLocaleString("zh-TW");

  return (
    <main>
      <div className="page-header">
        <h1>銷售資料樞紐分析</h1>
        <p>
          資料來源：mock data ({rows.length} 筆) ·
          預設分析：區域 × 產品類別 的銷售額
        </p>
      </div>

      <div className="summary-row">
        <div className="summary-card">
          <div className="label">總銷售額</div>
          <div className="value">{fmt(totalSales)}</div>
        </div>
        <div className="summary-card">
          <div className="label">總利潤</div>
          <div className="value">{fmt(totalProfit)}</div>
        </div>
        <div className="summary-card">
          <div className="label">總銷售數量</div>
          <div className="value">{totalQty.toLocaleString("zh-TW")}</div>
        </div>
        <div className="summary-card">
          <div className="label">平均單筆訂單</div>
          <div className="value">{fmt(avgOrder)}</div>
        </div>
      </div>

      <div className="pivot-card">
        <PivotTable data={data} />
      </div>
    </main>
  );
}
