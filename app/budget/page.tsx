import BudgetEditor from "./BudgetEditor";

export default function BudgetPage() {
  return (
    <main>
      <div className="page-header">
        <h1>年度預算編輯</h1>
        <p>
          Excel-like 表格 · 用方向鍵移動、Enter/F2 編輯、=公式 · 自動存到
          localStorage
        </p>
      </div>
      <BudgetEditor />
    </main>
  );
}
