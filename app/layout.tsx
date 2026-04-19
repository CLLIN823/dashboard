import type { Metadata } from "next";
import Link from "next/link";
import "./globals.css";

export const metadata: Metadata = {
  title: "Dashboard",
  description: "銷售資料樞紐分析 + 預算編輯",
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="zh-Hant">
      <body>
        <nav className="top-nav">
          <div className="top-nav-inner">
            <div className="brand">Dashboard</div>
            <div className="nav-links">
              <Link href="/">銷售分析</Link>
              <Link href="/budget">預算編輯</Link>
            </div>
          </div>
        </nav>
        {children}
      </body>
    </html>
  );
}
