"use client";

import { useEffect, useRef } from "react";
// WebDataRocks 只會在瀏覽器端執行，CSS 在 client 端載入沒問題
import "webdatarocks/webdatarocks.css";

type Props = {
  data: any[];
  height?: number;
};

/**
 * WebDataRocks Pivot Table (client-only)
 *
 * 做法：在 useEffect 內動態 import 'webdatarocks'，避免 Next.js SSR
 * 在 server 端嘗試存取 window/document 造成錯誤。
 *
 * 預設 slice: Rows = 區域, Columns = 產品類別, Measure = 銷售額 (sum)
 */
export default function PivotTable({ data, height = 600 }: Props) {
  const containerRef = useRef<HTMLDivElement | null>(null);
  const instanceRef = useRef<any>(null);

  useEffect(() => {
    if (!containerRef.current) return;
    let disposed = false;

    (async () => {
      const mod: any = await import("webdatarocks");
      const WebDataRocks = mod.default || mod.WebDataRocks || mod;

      if (disposed || !containerRef.current) return;

      instanceRef.current = new WebDataRocks({
        container: containerRef.current,
        toolbar: true,
        height,
        report: {
          dataSource: {
            data,
          },
          slice: {
            rows: [{ uniqueName: "region" }],
            columns: [
              { uniqueName: "category" },
              { uniqueName: "[Measures]" },
            ],
            measures: [
              {
                uniqueName: "salesAmount",
                aggregation: "sum",
                format: "currency",
              },
            ],
          },
          formats: [
            {
              name: "currency",
              thousandsSeparator: ",",
              decimalSeparator: ".",
              decimalPlaces: 0,
              currencySymbol: "NT$",
              currencySymbolAlign: "left",
              nullValue: "-",
            },
          ],
          options: {
            grid: {
              type: "compact",
              showGrandTotals: "on",
              showTotals: "on",
            },
          },
        },
      });
    })();

    return () => {
      disposed = true;
      if (instanceRef.current && typeof instanceRef.current.dispose === "function") {
        instanceRef.current.dispose();
        instanceRef.current = null;
      }
    };
    // 只在 mount 時初始化一次；若 data 改變需重建可以加入 [data]
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  return <div ref={containerRef} style={{ width: "100%" }} />;
}
