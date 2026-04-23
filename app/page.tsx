"use client";

import React, { useState, useMemo } from "react";
import * as XLSX from "xlsx";

// --- 型定義 ---
interface ParsedSheet {
  name: string;
  rows: any[];
  columns: string[];
}

interface ParsedWorkbook {
  id: string;
  name: string;
  size: number;
  status: string;
  sheets: ParsedSheet[];
  selectedSheetName: string;
}

type StandardFieldKey = "jan" | "product" | "store" | "value" | "storeCode" | "maker" | "category" | "period";
type WorkbookMapping = Record<StandardFieldKey, string>;

// --- 補助関数 ---
const normalizeText = (val: any) => String(val ?? "").trim();
const parseNumeric = (val: any) => {
  if (typeof val === "number") return val;
  const num = parseFloat(String(val).replace(/[,/]/g, ""));
  return isNaN(num) ? 0 : num;
};

const autoDetectMapping = (cols: string[]): WorkbookMapping => {
  const map: any = {};
  const keywords: Record<StandardFieldKey, string[]> = {
    store: ["店舗名", "店名", "得意先名", "納品先名", "名称", "店名漢字", "得意先", "先名"],
    storeCode: ["店舗コード", "店コード", "店番", "店舗CD", "得意先コード", "LBC"],
    jan: ["JAN", "jan", "バーコード", "商品コード", "GTIN"],
    product: ["商品名", "品名", "商品名称", "アイテム名"],
    value: ["金額", "売上", "数量", "実績", "ケース", "重量"],
    maker: ["メーカー", "製造", "ベンダー"],
    category: ["カテゴリ", "分類", "部門"],
    period: ["期間", "日付", "月", "週"]
  };
  (Object.keys(keywords) as StandardFieldKey[]).forEach(key => {
    map[key] = cols.find(c => keywords[key].some(k => c.includes(k))) || "__none__";
  });
  if (map.store === "__none__" && map.storeCode !== "__none__") map.store = map.storeCode;
  return map;
};

export default function ExcelComparisonPage() {
  // --- 1. すべての Hook（useState, useMemo）をコンポーネントの冒頭に配置 ---
  const [workbooks, setWorkbooks] = useState<ParsedWorkbook[]>([]);
  const [mappings, setMappings] = useState<Record<string, WorkbookMapping>>({});
  const [isLoggedIn, setIsLoggedIn] = useState(false);
  const [password, setPassword] = useState("");
  
  const APP_PASSWORD = "my-secret-password"; // パスワードの設定

  const unifiedRows = useMemo(() => {
    return workbooks.flatMap((wb) => {
      const sheet = wb.sheets.find(s => s.name === wb.selectedSheetName);
      const map = mappings[wb.id];
      if (!sheet || !map) return [];
      return sheet.rows.map(raw => ({
        jan: normalizeText(raw[map.jan]),
        product: normalizeText(raw[map.product]),
        store: normalizeText(raw[map.store]),
      }));
    });
  }, [workbooks, mappings]);

  const hoshitoriData = useMemo(() => {
    const products = Array.from(new Set(unifiedRows.map(r => r.product))).filter(p => p !== "");
    const stores = Array.from(new Set(unifiedRows.map(r => r.store))).filter(s => s !== "");
    const matrix = stores.map(store => {
      const row: any = { store };
      products.forEach(product => {
        row[product] = unifiedRows.some(r => r.product === product && r.store === store);
      });
      return row;
    });
    return { products, stores, matrix };
  }, [unifiedRows]);

  // --- 2. 処理用の関数 ---
  const handleFileChange = async (files: FileList | null) => {
    if (!files) return;
    const nextWorkbooks: ParsedWorkbook[] = [];
    const nextMappings: Record<string, WorkbookMapping> = {};
    for (const file of Array.from(files)) {
      try {
        const buffer = await file.arrayBuffer();
        const workbook = XLSX.read(buffer, { type: "array" });
        const sheets: ParsedSheet[] = workbook.SheetNames.map((name) => {
          const ws = workbook.Sheets[name];
          const rows = XLSX.utils.sheet_to_json<any>(ws, { defval: "" });
          return { name, rows, columns: rows.length > 0 ? Object.keys(rows[0]) : [] };
        });
        const id = `${file.name}-${file.size}-${file.lastModified}`;
        nextWorkbooks.push({ id, name: file.name, size: file.size, status: "完了", sheets, selectedSheetName: sheets[0]?.name ?? "" });
        nextMappings[id] = autoDetectMapping(sheets[0]?.columns ?? []);
      } catch (e) { console.error(e); }
    }
    setWorkbooks(prev => [...prev, ...nextWorkbooks]);
    setMappings(prev => ({ ...prev, ...nextMappings }));
  };

  const downloadExcel = () => {
    const header = ["店舗名", ...hoshitoriData.products];
    const data = hoshitoriData.matrix.map(row => [
      row.store, 
      ...hoshitoriData.products.map(p => row[p] ? "⭕" : "❌")
    ]);
    const ws = XLSX.utils.aoa_to_sheet([header, ...data]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "星取表");
    XLSX.writeFile(wb, "店舗別採用星取表.xlsx");
  };

  // --- 3. 条件付きレンダリング（ログイン画面） ---
  if (!isLoggedIn) {
    return (
      <div className="flex items-center justify-center min-h-screen bg-gray-100 font-sans">
        <div className="bg-white p-10 rounded-2xl shadow-xl w-full max-w-md border border-gray-200">
          <h1 className="text-2xl font-bold mb-6 text-center text-gray-800">🔒 パスワード保護</h1>
          <input 
            type="password" 
            placeholder="パスワードを入力"
            value={password}
            onChange={(e) => setPassword(e.target.value)}
            onKeyDown={(e) => { if(e.key === 'Enter' && password === APP_PASSWORD) setIsLoggedIn(true); }}
            className="w-full p-4 mb-4 border rounded-xl focus:outline-none focus:ring-2 focus:ring-blue-500 text-black"
          />
          <button 
            onClick={() => { if (password === APP_PASSWORD) setIsLoggedIn(true); else alert("パスワードが違います"); }}
            className="w-full bg-blue-600 text-white font-bold py-4 rounded-xl hover:bg-blue-700 transition-all"
          >
            ログイン
          </button>
        </div>
      </div>
    );
  }

  // --- 4. メイン画面の表示 ---
  return (
    <main className="p-8 bg-gray-50 min-h-screen font-sans text-black">
      <header className="mb-10 flex flex-col md:flex-row items-center justify-between gap-4">
        <div className="text-left">
          <h1 className="text-3xl font-extrabold text-gray-900 mb-1">店舗別・商品採用星取表</h1>
          <p className="text-gray-500">店舗と商品の導入状況（⭕：販売あり / ❌：販売なし）</p>
        </div>
        <div className="flex gap-2 print:hidden">
          {hoshitoriData.stores.length > 0 && (
            <>
              <button onClick={downloadExcel} className="bg-green-600 text-white px-4 py-2 rounded-lg font-bold hover:bg-green-700 shadow-sm transition-all">
                📊 Excel保存
              </button>
              <button onClick={() => window.print()} className="bg-gray-800 text-white px-4 py-2 rounded-lg font-bold hover:bg-black shadow-sm transition-all">
                🖨 PDF保存/印刷
              </button>
            </>
          )}
        </div>
      </header>
      
      <div className="bg-white p-8 rounded-2xl shadow-sm mb-10 border border-gray-100 max-w-2xl mx-auto text-center print:hidden">
        <label className="w-full h-32 flex flex-col items-center justify-center border-2 border-dashed border-blue-200 rounded-xl cursor-pointer hover:bg-blue-50 transition-all">
          <span className="text-blue-600 font-bold">Excelファイルを選択またはドロップ</span>
          <input type="file" multiple accept=".xlsx, .xls" onChange={(e) => handleFileChange(e.target.files)} className="hidden" />
        </label>
      </div>

      {hoshitoriData.stores.length > 0 && (
        <div className="bg-white rounded-2xl shadow-xl overflow-hidden border border-gray-200">
          <div className="overflow-x-auto">
            <table className="min-w-full border-collapse">
              <thead>
                <tr className="bg-gray-100">
                  <th className="px-6 py-4 text-left text-xs font-black text-gray-700 sticky left-0 bg-gray-100 border-r z-20 shadow-[2px_0_5px_rgba(0,0,0,0.05)]">
                    店舗名
                  </th>
                  {hoshitoriData.products.map(product => (
                    <th key={product} className="px-4 py-4 text-center text-[10px] font-black text-gray-700 border-r min-w-[120px] max-w-[120px] break-words">
                      {product}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="bg-white divide-y divide-gray-200">
                {hoshitoriData.matrix.map((row, i) => (
                  <tr key={i} className="hover:bg-gray-50 transition-colors">
                    <td className="px-6 py-4 text-sm font-bold text-gray-900 sticky left-0 bg-white border-r z-10 shadow-[2px_0_5px_rgba(0,0,0,0.05)]">
                      {row.store}
                    </td>
                    {hoshitoriData.products.map(product => (
                      <td key={product} className="px-2 py-4 text-center border-r text-base">
                        {row[product] ? "⭕" : "❌"}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </main>
  );
}