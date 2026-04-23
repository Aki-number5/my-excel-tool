import type { Metadata } from "next";
import React from "react"; // Reactの型を使用するために追加しておくと安心です
import "./globals.css";

export const metadata: Metadata = {
  title: "Excel比較・星取表作成ツール",
  description: "複数のExcelファイルから抽出・比較・星取表作成を行う簡易ダッシュボード",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="ja">
      {/* className="antialiased" を入れると文字が少し綺麗になります */}
      <body className="antialiased">
        {children}
      </body>
    </html>
  );
}