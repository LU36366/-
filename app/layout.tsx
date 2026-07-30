import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Survey Pool · 人才数据看板",
  description:
    "上传 Survey Pool Excel，自动生成地域、语言、工时、教育、经验、设备和项目经验多维看板。",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="zh-CN">
      <body>{children}</body>
    </html>
  );
}
