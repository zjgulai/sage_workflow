import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Lute Starlink 跨境电商 Skill 知识图谱",
  description:
    "面向跨境电商团队的 Skill 知识图谱、工作流路由和阶段性汇报工作台。",
  icons: {
    icon: "/favicon.svg"
  }
};

export default function RootLayout({
  children
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="zh-CN">
      <body>{children}</body>
    </html>
  );
}
