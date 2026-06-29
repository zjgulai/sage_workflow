import type { Metadata } from "next";
import "./globals.css";
import { AppShell } from "@/components/layout/AppShell";

export const metadata: Metadata = {
  title: "路特星链 — 让每一个业务问题上链解决",
  description: "路特星链是 AI Agent Skill 操作系统。从选品决策到供应链控制，每一个业务问题都有一条可追溯、可验证、可优化的 Skill 链路。",
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="zh-CN">
      <body>
        <AppShell>{children}</AppShell>
      </body>
    </html>
  );
}
