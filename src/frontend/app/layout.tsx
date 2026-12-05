import type { Metadata } from "next";
import { NextIntlClientProvider } from "next-intl";
import { getLocale, getMessages } from "next-intl/server";
import "./globals.css";
import { AppShell } from "@/components/layout/AppShell";

export const metadata: Metadata = {
  title: "Sage Store Workflow — 让每一个业务问题上链解决",
  description: "Sage Store Workflow是 AI Agent Skill 操作系统。从选品决策到供应链控制，每一个业务问题都有一条可追溯、可验证、可优化的 Skill 链路。",
  manifest: "/manifest.json",
  icons: { icon: "/icon-192.svg" },
};

export default async function RootLayout({ children }: { children: React.ReactNode }) {
  const locale = await getLocale();
  const messages = await getMessages();

  return (
    <html lang={locale}>
      <body>
        <NextIntlClientProvider messages={messages}>
          <AppShell>{children}</AppShell>
        </NextIntlClientProvider>
      </body>
    </html>
  );
}
