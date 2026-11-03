import { notFound } from "next/navigation";

import { routing } from "@/src/i18n/routing";

export default async function LocaleLayout({
  children,
  params,
}: {
  children: React.ReactNode;
  params: Promise<{ locale: string }>;
}) {
  const { locale } = await params;
  if (!routing.locales.includes(locale as (typeof routing.locales)[number])) {
    notFound();
  }

  // This layout is needed for the [locale] segment
  // The actual rendering happens in the root layout
  return <>{children}</>;
}
