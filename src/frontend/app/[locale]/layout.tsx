export default async function LocaleLayout({
  children,
  params,
}: {
  children: React.ReactNode;
  params: Promise<{ locale: string }>;
}) {
  const { locale } = await params;
  // This layout is needed for the [locale] segment
  // The actual rendering happens in the root layout
  return <>{children}</>;
}
