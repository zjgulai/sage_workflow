export function withLocale(locale: string, href: string): string {
  if (!href.startsWith("/") || href.startsWith("//")) {
    return href;
  }

  if (href === "/") {
    return `/${locale}`;
  }

  if (href === `/${locale}` || href.startsWith(`/${locale}/`) || href.startsWith(`/${locale}?`)) {
    return href;
  }

  return `/${locale}${href}`;
}

export function withoutLocale(pathname: string): string {
  return pathname.replace(/^\/(zh|en)(?=\/|$)/, "") || "/";
}
