"use client";
import { useLocale as useNextIntlLocale } from "next-intl";

export function useLocale() {
  return useNextIntlLocale();
}
