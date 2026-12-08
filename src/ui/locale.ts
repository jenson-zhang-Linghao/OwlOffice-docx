import { english } from "./english";

export type Locale = "zh-CN" | "en";
export const DEFAULT_LOCALE: Locale = "zh-CN";
const STORAGE_KEY = "hump-word.locale";

let locale: Locale = DEFAULT_LOCALE;

export function supportedLocale(value?: string | null): Locale | undefined {
  const language = value?.trim().toLowerCase().split("-")[0];
  return language === "en" ? "en" : language === "zh" ? "zh-CN" : undefined;
}

export function currentLocale(): Locale {
  return locale;
}

export function setLocale(value: Locale): void {
  locale = value;
}

export function initialLocale(url: URL, browserLanguages: readonly string[]): Locale {
  let saved: string | null = null;
  try {
    saved = window.localStorage.getItem(STORAGE_KEY);
  } catch {
    // The language switch also works when storage is unavailable.
  }
  return supportedLocale(url.searchParams.get("lang"))
    ?? supportedLocale(saved)
    ?? browserLanguages.map(supportedLocale).find((value) => value !== undefined)
    ?? DEFAULT_LOCALE;
}

export function saveLocale(value: Locale): void {
  try {
    window.localStorage.setItem(STORAGE_KEY, value);
  } catch {
    // Keep using the selected language for this session.
  }
}

export function t(label: string, values?: Record<string, string | number>): string {
  const text = locale === "en" && Object.hasOwn(english, label) ? english[label] : label;
  return values ? text.replace(/\{(\w+)\}/g, (match, key: string) => String(values[key] ?? match)) : text;
}

export function countLabel(label: string, count: number): string {
  return t(locale === "en" && count === 1 ? label + "（单数）" : label, { count: count.toLocaleString(locale) });
}

export function localize(root: HTMLElement): void {
  const bindings = [
    ["data-l10n", "textContent"],
    ["data-l10n-aria-label", "aria-label"],
    ["data-l10n-placeholder", "placeholder"],
    ["data-l10n-title", "title"],
  ] as const;
  for (const [source, target] of bindings) {
    const elements = [...root.querySelectorAll<HTMLElement>(`[${source}]`)];
    if (root.hasAttribute(source)) elements.unshift(root);
    for (const element of elements) {
      const text = t(element.getAttribute(source)!);
      if (target === "textContent") element.textContent = text;
      else element.setAttribute(target, text);
    }
  }
}

export function localizedListHeading(label: string): string {
  const level = /^标题 (\d+)$/.exec(label)?.[1];
  return level ? t("标题 {level}", { level }) : label;
}
