import { SkillCompatibility, WorkflowNode } from "./types";

export type CompatibilityItem = {
  name: string;
  mode: "native" | "bridge";
};

const COMPATIBILITY_SEPARATORS = /[\/,，、;；|]+/;
const BRIDGE_MARK = /[（(]\s*(桥接|bridge)\s*[）)]/i;

function parseCompatibilityToken(token: string): CompatibilityItem | null {
  const value = token.trim();
  if (!value) return null;

  const isBridge = BRIDGE_MARK.test(value) || value.toLowerCase() === "bridge" || value.includes("桥接");
  const name = value.replace(BRIDGE_MARK, "").trim();
  if (!name) return null;

  return {
    name,
    mode: isBridge ? "bridge" : "native",
  };
}

export function normalizeCompatibility(compatibility?: SkillCompatibility | null): CompatibilityItem[] {
  if (!compatibility) return [];

  if (typeof compatibility === "string") {
    return compatibility
      .split(COMPATIBILITY_SEPARATORS)
      .map(parseCompatibilityToken)
      .filter((item): item is CompatibilityItem => Boolean(item));
  }

  if (Array.isArray(compatibility)) {
    return compatibility
      .map(parseCompatibilityToken)
      .filter((item): item is CompatibilityItem => Boolean(item));
  }

  return Object.entries(compatibility)
    .map(([name, mode]) => {
      const parsedValue = parseCompatibilityToken(mode);
      if (/^\d+$/.test(name) && parsedValue) return parsedValue;

      const normalizedMode = String(mode).trim().toLowerCase();
      return {
        name,
        mode: normalizedMode === "native" || normalizedMode === "原生" ? "native" : "bridge",
      } satisfies CompatibilityItem;
    })
    .filter((item) => item.name.trim().length > 0);
}

export function compatibilitySummary(compatibility?: SkillCompatibility | null, limit = 3): string {
  const items = normalizeCompatibility(compatibility);
  if (items.length === 0) return "";

  const nativeItems = items.filter((item) => item.mode === "native");
  const primaryItems = nativeItems.length > 0 ? nativeItems : items;
  const names = primaryItems.slice(0, limit).map((item) => item.name);
  const remaining = primaryItems.length - names.length;

  return remaining > 0 ? `${names.join(" / ")} +${remaining}` : names.join(" / ");
}

export function workflowNodeSkillName(node: WorkflowNode): string {
  return node.skill_name || node.skill || node.id;
}
