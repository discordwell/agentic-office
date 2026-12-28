// One heading of an outline as its reader has it, with its anchor, its number and its size.
import type { DocOutline } from "../tools/index.ts";
import { plural } from "./lines.ts";

type Heading = DocOutline["headings"][number];

export function headingLine(h: Heading): string {
  const indent = "  ".repeat(Math.max(0, h.level - 1));
  const label = h.label === null ? "" : `${h.label} `;
  const pending =
    h.pendingByOthers > 0 ? ` · ${plural(h.pendingByOthers, "pending change")} by others` : "";
  return `${indent}{${h.anchor}} ${label}${h.marked ?? h.text} · ${plural(h.blocks, "block")}${pending}`;
}
