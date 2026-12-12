// The words every PDF result shares: page lists, counts, places in points, and a field named by its label in fb or
// its full name in plain.
import type { Rect } from "@agentic-office/types";
import type { PdfViewSwitches } from "../pdf/projection.ts";
import { plural } from "../view/lines.ts";

export { plural };

/**
 * A hybrid form's fact for a field its XFA data has no place for. A save that fills it takes the XFA layer out
 * (FillPlan.xfaOut), so Acrobat and Reader draw the fields as every other viewer does, but on a form whose own
 * scripts compute or check values, where the value stays in the AcroForm layer alone and the receipt says so.
 */
export const ONE_LAYER =
  "its XFA data has no place for it: filling it takes the XFA layer out, so every viewer shows the fields, unless the form's own scripts compute or check values; then Acrobat and Reader will not show it";

/** "1-5,7-10,13" as its spans. */
export function spansOf(pages: string): { first: number; last: number }[] {
  return pages
    .split(",")
    .filter((s) => s !== "")
    .map((s) => {
      const [a, b] = s.split("-").map(Number);
      return { first: a ?? 0, last: b ?? a ?? 0 };
    });
}

/** Each span as words: "6", or "7" and "8" for two pages, or "13 to 18". */
export function pageItems(pages: string): string[] {
  return spansOf(pages).flatMap((s) =>
    s.first === s.last
      ? [String(s.first)]
      : s.last === s.first + 1
        ? [String(s.first), String(s.last)]
        : [`${s.first} to ${s.last}`],
  );
}

/** "1 to 5, 7 to 10 and 13 to 18": the list's words, with no comma before the last. */
export const andList = (items: readonly string[]): string =>
  items.length < 2
    ? (items[0] ?? "")
    : `${items.slice(0, -1).join(", ")} and ${items.at(-1) ?? ""}`;

/** "pages 1 and 2", "page 6". */
export function pagesWords(pages: string): string {
  const items = pageItems(pages);
  const one = items.length === 1 && !items[0]?.includes(" to ");
  return `${one ? "page" : "pages"} ${andList(items)}`;
}

/** A coordinate in points, with at most one decimal: 312, 201.6. */
export const pt = (n: number): string => String(Math.round(n * 10) / 10);
export const at = (r: Rect): string => `${pt(r.x0)}, ${pt(r.top)} to ${pt(r.x1)}, ${pt(r.bottom)}`;

/** 1,100 */
export const count = (n: number): string => n.toLocaleString("en-US");

/** A choice's text; a blank one prints as "", so a blank option or value never reads as missing. */
export const choiceWord = (s: string): string => (s.trim() === "" ? '""' : s);

/** A choice by its shown text, with its export value in brackets only when it differs. */
export function choiceText(shown: string, exported: string): string {
  const [s, e] = [choiceWord(shown), choiceWord(exported)];
  return s === e ? s : `${s} [${e}]`;
}

/** The control's switches, for a caller that renders a PDF result and holds no session's. */
export const FB_VIEW: PdfViewSwitches = { view: "fb", images: "on_request" };

/** How a result names a field: its label in fb, its full name in plain. */
export function fieldName(
  f: { readonly label: string | null; readonly fullName: string },
  arm: PdfViewSwitches,
): string {
  return arm.view === "plain" || f.label === null ? f.fullName : `"${f.label}"`;
}
