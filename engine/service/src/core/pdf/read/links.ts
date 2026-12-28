// The links of a file's pages, each with its box, the page's words under it and where it leads; and the words of a line
// that lie in a rectangle.
import type { LinkTarget } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { dictOf, type ObjectDoc } from "../objects/index.ts";
import { targetOf } from "./destinations.ts";
import type { PageModel, PdfModel, TextLine } from "./model.ts";
import { boxOf, pageTree, toDisplay } from "./pages.ts";
import { arrayAt, nameAt, resolve } from "./values.ts";

interface Letter {
  readonly ch: string;
  /** Its middle, along the line. */
  readonly x: number;
  /** Whether something the page draws later hides it. */
  readonly covered: boolean;
}
/** A line's letters. */
export function lettersOf(l: TextLine): Letter[] {
  const all = l.spans.flatMap((s) => [...s.text].map((ch, i) => ({ ch, x: ((s.xs[2 * i] ?? 0) + (s.xs[2 * i + 1] ?? 0)) / 2 })));
  return all.map((c, i) => ({ ...c, covered: l.covered.some((o) => i >= o.from && i < o.to) }));
}

/** The words of a line whose letters' middles lie in a rectangle; `seen`: but those the page itself hides. */
export function under(l: TextLine, rect: Rect, seen = false): string {
  const middle = (l.rect.top + l.rect.bottom) / 2;
  if (l.dir !== 0 || l.aslant === true || l.invisible || middle < rect.top || middle > rect.bottom) return "";
  return lettersOf(l)
    .filter((c) => c.x > rect.x0 && c.x < rect.x1 && !(seen && c.covered))
    .map((c) => c.ch)
    .join("")
    .trim();
}

/** The words of a page whose letters' middles lie in a rectangle. */
export const wordsIn = (p: PageModel, rect: Rect): string => p.lines.map((l) => under(l, rect)).filter((t) => t !== "").join(" ");

export interface PageLink {
  /** From 0. */
  readonly page: number;
  readonly rect: Rect;
  readonly words: string;
  readonly to: LinkTarget;
}

/** Each link that leads somewhere, in the pages' order. */
export function readLinks(doc: ObjectDoc, model: PdfModel): PageLink[] {
  const nodes = pageTree(doc);
  const byRef = new Map(nodes.map((n) => [n.ref, n] as const));
  return nodes.flatMap((node, page) =>
    arrayAt(doc, { t: "dict", v: node.dict }, "Annots").flatMap((entry): PageLink[] => {
      const d = dictOf(resolve(doc, entry));
      const on = model.pages[page];
      if (d === null || on === undefined || nameAt(doc, entry, "Subtype") !== "Link") return [];
      const box = boxOf(doc, d.get("Rect"));
      const to = targetOf(doc, d, byRef);
      if (box === null || to === null) return [];
      const rect = toDisplay(node, box);
      return [{ page, rect, words: wordsIn(on, rect), to }];
    }),
  );
}
