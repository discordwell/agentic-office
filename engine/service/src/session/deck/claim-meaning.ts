// What a deck claim's `now` means, as the workbook's claim-meaning.ts does for cells: a claim true in meaning is
// accepted. A run of what the unit holds now; its paragraphs joined, each part held, as a claim joins a row's values or
// with a colon or a line break; a box's count as a read prints it, "4 bullets"; a quoted phrase it holds; a slide named
// by its title. A unit that is in the draft is judged on what it holds, never as deleted; one that is gone takes "" or
// "deleted".
import { foldLookalikes } from "@agentic-office/contracts/fold";
import { quoteOf } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { unitAt } from "../../core/deck-write/units.ts";
import { plainText } from "../../core/pieces/text.ts";
import { layoutOf, type ParagraphModel, type PieceModel } from "../../core/pml/index.ts";
import { JOINS } from "../sheet/claim-meaning.ts";
import type { DeckView } from "./types.ts";

/** A quote as the model wrote it, marks taken off, folded and case-blind. */
export function plain(now: string): string {
  const q = quoteOf(now, "now");
  return foldLookalikes((q.ok ? q.value : now).trim()).folded.toLowerCase();
}

/** How a deck claim joins paragraphs: as a row's values are joined, or with a colon after a title, or a line break. */
const PARTS = new RegExp(`${JOINS.source}|:\\s+|\\s*\\n\\s*`, "u");
/** "", "deleted", "(removed)" and the like say a unit is gone. */
export const gone = (now: string): boolean =>
  /^\(?\s*(?:deleted|removed|gone|empty|blank|none|nothing)?\s*\)?\.?$/iu.test(now.trim());

/** What a unit of the draft holds, as a claim may name it. */
export interface Held {
  /** Each paragraph's text: a paragraph's own, a box's, a slide's every piece's. */
  readonly texts: readonly string[];
  /** A slide's title and its layout's name; none for any other unit. */
  readonly names: readonly string[];
  /** A box's bullets as a read counts them: every paragraph with text, and those at the top level. */
  readonly counts: readonly number[];
}

const shown = (ps: readonly ParagraphModel[]): ParagraphModel[] =>
  ps.filter((p) => plainText(p).trim() !== "");
function paragraphsOf(p: PieceModel): ParagraphModel[] {
  return [
    ...(p.text?.paragraphs ?? []),
    ...(p.table?.rows ?? []).flatMap((r) => r.cells.flatMap((c) => c.text.paragraphs)),
    ...p.children.flatMap(paragraphsOf),
  ];
}
const isTitle = (p: PieceModel): boolean =>
  p.placeholder?.type === "title" || p.placeholder?.type === "ctrTitle";

/** What the unit an anchor names holds in the draft, or null when the draft no longer has it. */
export function heldBy(view: DeckView, anchor: string): Held | null {
  const r = unitAt(bindDeckAnchors(view.state.deck, view.state.anchors), anchor as AnchorId);
  if (!r.ok) return null;
  const u = r.value;
  const of = (ps: readonly ParagraphModel[]): Held => {
    const s = shown(ps);
    return {
      texts: s.map(plainText),
      names: [],
      counts: [s.length, s.filter((p) => p.level === 1).length],
    };
  };
  switch (u.kind) {
    case "paragraph":
      return of(u.body.body.paragraphs.slice(u.paragraph, u.paragraph + 1));
    case "bullet_group":
      return of(u.body.body.paragraphs.slice(u.first, u.last + 1));
    case "cell":
      return of(u.body.body.paragraphs);
    case "notes":
      return of(u.body?.body.paragraphs ?? []);
    case "piece":
    case "member":
      return of(paragraphsOf(u.piece));
    case "slide": {
      const titles = u.slide.pieces
        .filter(isTitle)
        .flatMap((p) => shown(paragraphsOf(p)).map(plainText));
      const layout = layoutOf(view.state.deck, u.slide)?.name;
      return {
        texts: shown(u.slide.pieces.flatMap(paragraphsOf)).map(plainText),
        names: [...titles, ...(layout === undefined ? [] : [layout])],
        counts: [],
      };
    }
  }
}

const QUOTED = /["“]([^"”]+)["”]/gu;
const COUNT = /^(\d+) (?:bullets?|paragraphs?|points?)$/u;

/** Whether `now` is true of what the unit holds: whole, as its joined parts, or as the slide it names. */
export function meant(now: string, held: Held, more: readonly string[]): boolean {
  const texts = [...held.texts, ...more].map(plain).filter((t) => t !== "");
  const has = (p: string): boolean => {
    const x = plain(p);
    return x !== "" && texts.some((t) => t.includes(x));
  };
  if (has(now)) return true;
  // A slide is named by its title or its layout anywhere in `now`.
  if (held.names.some((n) => plain(n) !== "" && plain(now).includes(plain(n)))) return true;
  const parts = now.split(PARTS).filter((p) => p.trim() !== "");
  const counted = (p: string): boolean => {
    const n = COUNT.exec(plain(p))?.[1];
    return n !== undefined && held.counts.includes(Number(n));
  };
  const quotes = (p: string): string[] => [...p.matchAll(QUOTED)].map((m) => m[1] ?? "");
  return (
    parts.length > 0 &&
    parts.every((p) => has(p) || counted(p) || (quotes(p).length > 0 && quotes(p).every(has)))
  );
}
