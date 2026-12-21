// The paragraph a words or span-format op writes: a paragraph, or a piece or table cell that holds one paragraph and so
// stands for it, or the one of its paragraphs that holds the quote. Text inside a chart, SmartArt, OLE object or
// alternate content is read only; any other unit is the wrong unit.
import type { AnchorCandidate, Capability, RefusalReason } from "@agentic-office/contracts";

type Tool = NonNullable<Extract<RefusalReason, { code: "wrong_unit" }>["tool"]>;
import type { AnchorId, DeckNodeKind } from "@agentic-office/types";
import { plainText } from "../pieces/text.ts";
import { spansOf } from "./expect.ts";
import {
  kindOf,
  no,
  ok,
  paragraphAnchor,
  unitAt,
  type BodyLoc,
  type Resolved,
  type Unit,
} from "./units.ts";
import type { DeckWork } from "./work.ts";

export interface TextTarget {
  readonly anchor: AnchorId;
  readonly loc: BodyLoc;
  readonly p: number;
  readonly kind: DeckNodeKind;
}

/** The words an op quotes, and which of their occurrences in its unit it means. */
export interface Quote {
  readonly expect: string;
  readonly occurrence: number | undefined;
  /** The op's own: look-alike characters are told apart. */
  readonly exact: boolean;
}

/** The paragraph a quote is in, and which occurrence of it there the op means. */
export interface Quoted {
  readonly target: TextTarget;
  readonly occurrence: number | undefined;
}

const WANTS = "a paragraph, a table cell, or a piece that holds one paragraph";

const READ_ONLY: Readonly<
  Partial<
    Record<
      string,
      { why: "chart" | "smartart" | "media" | "ole" | "ink"; capability: Capability | null }
    >
  >
> = {
  chart: { why: "chart", capability: "chart_data" },
  smartart: { why: "smartart", capability: "smartart_text" },
  media: { why: "media", capability: null },
  ole: { why: "ole", capability: null },
  ink: { why: "ink", capability: null },
};

/**
 * A cell or piece of several paragraphs stands for the one of them that holds the quote, so each item of a call on it
 * writes the paragraph its own words are in. A quote in several is named by its occurrence, counted through the
 * paragraphs in order as through one text of them, which then counts within the paragraph that holds it. A quote in
 * none, or in several with no occurrence among them, is the wrong unit.
 */
function holding(w: DeckWork, u: Unit, loc: BodyLoc, q: Quote): Resolved<Quoted> {
  const counts = loc.body.paragraphs.map((para) =>
    q.expect === "" ? 0 : spansOf(plainText(para), q.expect, q.exact).length,
  );
  const hits = counts.flatMap((n, k) => (n > 0 ? [k] : []));
  const at = (p: number, occurrence: number | undefined): Resolved<Quoted> =>
    ok({
      target: { anchor: paragraphAnchor(w.bound, loc, p), loc, p, kind: "paragraph" },
      occurrence,
    });
  const [p, ...more] = hits;
  if (p !== undefined && more.length === 0) return at(p, q.occurrence);
  let left = q.occurrence ?? 0;
  for (const [k, n] of counts.entries()) {
    if (left >= 1 && left <= n) return at(k, left);
    left -= n;
  }
  return no(wrongUnit(u, WANTS, null));
}

/**
 * The one paragraph of a piece or cell, under its own anchor where it has one, as a paragraph a save made in an empty
 * cell does: the op then declares the unit the anchors name. Else the piece or cell stands for it.
 */
function only(w: DeckWork, loc: BodyLoc, kind: DeckNodeKind): TextTarget {
  const anchor = paragraphAnchor(w.bound, loc, 0);
  return { anchor, loc, p: 0, kind: anchor === loc.holder ? kind : "paragraph" };
}

export function wrongUnit(
  u: Unit,
  wants: string,
  tool: string | null,
  s: AnchorCandidate | null = null,
): RefusalReason {
  return {
    code: "wrong_unit",
    anchor: u.anchor,
    is: kindOf(u),
    wants,
    tool: tool as Tool | null,
    suggestion: s,
  };
}

export function textTarget(w: DeckWork, anchor: AnchorId, q: Quote): Resolved<Quoted> {
  const r = unitAt(w.bound, anchor);
  if (!r.ok) return r;
  const u = r.value;
  const one = (target: TextTarget): Resolved<Quoted> => ok({ target, occurrence: q.occurrence });
  if (u.kind === "paragraph")
    return one({ anchor, loc: u.body, p: u.paragraph, kind: "paragraph" });
  if (u.kind === "cell")
    return u.body.body.paragraphs.length === 1 ? one(only(w, u.body, "cell")) : holding(w, u, u.body, q);
  if (u.kind !== "piece" && u.kind !== "member") {
    const tool =
      u.kind === "slide" ? "deck.slides" : u.kind === "bullet_group" ? "deck.bullets" : null;
    return no(wrongUnit(u, WANTS, tool));
  }
  if (u.piece.alternate)
    return no({ code: "read_only_piece", anchor, why: "alternate_content", capability: null });
  const ro = READ_ONLY[u.piece.kind];
  if (ro !== undefined)
    return no({ code: "read_only_piece", anchor, why: ro.why, capability: ro.capability });
  if (u.body === null)
    return no(wrongUnit(u, WANTS, u.piece.kind === "picture" ? "deck.picture" : null));
  if (u.body.body.paragraphs.length === 1) return one(only(w, u.body, u.kind));
  return holding(w, u, u.body, q);
}
