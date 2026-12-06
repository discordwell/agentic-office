// An edit by text (targets anchor_or_text): with no anchor, `expect` must occur exactly once in the text a reader
// sees on the slide `slide` names, or in the whole deck, notes and tables included. None is text_not_found with the
// three closest spans, as closestMiss finds them in each searched paragraph; several is text_matches_several with
// every occurrence, its anchor, slide, role and the words around it. The slide number is the draft's own: the
// session maps a number from an older base first.
import type { RefusalReason, TextMatch } from "@agentic-office/contracts";
import { closestMiss, foldMap } from "@agentic-office/contracts/fold";
import type { ReplaceWords } from "@agentic-office/types";
import type { PieceModel, SlideModel } from "../pml/index.ts";
import { plainText } from "../pieces/text.ts";
import { pieceLabel } from "../pieces/views.ts";
import { spansOf } from "./expect.ts";
import type { TextTarget } from "./target.ts";
import { cellBody, nameOf, notesBody, paragraphAnchor, pieceBody, type BodyLoc } from "./units.ts";
import type { DeckWork } from "./work.ts";

interface Hit {
  readonly target: TextTarget;
  readonly role: string;
  readonly text: string;
  readonly from: number;
  readonly to: number;
}

function bodiesOf(w: DeckWork, slide: SlideModel, index: number): { loc: BodyLoc; role: string }[] {
  const out: { loc: BodyLoc; role: string }[] = [];
  const visit = (pieces: readonly PieceModel[], path: readonly number[]): void =>
    pieces.forEach((p, i) => {
      const at = [...path, i];
      if (p.kind === "chart" || p.kind === "smartart" || p.alternate) return;
      const body = pieceBody(w.bound, slide, index, at, p);
      if (body !== null) out.push({ loc: body, role: pieceLabel(p, nameOf(w.bound, slide, p)) });
      p.table?.rows.forEach((row, r) =>
        row.cells.forEach((_, c) => {
          const cell = cellBody(w.bound, slide, index, at, p, [r, c]);
          if (cell !== null) out.push({ loc: cell, role: "table cell" });
        }),
      );
      visit(p.children, at);
    });
  visit(slide.pieces, []);
  const notes = notesBody(w.bound, slide, index);
  if (notes !== null) out.push({ loc: notes, role: "notes" });
  return out;
}

const CONTEXT = 20;
const match = (h: Hit, slide: number): TextMatch => ({
  anchor: h.target.anchor,
  slide,
  role: h.role,
  before: h.text.slice(Math.max(0, h.from - CONTEXT), h.from),
  match: h.text.slice(h.from, h.to),
  after: h.text.slice(h.to, h.to + CONTEXT),
});

export function findByText(
  w: DeckWork,
  op: ReplaceWords,
  index: number,
): { ok: true; target: TextTarget; occurrence: number } | { ok: false; reason: RefusalReason } {
  const slides = w.state.deck.slides;
  const picked =
    op.slide === undefined
      ? slides.map((s, i) => [s, i] as const)
      : slides.flatMap((s, i) => (i + 1 === op.slide ? [[s, i] as const] : []));
  const hits: (Hit & { slide: number; occurrence: number })[] = [];
  for (const [slide, i] of picked)
    for (const { loc, role } of bodiesOf(w, slide, i))
      loc.body.paragraphs.forEach((para, p) => {
        const text = plainText(para);
        spansOf(text, op.expect, op.exact === true).forEach((s, k) => {
          const anchor = paragraphAnchor(w.bound, loc, p);
          const kind =
            anchor === loc.holder
              ? loc.cell !== null
                ? "cell"
                : loc.path.length > 1
                  ? "member"
                  : "piece"
              : "paragraph";
          hits.push({
            target: { anchor, loc, p, kind },
            role,
            text,
            ...s,
            slide: i + 1,
            occurrence: k + 1,
          });
        });
      });
  const where = op.slide ?? null;
  const only = hits.length === 1 ? hits[0] : undefined;
  if (only !== undefined) return { ok: true, target: only.target, occurrence: only.occurrence };
  if (hits.length > 1)
    return {
      ok: false,
      reason: {
        code: "text_matches_several",
        index,
        expect: op.expect,
        candidates: [],
        deck: { slide: where, matches: hits.map((h) => match(h, h.slide)) },
      },
    };
  const near = closestIn(w, picked, op.expect);
  const best = near[0];
  return {
    ok: false,
    reason: {
      code: "text_not_found",
      index,
      expect: op.expect,
      closest:
        best === undefined
          ? null
          : { anchor: best.match.anchor, text: best.match.match, differs: best.differs },
      notSearched: slides.reduce(
        (n, s) => n + s.pieces.filter((p) => p.kind === "chart" || p.kind === "smartart").length,
        0,
      ),
      deck: { slide: where, closest: near.map((m) => m.match) },
    },
  };
}

/** How many folded characters of `expect` a miss's text holds from either end; Word's by-text ranks by the same. */
function matched(text: string, expect: string): number {
  const a = foldMap(text).folded;
  const b = foldMap(expect).folded;
  let pre = 0;
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++;
  let suf = 0;
  while (suf < a.length && suf < b.length && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++;
  return Math.max(pre, suf);
}

const CLOSEST = 3;

/** The searched paragraphs' texts nearest to `expect`, nearest first and then in deck order. */
function closestIn(
  w: DeckWork,
  picked: readonly (readonly [SlideModel, number])[],
  expect: string,
): { match: TextMatch; differs: string }[] {
  const out: { match: TextMatch; differs: string; score: number }[] = [];
  for (const [slide, i] of picked)
    for (const { loc, role } of bodiesOf(w, slide, i))
      loc.body.paragraphs.forEach((para, p) => {
        const text = plainText(para);
        const miss = closestMiss(text, expect);
        if (miss === null) return;
        const from = Math.max(0, text.indexOf(miss.text));
        const hit = {
          target: { anchor: paragraphAnchor(w.bound, loc, p), loc, p, kind: "paragraph" as const },
          role,
          text,
          from,
          to: from + miss.text.length,
        };
        out.push({
          match: match(hit, i + 1),
          differs: miss.differs,
          score: matched(miss.text, expect),
        });
      });
  return out
    .map((x, k) => ({ ...x, k }))
    .sort((a, b) => b.score - a.score || a.k - b.k)
    .slice(0, CLOSEST)
    .map(({ match: m, differs }) => ({ match: m, differs }));
}
