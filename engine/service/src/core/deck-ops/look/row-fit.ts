// A row's words made to fit it (place `row` with `fit`). A row that takes one more piece keeps its span, so its pieces
// get narrower and words that fitted may run past them or break inside a word. Then every word of the row, the new
// piece's too, is written at one share of its size, in whole points, the largest at which all of them fit: headings
// stay larger than their text, and no piece's words are smaller than its neighbours'. Words that do not fit at
// SMALLEST points refuse the op, and nothing of it is written.
import type { FontMetricsSource, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, PlaceOp } from "@agentic-office/types";
import { bindDeckAnchors } from "../../anchors/deck-bind.ts";
import { attrOf, newEl, writeEl, type El } from "../../deck-write/el.ts";
import type { Item as ParaItem, Para } from "../../deck-write/para.ts";
import { pieceBody, unitAt } from "../../deck-write/units.ts";
import { brokenWord, layoutBody } from "../../fit/index.ts";
import type { DeckState } from "../../pieces/state.ts";
import { plainText } from "../../pieces/text.ts";
import { bodyRun, effectiveRun, type PieceModel, type SlideModel } from "../../pml/index.ts";
import { putParagraph } from "./paragraphs.ts";
import type { Item } from "./place.ts";
import { setRun } from "./sets.ts";
import type { LookWork } from "./work.ts";

/** Points under which words on a slide are hard to read, the least a flag asks for (pieces/shrink.ts). */
const SMALLEST = 12;

/** The paragraph with each run at `share` of its size, whole points; `base` is the size of a run that states none. */
export function atShare(para: Para, base: number, share: number): Para {
  if (share >= 1) return para;
  const size = (rPr: El | null): El => {
    const el = rPr ?? newEl(`${para.pfx}rPr`);
    const own = Number(attrOf(el, "sz") ?? base * 100);
    return setRun(el, { sz: Math.floor((own * share) / 100 + 1e-6) * 100 }, para.pfx);
  };
  const items = para.items.map((x): ParaItem => {
    if (x.kind === "run") return { ...x, rPr: size(x.rPr), raw: null };
    if (x.props === undefined) return x;
    const rPr = size(x.props.rPr);
    const raw = `${x.props.before}${writeEl(rPr)}${x.props.after}`;
    return { ...x, raw, props: { ...x.props, rPr } };
  });
  return { ...para, items, end: para.end === null ? null : size(para.end) };
}

/** The words of the row's own pieces written at the batch's share. */
export function shareRow(w: LookWork, items: readonly Item[], id: OpId): void {
  if (w.share >= 1) return;
  for (const { u } of items) {
    const loc = pieceBody(w.d.bound, u.slide, u.index, u.path, u.piece);
    if (loc === null) continue;
    loc.body.paragraphs.forEach((_, p) => {
      const base = bodyRun(w.state.deck, u.slide, loc.at, p).sizePt;
      putParagraph(w, loc, p, atShare(w.d.body(loc).at(p).para, base, w.share), id);
    });
  }
}

interface Worded {
  readonly deck: DeckState["deck"];
  readonly slide: SlideModel;
  readonly path: readonly number[];
  readonly piece: PieceModel;
}

/** The pieces of `anchors` that hold words, in the deck `s`. */
function worded(s: DeckState, anchors: readonly AnchorId[]): Worded[] {
  const bound = bindDeckAnchors(s.deck, s.anchors);
  return anchors.flatMap((a) => {
    const r = unitAt(bound, a);
    if (!r.ok || (r.value.kind !== "piece" && r.value.kind !== "member")) return [];
    const { slide, path, piece } = r.value;
    const words = piece.text?.paragraphs.some((p) => plainText(p).trim() !== "") ?? false;
    return words ? [{ deck: s.deck, slide, path, piece }] : [];
  });
}

/** How a piece's words at `share` of their size lie in it: surely inside, inside as measured, none broken inside. */
function lies(
  x: Worded,
  fonts: FontMetricsSource,
  share: number,
): { readonly sure: boolean; readonly inside: boolean; readonly whole: boolean } {
  const body = x.piece.text;
  const l =
    body === null
      ? null
      : layoutBody(body, x.piece.box, x.deck, x.slide, { piece: x.path }, fonts, {
          scale: share * 100,
        });
  if (body === null || l === null || l.status === "not_computed")
    return { sure: true, inside: true, whole: true };
  return {
    sure: l.status === "fits",
    inside: l.needs <= l.has,
    whole: body.paragraphs.every((p, i) => brokenWord(plainText(p), l.counts[i] ?? []) === null),
  };
}

const sizesOf = (x: Worded): number[] =>
  (x.piece.text?.paragraphs ?? []).flatMap((p, i) =>
    p.runs.map((_, r) => effectiveRun(x.deck, x.slide, { piece: x.path }, i, r).sizePt),
  );

export interface Written {
  readonly next: DeckState;
  readonly made: readonly { readonly anchor: AnchorId }[];
}

/**
 * The op's outcome with the row's words at the largest share at which all fit, `at(share)` writing it; the refusal
 * where they fit at none. A row whose own words were not sure to fit before, or broke inside a word, is not held to
 * more than it was.
 */
export function fitted<T extends (Written & { readonly ok: true }) | { readonly ok: false }>(
  draft: DeckState,
  row: { readonly op: PlaceOp; readonly index: number },
  fonts: FontMetricsSource,
  at: (share: number) => T,
): T | RefusalReason {
  const own = row.op.targets.map((t) => t.anchor);
  const was = worded(draft, own).map((x) => lies(x, fonts, 1));
  const [sure, whole] = [was.every((x) => x.sure), was.every((x) => x.whole)];
  const full = at(1);
  if (!full.ok) return full;
  const pieces = (r: Written): Worded[] => worded(r.next, [...own, ...r.made.map((m) => m.anchor)]);
  const all = pieces(full);
  const fits = (xs: readonly Worded[], share: number): boolean =>
    xs.every((x) => {
      const l = lies(x, fonts, share);
      return (sure ? l.sure : l.inside) && (l.whole || !whole);
    });
  if (fits(all, 1)) return full;
  const sizes = all.flatMap(sizesOf);
  const [top, least] = [Math.max(...sizes), Math.min(...sizes)];
  for (let t = Math.ceil(top) - 1; Math.floor((least * t) / top + 1e-6) >= SMALLEST; t--) {
    if (!fits(all, t / top)) continue;
    const r = at(t / top);
    if (!r.ok || fits(pieces(r), 1)) return r;
  }
  const n = own.length;
  return {
    code: "invalid_input",
    issues: [
      {
        path: `ops[${row.index}].row.add`,
        problem: `a row of ${n} with ${row.op.row?.add.length ?? 0} more is too narrow for its pieces' words, at ${SMALLEST} pt too`,
        expected:
          "fewer words in the row's pieces and the new one, or the new piece at a box of its own (`x … y … w … h …`)",
        didYouMean: null,
      },
    ],
  };
}
