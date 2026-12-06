// A duplicate's `replace` items: applied to the copy only, after it exists, each to every place its `expect`
// occurs in the copy's text, titles, bodies, group members, table cells and notes, by the word diff of
// core/deck-write's replace_words, so unchanged words keep their runs. An item found nowhere on the copy refuses the
// batch with expected_text_mismatch. Where items overlap, the earlier one wins.
import type { RefusalReason } from "@agentic-office/contracts";
import { closestMiss } from "@agentic-office/contracts/fold";
import { escapeAll, quoteOf } from "@agentic-office/contracts/marks";
import type { AnchorId, ReplaceWords, SlideOp } from "@agentic-office/types";
import type { BoundDeck } from "../../anchors/deck-bind.ts";
import { spansOf } from "../../deck-write/expect.ts";
import {
  cellBody,
  notesBody,
  paragraphAnchor,
  pieceBody,
  type BodyLoc,
} from "../../deck-write/units.ts";
import { plainText } from "../../pieces/text.ts";
import type { PieceModel, SlideModel } from "../../pml/index.ts";

type Items = Extract<SlideOp, { op: "duplicate_slide" }>["replace"];

/** Every text body of a slide: its pieces' at any depth, its table cells', then its notes. */
export function bodiesOf(bound: BoundDeck, slide: SlideModel, index: number): BodyLoc[] {
  const out: BodyLoc[] = [];
  const walk = (pieces: readonly PieceModel[], path: readonly number[]): void =>
    pieces.forEach((p, i) => {
      const at = [...path, i];
      const own = pieceBody(bound, slide, index, at, p);
      if (own !== null) out.push(own);
      p.table?.rows.forEach((row, r) =>
        row.cells.forEach((_, c) => {
          const cell = cellBody(bound, slide, index, at, p, [r, c]);
          if (cell !== null) out.push(cell);
        }),
      );
      walk(p.children, at);
    });
  walk(slide.pieces, []);
  const notes = notesBody(bound, slide, index);
  if (notes !== null) out.push(notes);
  return out;
}

/** Text as the notation reads it literally, its atoms (fields, breaks, equations) left as atoms. */
function literal(text: string): string {
  return text
    .split(/(⟦[^⟧]*⟧|↵)/u)
    .map((part, k) => (k % 2 === 1 ? part : escapeAll(part)))
    .join("");
}

interface Hit {
  readonly from: number;
  readonly to: number;
  readonly replace: string;
}

/** The spans each item claims in one paragraph's text, an earlier item's first. */
function hitsIn(
  text: string,
  items: readonly { want: string; replace: string }[],
  found: boolean[],
): Hit[] {
  const hits: Hit[] = [];
  items.forEach((it, k) => {
    for (const s of spansOf(text, it.want, false)) {
      found[k] = true;
      if (!hits.some((h) => s.from < h.to && h.from < s.to))
        hits.push({ ...s, replace: it.replace });
    }
  });
  return hits.sort((a, b) => a.from - b.from);
}

/** One replace_words per paragraph that holds an item, over the run of text from its first hit to its last. */
function opFor(text: string, hits: readonly Hit[], anchor: AnchorId): ReplaceWords {
  const from = hits[0]?.from ?? 0;
  const to = hits.at(-1)?.to ?? 0;
  let replace = "";
  let at = from;
  for (const h of hits) {
    replace += literal(text.slice(at, h.from)) + h.replace;
    at = h.to;
  }
  const range = text.slice(from, to);
  const occurrence = spansOf(text, range, true).findIndex((s) => s.from === from) + 1;
  return { op: "replace_words", anchor, expect: literal(range), replace, occurrence, exact: true };
}

/** The copy's replace_words, or the refusal of an item that is not on it. */
export function replaceOps(
  bound: BoundDeck,
  copy: SlideModel,
  index: number,
  items: Items,
  source: AnchorId,
): ReplaceWords[] | RefusalReason {
  const wants: { want: string; replace: string }[] = [];
  for (const [k, it] of items.entries()) {
    const q = quoteOf(it.expect, `replace[${k}].expect`);
    if (!q.ok) return { code: "invalid_input", issues: [q.issue] };
    wants.push({ want: q.value, replace: it.replace });
  }
  const found = wants.map(() => false);
  const ops: ReplaceWords[] = [];
  const texts: string[] = [];
  for (const b of bodiesOf(bound, copy, index))
    b.body.paragraphs.forEach((para, p) => {
      const text = plainText(para);
      texts.push(text);
      const hits = hitsIn(text, wants, found);
      if (hits.length > 0) ops.push(opFor(text, hits, paragraphAnchor(bound, b, p)));
    });
  const missing = found.indexOf(false);
  const item = items[missing];
  if (item === undefined) return ops;
  const all = texts.filter((t) => t.trim() !== "").join("\n");
  return {
    code: "expected_text_mismatch",
    anchor: source,
    expect: item.expect,
    blockText: all,
    closest: closestMiss(all, item.expect),
    elsewhere: [],
  };
}
