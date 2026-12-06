// Several items of one call on one text, as Word's batch allows them: a paragraph or a chart text that more than
// one replace, or more than one span format, names. Each item finds its passage in the text as the batch found it,
// as its expect and occurrence say, and the items apply together as one edit of that text would. Passages that
// meet are batch_overlap, which names the words that cover both.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { DeckWork, Passage, Passages } from "./work.ts";

export interface Span {
  readonly from: number;
  readonly to: number;
}

/** Where an op finds its passage: the text before the batch, or `now` when no op has written it yet. */
export function textBefore(w: DeckWork, key: string, now: string): string {
  return w.passages.get(key)?.before ?? now;
}

const meet = (a: Span, b: Span): boolean =>
  a.from === a.to && b.from === b.to ? a.from === b.from : a.from < b.to && b.from < a.to;

type Placed =
  | { readonly ok: true; readonly span: Span }
  | { readonly ok: false; readonly reason: RefusalReason };

/**
 * Claims passage `span` of the text under `key` for op `index`: the first op claims the text, and a later op of the
 * same kind shares it. Returns where the passage stands now, after what earlier passages wrote before it.
 */
export function placed(
  w: DeckWork,
  at: { readonly key: string; readonly kind: Passages["kind"]; readonly anchor: AnchorId },
  span: Span,
  index: number,
): Placed {
  const had = w.passages.get(at.key);
  if (had?.kind !== at.kind) {
    const clash = w.claim(at.key, index, at.anchor);
    return clash === null ? { ok: true, span } : { ok: false, reason: clash };
  }
  const hit = had.taken.find((p) => meet(p, span));
  if (hit !== undefined) {
    const cover = had.before.slice(Math.min(hit.from, span.from), Math.max(hit.to, span.to));
    return {
      ok: false,
      reason: { code: "batch_overlap", first: hit.op, second: index, anchor: at.anchor, cover },
    };
  }
  const shift = had.taken.reduce(
    (n, p) => (p.to <= span.from ? n + p.words.length - (p.to - p.from) : n),
    0,
  );
  return { ok: true, span: { from: span.from + shift, to: span.to + shift } };
}

/** Records the passage an op wrote, once it has planned; returns every passage of that text. */
export function took(
  w: DeckWork,
  key: string,
  kind: Passages["kind"],
  before: string,
  passage: Passage,
): Passages {
  const had = w.passages.get(key);
  if (had !== undefined) {
    had.taken.push(passage);
    return had;
  }
  const made = { kind, before, taken: [passage] };
  w.passages.set(key, made);
  return made;
}

/** The text before the batch with every passage's words in place. */
export function composed(p: Passages): string {
  let out = p.before;
  // From the end, the longer of two passages that start together first, so each offset still names the text before.
  for (const x of [...p.taken].sort((a, b) => b.from - a.from || b.to - a.to))
    out = out.slice(0, x.from) + x.words + out.slice(x.to);
  return out;
}
