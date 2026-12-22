// A copied slide file: a second file whose head names a slide that stays is a copy of it, written as deck.slides
// duplicate, which keeps every piece, picture and group of the slide. The words changed on the copy's lines go with
// the duplicate as its replacements where they stand on that line alone; its other changes follow, each on its own
// line, in the same save (copies.ts).
import { foldMap } from "@agentic-office/contracts/fold";
import { matchText } from "@agentic-office/contracts/marks";
import { allPieces, type SlideDoc } from "@agentic-office/service/ao/deck";
import { parasOf } from "./cell-paras.ts";
import { change, q, type Change } from "./change.ts";
import { newToken } from "./new-slide.ts";

/** Every anchored line's words in a slide doc, by anchor: a piece's own words, its paragraphs, its cells. */
function wordsOf(doc: SlideDoc): Map<string, string> {
  const out = new Map<string, string>();
  for (const p of allPieces(doc.pieces)) {
    if (p.anchor !== null && p.text !== null) out.set(p.anchor, p.text);
    for (const x of p.paras) if (x.anchor !== null) out.set(x.anchor, x.text);
    for (const r of p.rows)
      for (const c of r.cells) if (c.anchor !== null) out.set(c.anchor, c.text);
  }
  for (const x of doc.notes?.paras ?? []) if (x.anchor !== null) out.set(x.anchor, x.text);
  return out;
}

/** A slide doc as its lines read without their words or line numbers. */
const shapeOf = (doc: SlideDoc): string =>
  JSON.stringify(doc, function (this: Record<string, unknown>, k: string, v: unknown) {
    if (k === "line" || k === "last") return undefined;
    return k === "text" && "anchor" in this ? undefined : v;
  });

const folded = (t: string): string => foldMap(matchText(t)).folded;
/** Whether a duplicate's replacement may hold a line's words: one paragraph's, with no mark, link, field or break. */
const isPlain = (t: string): boolean => matchText(t) === t && !/[⟦↵⇥]/u.test(t) && parasOf(t).length === 1;

/** A line of the copy whose words changed, and whether its duplicate writes them, on that line and no other. */
interface Changed {
  readonly was: string;
  readonly is: string;
  readonly carried: boolean;
}

/**
 * The lines of the copy whose words changed. A duplicate's replacement goes to every place that holds its old words, in
 * a longer word or number too, so it carries plain words that stand once on the slide.
 */
function changedOn(original: SlideDoc, copy: SlideDoc): Changed[] {
  const before = wordsOf(original);
  const all = [...before.values()].map(folded);
  const once = (t: string): boolean =>
    all.reduce((n, x) => n + x.split(folded(t)).length - 1, 0) === 1;
  return [...wordsOf(copy)].flatMap(([a, is]) => {
    const was = before.get(a);
    if (was === undefined || was === is) return [];
    return [{ was, is, carried: was.trim() !== "" && isPlain(was) && isPlain(is) && once(was) }];
  });
}

/** Whether a copy asks only what its duplicate writes: its lines the original's, but for words the duplicate carries. */
export const onlyWords = (original: SlideDoc, copy: SlideDoc): boolean =>
  shapeOf(original) === shapeOf(copy) && changedOn(original, copy).every((c) => c.carried);

export function copyChange(
  file: string,
  of: { readonly anchor: string; readonly title: string },
  original: SlideDoc,
  copy: SlideDoc,
): Change {
  const replace = changedOn(original, copy).flatMap((c) =>
    c.carried ? [{ expect: c.was, replace: c.is }] : [],
  );
  // The copy's other lines, changed, added or deleted, are written once the slide is copied (copies.ts).
  return change(
    { file, line: 1 },
    `slide {${of.anchor}} copied${replace.length === 0 ? "" : `, with ${replace.map((r) => `${q(r.expect)} → ${q(r.replace)}`).join(", ")}`}`,
    "deck.slides",
    { duplicate: of.anchor, expect: of.title, replace },
    [of.anchor],
    newToken(file),
  );
}
