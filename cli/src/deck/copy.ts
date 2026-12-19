// A copied slide file: a second file whose head names a slide that stays is a copy of it, written as deck.slides
// duplicate, which keeps every piece, picture and group of the slide. The words changed on the copy's lines go with
// the duplicate as its replacements; its other changes follow in the same save (copies.ts).
import { allPieces, type SlideDoc } from "@agentic-office/service/ao/deck";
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

/**
 * Whether a copy asks only what its duplicate writes: its lines the original's, words changed on lines whose words
 * were not blank.
 */
export function onlyWords(original: SlideDoc, copy: SlideDoc): boolean {
  const was = wordsOf(original);
  return (
    shapeOf(original) === shapeOf(copy) &&
    [...wordsOf(copy)].every(([a, t]) => was.get(a) === t || (was.get(a) ?? "").trim() !== "")
  );
}

export function copyChange(
  file: string,
  of: { readonly anchor: string; readonly title: string },
  original: SlideDoc,
  copy: SlideDoc,
): Change {
  const [before, after] = [wordsOf(original), wordsOf(copy)];
  const replace: { expect: string; replace: string }[] = [];
  for (const [a, text] of after) {
    const was = before.get(a);
    if (was !== undefined && was !== text && was.trim() !== "")
      replace.push({ expect: was, replace: text });
  }
  // Lines added or deleted on the copy are written once the slide is copied (copies.ts).
  return change(
    { file, line: 1 },
    `slide {${of.anchor}} copied${replace.length === 0 ? "" : `, with ${replace.map((r) => `${q(r.expect)} → ${q(r.replace)}`).join(", ")}`}`,
    "deck.slides",
    { duplicate: of.anchor, expect: of.title, replace },
    [of.anchor],
    newToken(file),
  );
}
