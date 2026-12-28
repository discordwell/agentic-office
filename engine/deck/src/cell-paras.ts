// A cell's words of several paragraphs, ` ¶ ` between them in its line: one edit a paragraph whose words change, since
// an edit's words stay inside one paragraph, and where the line has more paragraphs or fewer than the cell, one insert
// that says which stay and holds the new ones, each written in the look of the paragraph beside it.
import { breaksOf, matchText, PARAGRAPH_BREAK } from "@agentic-office/contracts/marks";
import { paragraphEdits, wordEdit } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change } from "./change.ts";
import { withEmphasis } from "./emphasis.ts";
import { wordsChanged } from "./links.ts";

/** A cell's paragraphs as its line has them, a \¶ in its words left as it is. */
export function parasOf(text: string): string[] {
  const parts = breaksOf(text).split(PARAGRAPH_BREAK);
  return parts.length === 1 ? parts : parts.map((x) => x.trim());
}

/** For each index of `now`, the index in `was` of the same paragraph: a longest run of paragraphs alike in both. */
function alike(was: readonly string[], now: readonly string[]): (number | null)[] {
  const best = [...was, ""].map(() => [...now, ""].map(() => 0));
  const at = (i: number, k: number): number => best[i]?.[k] ?? 0;
  for (let i = was.length - 1; i >= 0; i--)
    for (let k = now.length - 1; k >= 0; k--)
      (best[i] ?? [])[k] = was[i] === now[k] ? at(i + 1, k + 1) + 1 : Math.max(at(i + 1, k), at(i, k + 1));
  const out: (number | null)[] = now.map(() => null);
  for (let i = 0, k = 0; i < was.length && k < now.length; ) {
    if (was[i] === now[k]) out[k++] = i++;
    else if (at(i + 1, k) >= at(i, k + 1)) i++;
    else k++;
  }
  return out;
}

/**
 * For each paragraph of `now`, the one of `was` it is, as it was or in other words, or null for a new one: those
 * alike, then between two of them the others in their order. An empty paragraph has no words an edit could find.
 */
function pairsOf(was: readonly string[], now: readonly string[]): (number | null)[] {
  const pairs = alike(was, now);
  let from = 0;
  for (let k = 0; k < now.length; k++) {
    const own = pairs[k];
    if (own != null) {
      from = own + 1;
      continue;
    }
    const next = pairs.slice(k).find((x) => x != null) ?? was.length;
    const free = was.findIndex((x, i) => i >= from && i < next && x !== "");
    if (free < 0) continue;
    pairs[k] = free;
    from = free + 1;
  }
  return pairs;
}

/** The changes that turn a cell's words, as its line gave them, to those its line gives now. */
export function cellEdit(
  at: At,
  anchor: string,
  slide: string,
  [before, after]: readonly [string, string],
): Change[] {
  const [was, now] = [parasOf(before), parasOf(after)];
  const said = (x: string, y: string): string => `{${anchor}}: ${x === "" ? q(y) : wordsChanged(x, y)}`;
  const insert = (from: string, where: "start" | "all", blocks: readonly object[]): Change =>
    change(at, said(from, after), "doc.insert", { anchor, where, blocks }, [anchor], slide);
  const edit = ([x, y]: readonly [string, string], op: object | null): Change =>
    change(at, said(x, y), "doc.edit", { anchor, ...op }, [anchor], slide);
  if (was.every((x) => x === "")) return [insert(before, "start", now.map((text) => ({ text })))];
  if (was.length === 1 && now.length === 1)
    return withEmphasis(at, anchor, slide, [before, after], [edit([before, after], wordEdit(before, after))]);
  const pairs = pairsOf(was, now);
  const turned = was.map((x, i) => {
    const k = pairs.indexOf(i);
    return k < 0 ? x : (now[k] ?? "");
  });
  const edits = paragraphEdits(was, turned).map((x) =>
    edit([was[x.paragraph] ?? "", turned[x.paragraph] ?? ""], x.edit),
  );
  if (was.length === now.length && pairs.every((i, k) => i === k)) return edits;
  const blocks = now.map((text, k) => {
    const i = pairs[k];
    return i == null ? { text } : { text: matchText(text), keep: i + 1 };
  });
  return [...edits, insert(turned.join(" ¶ "), "all", blocks)];
}
