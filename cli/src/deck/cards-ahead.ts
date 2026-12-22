// The cards typed above the first of their row (diff-row.ts): the row's change makes each right after that first card,
// as a row takes a piece after one of its own, and here their lines go above that card's, as they were typed, so the
// save's next pass gives every card of the row the place of its lines (line-order.ts).
import type { CopyLines } from "./copy-lines.ts";
import type { DeckBase, Layout } from "./folder.ts";
import type { Sent } from "./send.ts";

const depth = (l: string): number => l.search(/\S|$/u);
const anchorOf = (l: string): string => /^\s*\{([a-z0-9]+)\} /u.exec(l)?.[1] ?? "";

/** The line after the one at `i` and those deeper under it. */
function endOf(lines: readonly string[], i: number): number {
  const next = lines.findIndex((l, k) => k > i && depth(l) <= depth(lines[i] ?? ""));
  return next < 0 ? lines.length : next;
}

/** `lines` with those of the first `n` pieces new beside `first`, under its own, put above it. */
function lifted(lines: readonly string[], first: string, n: number, old: ReadonlySet<string>): readonly string[] {
  const at = lines.findIndex((l) => anchorOf(l) === first);
  if (at < 0) return lines;
  const up = new Set<number>();
  let made = 0;
  for (let i = endOf(lines, at); made < n && i < lines.length && depth(lines[i] ?? "") === depth(lines[at] ?? ""); i = endOf(lines, i)) {
    const a = anchorOf(lines[i] ?? "");
    if (a === "" || old.has(a)) continue;
    for (let k = i; k < endOf(lines, i); k++) up.add(k);
    made++;
  }
  return [...lines.slice(0, at), ...lines.filter((_, i) => up.has(i)), ...lines.filter((_, i) => i >= at && !up.has(i))];
}

/** `files`: the folder's files the save keeps lines of; any other is the layout's own. */
export function cardsAhead(base: DeckBase, layout: Layout, sent: Sent, files: ReadonlyMap<string, string>): CopyLines {
  const texts = new Map<string, string>();
  const old = new Set(base.pieces);
  for (const c of sent.written) {
    const file = layout.base.slides.find((s) => s.anchor === c.slide)?.file ?? "";
    for (const { first, n } of c.ahead ?? []) {
      const text = texts.get(file) ?? files.get(file) ?? layout.files.get(file)?.text;
      if (text !== undefined) texts.set(file, lifted(text.split("\n"), first, n, old).join("\n"));
    }
  }
  return { texts, again: new Set(texts.keys()) };
}
