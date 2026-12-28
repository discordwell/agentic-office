// The links a save takes off with a slide it deletes: a line that leads to that slide is held in the file read back once
// its words are, with no link on them, as the receipt says where each was (told.ts takenOff).
import type { InlineToken } from "@agentic-office/contracts";
import type { DeckBase } from "./folder.ts";

/** The parts of the slides `was` holds and `now` does not, `slide3.xml`, as a link to each shows them. */
export function partsGone(was: DeckBase, now: DeckBase): ReadonlySet<string> {
  const stand = new Set(now.slides.map((s) => s.anchor));
  return new Set(was.slides.flatMap((s) => (stand.has(s.anchor) || s.part === "" ? [] : [s.part])));
}

/** A line's words with the links to `gone` taken off them. */
export function unlinked(tokens: readonly InlineToken[], gone: ReadonlySet<string>): readonly InlineToken[] {
  if (gone.size === 0) return tokens;
  return tokens.flatMap((t) => (t.t === "link" && gone.has(t.target) ? t.children : [t])).reduce<InlineToken[]>((out, t) => {
    const last = out.at(-1);
    const joins = last?.t === "text" && t.t === "text" && JSON.stringify({ ...last, text: "" }) === JSON.stringify({ ...t, text: "" });
    return joins ? [...out.slice(0, -1), { ...last, text: last.text + t.text }] : [...out, t];
  }, []);
}
