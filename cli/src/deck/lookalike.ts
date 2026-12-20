// Characters that only look like one of the folder's own marks (⍽ a no-break space, ↵ a line break, ⇥ a tab), typed on
// a line the deck's folder did not hold: a save writes them as typed, so the receipt names each with the mark it looks
// like. A character the deck already holds is its own and is not named.

/** What a look-alike is taken for: the mark and what it writes. */
const NO_BREAK = "ao's mark for a no-break space is ⍽";
const BREAK = "ao's mark for a line break is ↵";
const TAB = "ao's mark for a tab is ⇥";

/** The APL signs beside ⍽, U+2336 to U+237C. */
const APL = Array.from({ length: 0x237c - 0x2336 + 1 }, (_, i) => String.fromCodePoint(0x2336 + i));

/** The APL signs, an open box and a bottom bracket like ⍽; arrows like ↵ and like ⇥. */
const LIKE: ReadonlyMap<string, string> = new Map([
  ...[...APL, "␣", "⎵"].map((c) => [c, NO_BREAK] as const),
  ...[..."↲↩⏎⮐"].map((c) => [c, BREAK] as const),
  ...[..."⇤↹⭾⇢"].map((c) => [c, TAB] as const),
]);

/** Lines named a character, before "and N more". */
const LISTED = 3;

const code = (c: string): string =>
  `U+${(c.codePointAt(0) ?? 0).toString(16).toUpperCase().padStart(4, "0")}`;

/**
 * The receipt's lines for the look-alikes the agent's files hold on lines the folder did not hold, one a character
 * with where it stands; none when there are none.
 */
export function lookalikeLines(
  mine: ReadonlyMap<string, string>,
  base: Readonly<Record<string, string>>,
): string[] {
  const own = new Set([...Object.values(base).join("")].filter((c) => LIKE.has(c)));
  const at = new Map<string, string[]>();
  for (const [file, text] of mine) {
    const was = new Set((base[file] ?? "").split("\n"));
    text.split("\n").forEach((line, i) => {
      if (was.has(line)) return;
      for (const c of new Set([...line].filter((x) => LIKE.has(x) && !own.has(x))))
        at.set(c, [...(at.get(c) ?? []), `${file} line ${i + 1}`]);
    });
  }
  const lines = [...at].map(([c, where]) => {
    const more = where.length > LISTED ? ` and ${where.length - LISTED} more` : "";
    const shown = where.slice(0, LISTED).join(", ");
    return `- ${c} (${code(c)}) in ${shown}${more}: ${LIKE.get(c) ?? ""}`;
  });
  return lines.length === 0
    ? []
    : ["Written as typed, a character that only looks like one of ao's marks:", ...lines];
}
