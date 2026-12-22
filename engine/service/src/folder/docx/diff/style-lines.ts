// The agent's lines of styles.md that stand for one line of the file's. A style's line edited in place stands for
// itself; a second line typed for the style under the same marker, as a save that wrote the style's first paragraph
// but not its look leaves one, is that line's edit where the line itself was left as it was.
import { scriptFont, SCRIPTS } from "@agentic-office/contracts/marks";
import { languagesOf } from "./style-change.ts";
import { LIST_ITEM, type Row } from "./styles.ts";

export const sameLine = (a: Row, b: Row): boolean => a.key === b.key && a.style === b.style;

/** A row's look, its count aside. */
export const lookKey = (r: Row): string =>
  JSON.stringify([r.spacing, r.face, r.fonts, r.ink, languagesOf(r, r)]);

/**
 * The agent's lines for the file's line `row`: the one that gives it another look, or its own where none does; two or
 * more that each give it another; one typed for its style under a marker the file, `had`, shows on no line of it,
 * where the agent took the line itself out; none where it took it out and typed none.
 */
export function linesFor(row: Row, now: readonly Row[], had: readonly Row[]): readonly Row[] {
  const own = now.filter((r) => sameLine(r, row));
  const mine =
    own.length > 0
      ? own
      : now.filter((r) => r.style === row.style && !had.some((h) => sameLine(h, r)));
  const whole = (r: Row): string => `${lookKey(r)}\u0000${r.rest}`;
  const looks = new Map(
    mine.filter((r) => whole(r) !== whole(row)).map((r) => [whole(r), r] as const),
  );
  return looks.size === 0 ? mine.slice(0, 1) : [...looks.values()];
}

export const TWO_LOOKS = (style: string): string =>
  `styles.md gives the style ${style} two looks, each on a line of its own: keep the line with the look you mean, and delete the other.`;

const SAID =
  "styles.md changes a style's look only: its font, size, bold and italic as <font> N bold, colour RRGGBB, lang xx-XX, N pt before, N pt after, line N, keep with next, keep lines together, centered, right-aligned or justified, boxed, top rule, bottom rule or left bar (with in RRGGBB), shaded RRGGBB on its line. Keep the rest as it was.";

/** The refusal of a line's words no look reads, those its line `was` had not quoted before what a line takes. */
export function lookOnly(was: Row, now: Row): string {
  const had = was.rest.split(" · ");
  const words = now.rest.split(" · ").filter((w) => w !== "" && !had.includes(w));
  const quoted = words.map((w) => `"${w}"`).join(", ");
  const font = was.face?.font ?? null;
  const fontless =
    font === null || now.face === null || now.face.font !== null
      ? ""
      : `its size goes with its font, as ${font} ${now.face.size}. `;
  const gone = SCRIPTS.filter((s) => was.fonts[s] !== undefined && now.fonts[s] === undefined);
  const scripts = gone.map((s) => `"${scriptFont(s, was.fonts[s])}"`).join(" and ");
  const named =
    words.length === 0 && scripts !== "" && (now.face?.font ?? null) === null
      ? `${scripts} is left out: write the font those letters take. `
      : words.length === 0 ? fontless : `${quoted} ${words.length === 1 ? "is" : "are"} not written. `;
  return `${named}${SAID}`;
}

/** A line's words that are no look, but for its list's bullet or number where it stands under another marker. */
const restOf = (r: Row, other: Row): string =>
  r.key === other.key
    ? r.rest
    : r.rest
        .split(" · ")
        .filter((w) => !LIST_ITEM.test(w))
        .join(" · ");

/** Whether the two lines of a style hold the same words that are no look. */
export const sameWords = (a: Row, b: Row): boolean => restOf(a, b) === restOf(b, a);
