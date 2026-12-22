// Lines to sign or write on typed as rows of underscores: they stop short of the margin or break onto a second line as
// soon as the type, the page or the words before them change. A save that types them into a document that has none of
// its own says so once, with the form that draws such a line, a tab stop with a line under it.
type Files = ReadonlyMap<string, string>;

/** A run of underscores that draws a line, not one that marks a short blank in a sentence, nor a form field's prompt. */
const RUN = /^(?:[^⟦\n]|⟦[^⟧\n]*⟧)*?_{12,}/mu;
const END = /^(?:\{[0-9a-z]{6}\} )?\[(\S+) (portrait|landscape)\b[^\]]*?\bmargins (\d+(?:\.\d+)?) pt(?: ·[^\]]*)?\] ⟦end of the document⟧/mu;
const PAPER: { readonly [name: string]: readonly [number, number] } = { Letter: [612, 792], A4: [595.3, 841.9] };

/** The width of the text of the page the body ends on, in whole points; null where its line does not say it plainly. */
function textWidth(body: string): number | null {
  const [, paper = "", turn, margins] = END.exec(body) ?? [];
  const size = PAPER[paper];
  if (size === undefined) return null;
  return Math.floor(size[turn === "landscape" ? 1 : 0] - 2 * Number(margins));
}

/** "line 5", "lines 5 to 7", "lines 5, 7 and 9". */
function linesText(at: readonly number[]): string {
  const [first = 0, last = 0] = [at[0], at.at(-1)];
  if (at.length === 1) return `line ${first}`;
  if (last - first === at.length - 1) return `lines ${first} to ${last}`;
  return `lines ${at.slice(0, -1).join(", ")} and ${last}`;
}

/** The receipt's line for the rows of underscores a save's own lines type, in the body; none for none. */
export function typedRules(base: Files, now: Files): string[] {
  const [was, body] = [base.get("body.md") ?? "", now.get("body.md") ?? ""];
  if ([...base.values()].some((t) => RUN.test(t))) return [];
  const had = new Set(was.split("\n"));
  const at = body.split("\n").flatMap((l, k) => (RUN.test(l) && !had.has(l) ? [k + 1] : []));
  if (at.length === 0) return [];
  const width = textWidth(body) ?? 450;
  const is =
    at.length === 1
      ? "is a line typed with underscores, which stops short or breaks in two"
      : "are lines typed with underscores, which stop short or break in two";
  return [
    `body.md ${linesText(at)} ${is} when the type or the page changes: \`[tabs ${width} pt underlined · 24 pt before] ⇥\` draws one across the text with room to sign over it, and words before its ⇥ stand at its left.`,
  ];
}
