// The facts of a piece's line as a save reads them, however the agent wrote them there: `cell fills: row 3 accent2`
// with a colon, which would end a line's facts, a fact before the line's box, and one of a kind the line has already.
// Each kind stands once, after the box: a table's cell colours joined, an entry typed later in place of an earlier one
// of its cell or row, and of any other kind the one the folder did not show; two it did not show stay two, which are
// refused by name (facts.ts). The words after a line's colon stay.
import { isAddress } from "@agentic-office/contracts/marks";
import { isLines, wordsAt } from "@agentic-office/service/ao/deck";
import { WORDS_ON } from "./diff-colours.ts";
import { isFact, sameKind } from "./facts.ts";
import { PARA_LOOKS } from "./para-looks.ts";

const CELLS = /^(cell (?:fills|text)) /u;
const COLON = /(^| · )(cell fills|cell text|widths|lines) ?: ?(?=\S)/gu;
const BOX = /^x (?:-?\d|center\b)/u;
const N = String.raw`\d+(?:\.\d+)?`;

export const clausesOf = (s: string): string[] => s.split(" · ").map((x) => x.trim());

/** A table's facts written with a colon after their name, without it. */
export const uncoloned = (s: string): string => s.replace(COLON, "$1$2 ");

/** A fact only a table's line holds. */
export const isTablesOwn = (s: string): boolean =>
  isLines(s) || new RegExp(`^widths ${N}(?:, ?${N})* in$`, "u").test(s) || /^cell (?:fills|text) (?:row \d+|\{)/u.test(s) || s === "no header row marked";

/** Two lists of a table's cell colours as one, a later entry in place of an earlier one of its cell or row. */
function joined(name: string, was: string, more: string): string {
  const out = new Map<string, string>();
  for (const e of [was, more].flatMap((f) => f.slice(name.length).split(",")).map((x) => x.trim())) {
    if (e !== "") out.set(/^(?:row \d+|\{[a-z0-9]+\})/u.exec(e)?.[0] ?? e, e);
  }
  return `${name} ${[...out.values()].join(", ")}`;
}

/** `facts` put on a line's clauses, each kind once; `shown` are the clauses the folder showed on the line. */
export function withEach(own: readonly string[], facts: readonly string[], shown: readonly string[]): string[] {
  const out = [...own];
  for (const f of facts) {
    const k = out.findIndex((x) => sameKind(x, f));
    const name = CELLS.exec(f)?.[1];
    const had = out[k];
    if (had === undefined || (had !== f && shown.includes(had) === shown.includes(f) && name === undefined)) out.push(f);
    else if (name !== undefined) out[k] = joined(name, had, f);
    else if (!shown.includes(f)) out[k] = f;
  }
  return out;
}

/** A link written with a colon after its name, `· link: https://…`, without it. */
function linkUncoloned(line: string): string {
  const at = wordsAt(line);
  const named = at >= 0 && line.slice(0, at).endsWith(" · link") && isAddress(/^\S*/u.exec(line.slice(at + 2))?.[0] ?? "");
  return named ? `${line.slice(0, at)}${line.slice(at + 1)}` : line;
}

/** A piece's line with its facts so; `shown` is the line as the folder showed it, `table` whether it is a table's. */
export function tidied(line: string, shown: string, table: boolean): string {
  const s = table ? uncoloned(line) : linkUncoloned(line);
  const at = wordsAt(s);
  const head = (at < 0 ? s : s.slice(0, at)).split(" · ");
  const was = clausesOf(shown);
  const box = head.findIndex((x) => BOX.test(x));
  const label = was.slice(0, Math.max(0, was.findIndex((x) => BOX.test(x))));
  // A new line may start with a place of the layout named `left` or `right`, which are alignments elsewhere.
  const names = (x: string, i: number): boolean => i === 0 && PARA_LOOKS.align.is.test(x);
  const early = (x: string, i: number): boolean => i < box && isFact(x) && !label.includes(x) && !names(x, i);
  const out = [...head.filter((x, i) => !early(x, i)), ...head.filter(early)].reduce<string[]>(
    (own, x) => (WORDS_ON.test(x) ? [...own, x] : withEach(own, [x], was)),
    [],
  );
  return `${out.join(" · ")}${at < 0 ? "" : s.slice(at)}`;
}
