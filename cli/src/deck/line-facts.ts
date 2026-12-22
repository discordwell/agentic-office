// The facts of a piece's line as a save reads them, however the agent wrote them there: `cell fills: row 3 accent2`
// with a colon, which would end a line's facts, a fact before the line's box, and one of a kind the line has already.
// Each kind stands once, after the box, in the folder's form: a table's cell colours joined, an entry typed later in place of an earlier one
// of its cell or row, and of any other kind the one the folder did not show; two it did not show stay two, which are
// refused by name (facts.ts). The words after a line's colon stay.
import { isAddress } from "@agentic-office/contracts/marks";
import { anchoredMeant, colourOf, isLines, outlineAsked, wordsAt } from "@agentic-office/service/ao/deck";
import { fillNamed, INK, namesInk, WORDS_ON } from "./diff-colours.ts";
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
  isLines(s) || new RegExp(`^widths ${N}(?:, ?${N})* in$`, "u").test(s) || /^cell (?:fills|text) (?:row \d+ |\{|all |none$|[0-9A-Fa-f]{6}$|(?:accent|[dl][tk]|tx|bg)\d$)/u.test(s) || s === "no header row marked";

/** Two lists of a table's cell colours as one, a later entry in place of an earlier one of its cell or row. */
function joined(name: string, was: string, more: string): string {
  const out = new Map<string, string>();
  for (const e of [was, more].flatMap((f) => f.slice(name.length).split(",")).map((x) => x.trim())) {
    if (e !== "") out.set(/^(?:row \d+|\{[a-z0-9]+\}|all\b)/u.exec(e)?.[0] ?? e, e);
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

const isColour = (s: string | undefined): s is string => s !== undefined && colourOf(s) !== null;

/** A text piece's colours as a table's: `words 7A3B12` those of all its cells' words, `no fill` or `fill 7A3B12` their fills. */
function ofCells(fact: string): string {
  const [ink, fill] = [INK.exec(fact)?.[1], fillNamed([fact])];
  if (fill === "none" || isColour(fill)) return `cell fills all ${fill}`;
  return isColour(ink) ? `cell text all ${ink}` : fact;
}

/** A table's line with such colours so, joined with those it names by cell and row. */
export function forCells(line: string): string {
  const at = wordsAt(line);
  const own = (at < 0 ? line : line.slice(0, at)).split(" · ");
  const cells = own.map(ofCells);
  if (cells.every((x, i) => x === own[i])) return line;
  return `${cells.reduce<string[]>((all, x) => withEach(all, [x], []), []).join(" · ")}${at < 0 ? "" : line.slice(at)}`;
}

/** Where the words stand written with a colon, `· vertical-align: middle`, which else starts the line's words. */
const STANDS_COLON = / · (?:vertical[ -]align(?:ment)?|v-?align|anchor)(?=: (?:top|middle|cent(?:er|re)|bottom)(?: · |:|$))/iu;

/** A fact written with a colon after its name, a link's, `· link: https://…`, or the place of the words, without it. */
function factUncoloned(line: string): string {
  const at = wordsAt(line);
  const stands = STANDS_COLON.exec(line);
  if (stands !== null && stands.index + stands[0].length === at) return `${line.slice(0, at)}${line.slice(at + 1)}`;
  const named = at >= 0 && line.slice(0, at).endsWith(" · link") && isAddress(/^\S*/u.exec(line.slice(at + 2))?.[0] ?? "");
  return named ? `${line.slice(0, at)}${line.slice(at + 1)}` : line;
}

/**
 * A look a person writes another way than a folder shows it, in the folder's form: `outline none` and `fill none` as
 * `no outline` and `no fill`, `outline 404040` in the width the line showed or 1 pt, `border` for `outline`, a colour with its #, and the words' colour alone, on what
 * the line showed behind them.
 */
function inForm(fact: string, shown: readonly string[]): string {
  const s = /^(?:words|fill|outline|border) /u.test(fact) ? fact.replace(/ #(?=[0-9A-Fa-f]{6}\b)/gu, " ").replace(/^border /u, "outline ") : fact;
  if (s === "outline none" || s === "no border") return "no outline";
  if (s === "fill none") return "no fill";
  const stands = anchoredMeant(s);
  if (stands !== null) return stands;
  const line = /^outline (\S+)$/u.exec(s)?.[1];
  const drawn = shown.map(outlineAsked).find((o) => o !== null && o !== "none");
  if (isColour(line)) return `outline ${typeof drawn === "object" && drawn !== null ? drawn.pt : 1} pt ${line}`;
  const ink = INK.exec(s)?.[1];
  const on = shown.map((f) => WORDS_ON.exec(f)?.[2]).find((x) => x !== undefined);
  return isColour(ink) && on !== undefined ? `words ${ink} on ${on}` : s;
}

/** A piece's line with its facts so; `shown` is the line as the folder showed it, `table` whether it is a table's. */
export function tidied(line: string, shown: string, table: boolean): string {
  const s = table ? uncoloned(line) : factUncoloned(line);
  const at = wordsAt(s);
  const head = (at < 0 ? s : s.slice(0, at)).split(" · ");
  const was = clausesOf(wordsAt(shown) < 0 ? shown : shown.slice(0, wordsAt(shown)));
  const box = head.findIndex((x) => BOX.test(x));
  const label = was.slice(0, Math.max(0, was.findIndex((x) => BOX.test(x))));
  // A new line may start with a place of the layout named `left` or `right`, which are alignments elsewhere.
  const names = (x: string, i: number): boolean => i === 0 && PARA_LOOKS.align.is.test(x);
  const early = (x: string, i: number): boolean => i < box && isFact(x) && !label.includes(x) && !names(x, i);
  // The words' colour typed takes the place of the one the line showed.
  const inked = head.some((x) => namesInk(x) && !was.includes(x));
  const typed = [...head.filter((x, i) => !early(x, i)), ...head.filter(early)].flatMap((x, i) =>
    i === 0 ? [x] : was.includes(x) ? (inked && namesInk(x) ? [] : [x]) : [inForm(x, was)],
  );
  const out = typed.reduce<string[]>(
    (own, x) => (WORDS_ON.test(x) ? [...own, x] : withEach(own, [x], was)),
    [],
  );
  return `${out.join(" · ")}${at < 0 ? "" : s.slice(at)}`;
}
