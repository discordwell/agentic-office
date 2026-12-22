// format.md's look lines as a save reads them: one read a range, a second line for a range read into the first, each
// word made the folder's own (look-words.ts), and the words that are of whole rows or columns, a height or a hiding, or of
// merged cells and filter buttons, set apart (line-words.ts, merge-line.ts, filter-line.ts).
import { parseA1 } from "@agentic-office/types";
import type { Collected, Problem } from "./edits.ts";
import { FILTER_WORD, filterEdit } from "./filter-line.ts";
import { lineName, spanOf } from "./line-spans.ts";
import { isLineWord, lineWordEdit } from "./line-words.ts";
import { wordsTyped } from "./look-words.ts";
import type { ManyLine } from "./many-rules.ts";
import { mergeWord, mergeWordEdits } from "./merge-line.ts";
import { isMany } from "./rule-groups.ts";
import { readRule, type RuleLine } from "./rules.ts";
import { runParted } from "./run-words.ts";
import { kindOf } from "./shown.ts";
import { noneOf, without } from "./taken-off.ts";

const PATH = "format.md";

export interface Read {
  readonly sheet: string;
  readonly line: number;
  /** Every line for the range, the first's and any written after it. */
  readonly lines: readonly number[];
  readonly range: string;
  readonly words: string[];
  /** Its words that take a kind of word off, `no size`. */
  readonly none: readonly string[];
  readonly text: string;
  /** Each word a later line for the range gives, by the line it stands on. */
  readonly later?: ReadonlyMap<string, { readonly line: number; readonly text: string }>;
  /** The agent removed the line. */
  readonly gone?: true;
}

/** `words` with each of `later` in place of the word of its kind, the new kinds after. */
export const over = (words: readonly string[], later: readonly string[]): string[] => [
  ...words.filter((w) => !later.some((x) => kindOf(x) === kindOf(w))),
  ...later,
];

/** Whole lines named in words before a colon, `rows 4 to 9:` or `column C:`, as the range format.md has them by. */
const LINES = /^(rows?|col(?:umn)?s?) ([A-Z\d]+(?:(?:\s*(?:to|-|–)\s*|:)[A-Z\d]+)?):?\s+(?=\D)/iu;
export const lineNamed = (t: string): string =>
  t.replace(LINES, (all, kind: string, words: string) => {
    const axis = /^row/iu.test(kind) ? "rows" : "cols";
    const s = spanOf(axis, words);
    return s === null ? all : `${lineName(axis, s.first)}:${lineName(axis, s.last)}: `;
  });

/** What the file's words that are no look of a cell ask, a height, a hiding, a merge or filter buttons, into `edits`; the words left. */
function otherWords(at: { readonly sheet: string; readonly line: number }, range: string, typed: readonly string[], out: Pick<Collected, "edits" | "problems">): string[] {
  const from = { file: PATH, lines: [at.line], before: "" };
  const p = parseA1(range);
  return typed.flatMap((w) => {
    const merge = mergeWord(w);
    if (merge !== null && p.ok) out.edits.push(...mergeWordEdits(at.sheet, p.range, merge.on, from));
    if (merge !== null) return merge.centred ? ["align center"] : [];
    if (FILTER_WORD.test(w) && p.ok) {
      out.edits.push(filterEdit(at.sheet, p.range, { ...from, after: `filter buttons on ${range}` }));
      return [];
    }
    if (!isLineWord(w)) return [w];
    const e = lineWordEdit(at.sheet, range, w, from);
    if (typeof e === "string") out.problems.push({ file: PATH, line: at.line, text: `${range}: ${w}`, why: e, words: [w] });
    else out.edits.push(e);
    return [];
  });
}

/** Look words typed with no ` · ` between them, and the words they were read as. */
interface Run {
  readonly line: number;
  readonly typed: string;
  readonly read: readonly string[];
}
function runRead(word: string, line: number, runs: Run[]): readonly string[] {
  const read = runParted(word);
  if (read === null) return [word];
  runs.push({ line, typed: word, read });
  return read;
}
/** What the save says of them, once. */
function runsSaid(runs: readonly Run[]): string[] {
  const [first] = runs;
  if (first === undefined) return [];
  const lines = [...new Set(runs.map((r) => r.line))];
  const more = lines.length === 1 ? "" : `, and so ${lines.length === 2 ? "is line" : "are lines"} ${lines.slice(1, 6).join(", ")}${lines.length > 6 ? ` and ${lines.length - 6} more` : ""}`;
  return [`${PATH} line ${first.line}: \`${first.typed}\` is read as \`${first.read.join(" · ")}\`${more}: a look's words are parted by \` · \``];
}

/** The file's look lines, one read a range: a second line for a range is read into the first. */
export function linesOf(text: string, into: Pick<Collected, "edits" | "problems"> & { readonly notes: string[] }, rules: RuleLine[], many: ManyLine[]): Read[] {
  const { problems } = into;
  const runs: Run[] = [];
  const out: Read[] = [];
  const byKey = new Map<string, number>();
  let sheet: string | null = null;
  for (const [k, raw] of text.replace(/\n$/u, "").split("\n").entries()) {
    const t = lineNamed(raw.trim());
    if (t.startsWith("## ")) sheet = t.slice(3).trim();
    if (t === "" || t.startsWith("#")) continue;
    if (sheet !== null && isMany(t)) {
      many.push({ sheet, line: k + 1, text: t });
      continue;
    }
    const rule = sheet === null ? null : readRule(sheet, k + 1, t);
    if (typeof rule === "string") problems.push({ file: PATH, line: k + 1, text: t, why: rule });
    if (rule !== null) {
      if (typeof rule !== "string") rules.push(rule);
      continue;
    }
    const m = /^(widths(?=[: ])|heights(?=[: ])|\d+:\d+|[A-Za-z]{1,3}\d*(?::[A-Za-z]{1,3}\d*)?):?\s+(.*)$/u.exec(
      t,
    );
    if (m === null || sheet === null) {
      problems.push({
        file: PATH,
        line: k + 1,
        text: t,
        why:
          sheet === null
            ? "a look line goes under its sheet's ## heading"
            : "a look line is `A4:H4: bold · fill RRGGBB`",
      });
      continue;
    }
    const ofLines = m[1] === "widths" || m[1] === "heights";
    const range = ofLines ? (m[1] ?? "") : (m[1] ?? "").toUpperCase();
    const said = (m[2] ?? "").split(" · ").map((w) => w.trim()).filter((w) => w !== "");
    const parted = ofLines ? said : said.flatMap((w) => runRead(w, k + 1, runs));
    const typed = ofLines ? said : otherWords({ sheet, line: k + 1 }, range, parted, into).flatMap(wordsTyped);
    if (typed.length === 0 && said.length > 0) continue;
    const words = typed.filter((w) => noneOf(w) === null);
    const none = typed.filter((w) => noneOf(w) !== null);
    const first = byKey.get(`${sheet}!${range}`);
    const was = first === undefined ? undefined : out[first];
    if (first !== undefined && was !== undefined)
      out[first] = {
        ...was,
        lines: [...was.lines, k + 1],
        words: over(without(was.words, none), words),
        none: [...was.none, ...none],
        later: new Map([...(was.later ?? []), ...typed.map((w) => [w, { line: k + 1, text: t }] as const)]),
      };
    else {
      byKey.set(`${sheet}!${range}`, out.length);
      out.push({ sheet, line: k + 1, lines: [k + 1], range, words, none, text: t });
    }
  }
  into.notes.push(...runsSaid(runs));
  return out;
}
