// What a join of workbooks has to answer for: each word that somebody typed stands in the file made, or a clash or a note
// tells it. It is counted from the files and from the changes alone, so that a fault of how one was carried over cannot
// hide itself.
import type { JoinMade } from "@agentic-office/service/core/book-join";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import type { Refusal } from "../types.ts";
import type { BookChange } from "../book/types.ts";

type Texts = Pick<BookChange, "part" | "line" | "oldLine" | "was" | "now">;
const WORD = /[\p{L}\p{N}]+/gu;

/** The words that somebody wrote in a line beside the cells: a comment, an address, a title, a footer, a name. */
function wordsOf({ part, line, oldLine }: Texts, text: string | null): string[] {
  if (text === null) return [];
  const quoted = (text.match(/"[^"]*"/gu) ?? []).join(" ");
  const said = /^(?:note|link):/u.test(line) ? text.slice(text.indexOf(": ") + 1) : part === "charts" ? quoted : part === "sheets" ? `${line === oldLine || text.endsWith(" · opens here") ? "" : text.split(" · ")[0]} ${quoted}` : part === "names" ? text.replace(/^table /u, "").split(":")[0] : "";
  return said?.match(WORD) ?? [];
}
/** How many more of each word there are after the changes than before; fewer are below zero. */
function gained(changes: readonly Texts[]): Map<string, number> {
  const out = new Map<string, number>();
  for (const c of changes) for (const [text, by] of [[c.now, 1], [c.was, -1]] as const) for (const w of wordsOf(c, text)) out.set(w, (out.get(w) ?? 0) + by);
  return out;
}

/** Every word that stands beside the cells of a workbook, wherever that is. */
const wordsBeside = (m: WorkbookModel): ReadonlySet<string> =>
  new Set(JSON.stringify([m.names.map((n) => n.name), ...m.sheets.map((s) => [s.name, s.notes, s.hyperlinks, s.print, s.charts, s.tables])]).match(WORD));

export interface Counted {
  readonly made: Pick<JoinMade, "lost" | "strays" | "clashes">;
  readonly model: WorkbookModel;
  /** What `theirs` did of what is asked for, and what the join did to `now`. */
  readonly did: readonly Texts[];
  readonly done: readonly Texts[];
  /** The texts that a clash or a note names. */
  readonly told: readonly (string | null)[];
}

/** Why the file made is not given: words of it are missing, or stand in another row; null where all are there or told. */
export function unanswered({ made, model, did, done, told }: Counted): Refusal | null {
  // A sheet that went, or came back, in a clash is told with all that stands on it.
  if (made.clashes.some((c) => c.of === "sheet")) return null;
  const named = new Set(told.flatMap((t) => t?.match(WORD) ?? []));
  // A number stands in a line as its cell shows it.
  const isTold = (sign: string): boolean => named.size > 0 && (!sign.startsWith("t") || (sign.slice(1).match(WORD) ?? []).every((w) => named.has(w)));
  const [theirs, file] = [gained(did), gained(done)];
  const missing = [...theirs].filter(([w, n]) => n > 0 && !named.has(w) && (file.get(w) ?? 0) < n).map(([w]) => w);
  // A word of `now` that goes, though `theirs` took none of it out.
  const gone = [...file].filter(([w, n]) => n < 0 && !named.has(w) && (theirs.get(w) ?? 0) >= 0).map(([w]) => w);
  // What `now` has too stands there once, and one in a new line is told with the line.
  const there = missing.length + gone.length === 0 ? null : wordsBeside(model);
  const lost = [...made.lost.filter((s) => !isTold(s)).map((s) => s.slice(1)), ...[...missing, ...gone].filter((w) => there?.has(w) !== true)];
  const strays = made.strays.filter((s) => !isTold(s)).map((s) => s.slice(1));
  const refused = (code: string, words: readonly string[], what: string): Refusal => ({ edit: null, code, said: `${what} ${words.slice(0, 5).map((w) => `"${w}"`).join(", ")}, and nothing would say so: a fault of ao. \`now\` is as it was.`, words });
  if (lost.length > 0) return refused("words_lost", lost, "The file made would not have");
  return strays.length > 0 ? refused("words_misplaced", strays, "The file made would have in another place") : null;
}
