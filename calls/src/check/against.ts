// check with `against`: what a change since that file lost, broke or left as it was, by the rules of ao check that need
// nothing but the two files (ao/found). Each finding stands on the line that `read` names, where it is about one.
import { bookBetween, deckBetween, findingCode, pdfBetween, wordBetween, workedOut, type FoundAmong, type Pair } from "@agentic-office/service/ao/found";
import { pdfRead } from "@agentic-office/service/ao/check";
import { parseA1 } from "@agentic-office/types";
import { addressOf } from "../book/address.ts";
import { LAID_RULES } from "@agentic-office/deck/found/rules";
import { deckUntrue } from "@agentic-office/deck/found/untrue";
import { calculator } from "../book/calculator.ts";
import { openedDeck } from "../deck/open.ts";
import { formatOf, read } from "../by-format.ts";
import { engineHere } from "../pdf/open.ts";
import type { BookReading } from "../book/types.ts";
import type { DeckReading } from "../deck/types.ts";
import type { PdfReading } from "../pdf/types.ts";
import type { Format, Note, Reading, Refused } from "../types.ts";
import { misfitsFound } from "./deck-fits.ts";
import type { Checked, Found } from "./types.ts";

/** What the formulas of a workbook may take, where the caller does not say. */
export const LIMIT_MS = 20_000;

/** The rules over the two files, and what they did not come to. */
type Since = (pair: Pair, limitMs: number, notes: Note[]) => Promise<readonly FoundAmong[] | null>;
const BETWEEN: Readonly<Record<Format, Since>> = {
  word: wordBetween,
  workbook: (pair, limitMs, notes) =>
    bookBetween(pair, async (now, was) => {
      const worked = await workedOut(now, was, calculator(), limitMs);
      if (worked.notRun !== null) notes.push({ code: "formulas_not_worked_out", line: null, said: `What the formulas come to was not looked at: ${worked.notRun}.` });
      return worked;
    }),
  deck: (pair) =>
    deckBetween(pair, LAID_RULES, async (read) => {
      const [was, now] = [openedDeck(pair.was), openedDeck(pair.now)];
      if (!was.ok || !now.ok) return [];
      const [old, own] = [await was.file.laid(), await now.file.laid()];
      return deckUntrue({ laid: { was: old.layout.base, now: own.layout.base }, read, today: pair.today });
    }),
  pdf: (pair) => pdfBetween(pair, (file, beside) => pdfRead(file, engineHere(), beside)),
};

const QUOTED = /"([^"]+)"/gu;
/** Words as they stand in a line, without the marks round them: `**Fees**`, `⟦tab⟧`. */
const bare = (text: string): string => text.replace(/\{[^}]*\}|⟦[^⟧]*⟧|[*_`]/gu, "").replace(/\s+/gu, " ");
/** Words said of what is no more: they stand in no line, or in one of another thing. */
const NO_MORE = /\b(?:gone|lost|no longer|not there|took out|taken out)\b/u;

type Words = readonly (readonly [line: string, text: string])[];
/** The one line that holds the first words quoted, cut at either end or whole; of several alike, the one that the finding knows it by. */
function quoted(said: string, lines: Words, among?: FoundAmong["among"]): string | null {
  for (const [, words = ""] of said.matchAll(QUOTED)) {
    const own = bare(words).replace(/^…\s*|\s*…$/gu, "").trim();
    const held = own.length < 3 ? [] : lines.filter(([, text]) => text.includes(own));
    if (held.length === 1 || held.length === among?.of) return held[among?.nth ?? 0]?.[0] ?? null;
  }
  return null;
}

type LineOf = (f: FoundAmong) => string | null;

function inBook(file: BookReading): LineOf {
  const sheets = file.sheets.map((s) => s.name);
  const sheetOf = (name: string): string | undefined => sheets.find((s) => s === name.replace(/^["']|["']$/gu, "").replaceAll("''", "'"));
  const CELLS = /^(?:sheet )?("[^"]+"|'(?:[^']|'')+'|[^\s!,"']+)(?:(?:!|, )(\$?[A-Z]{1,3}\$?\d+|\d+:\d+|[A-Z]+:[A-Z]+)(?![\p{L}\p{N}]))?/u;
  return ({ at }) => {
    const [, name = "", first = ""] = CELLS.exec(at) ?? [];
    const [sheet, cells] = [sheetOf(name), first.replaceAll("$", "")];
    if (sheet !== undefined) return cells === "" || !parseA1(cells).ok ? sheet : addressOf(sheet, cells);
    const defined = /^the names? "([^"]+)"/u.exec(at)?.[1];
    if (defined !== undefined) return file.lines.find((l) => l.line === `names:${defined}`)?.line ?? null;
    const list = /^the table "([^"]+)"/u.exec(at)?.[1];
    // A pivot table and a chart are on a sheet that the words name.
    return file.lists.find((l) => l.table === list)?.sheet ?? sheetOf(/\bsheet ("[^"]+")/u.exec(at)?.[1] ?? "") ?? null;
  };
}

function inDeck(file: DeckReading): LineOf {
  const words = (lines: DeckReading["lines"]): Words => lines.map((l) => [l.line, bare(l.text)]);
  return ({ at, seen }) => {
    const slide = file.facts.slides[Number(/\bslide (\d+)/u.exec(at)?.[1] ?? 0) - 1];
    if (slide === undefined) return quoted(at, words(file.lines)) ?? (NO_MORE.test(seen) ? null : quoted(seen, words(file.lines)));
    // `slide 3 "Visitors"` is the slide itself, by its title.
    if (/^slide \d+(?: "[^"]*")?$/u.test(at)) return slide.line;
    return quoted(at, words(file.lines.filter((l) => l.slideId === slide.slideId))) ?? slide.line;
  };
}

function inPdf(file: PdfReading): LineOf {
  const fields = file.lines.filter((l) => l.part === "fields");
  /** A field by the words beside it, cut short where these are long; of several of one name, the one that is as the finding says. */
  const fieldOf = (label: string, isCut: boolean, isEmpty: boolean): string | undefined => {
    const own = fields.filter((l) => [l.label ?? "", l.field, l.text.replace(/ (?:\(label uncertain\)|\[).*$|:.*$/su, "")].some((t) => (isCut ? t.startsWith(label) : t === label)));
    return (own.length > 1 ? own.find((l) => (l.value === null || l.value === "") === isEmpty) : undefined)?.line ?? own[0]?.line;
  };
  return ({ at, seen }) => {
    const [, label, dots] = (at === "the form" ? /"([^"…]+)(…?)/u.exec(seen) : /^the form's "([^"…]+)(…?)/u.exec(at)) ?? [];
    const field = label === undefined ? undefined : fieldOf(label.trim(), dots !== "", /\bis empty\b/u.test(seen));
    if (field !== undefined) return field;
    const page = Number(/\bpage (\d+)/u.exec(at)?.[1] ?? 0);
    const own = file.lines.filter((l) => l.page === page && l.part === "words").map((l) => [l.line, bare(l.text)] as const);
    const all = file.lines.map((l) => [l.line, bare(l.text)] as const);
    return quoted(at, own) ?? (NO_MORE.test(seen) ? null : quoted(seen, own)) ?? file.lines.find((l) => l.part === "pages" && l.page === page)?.line ?? quoted(at, all);
  };
}

/** The line that a finding is about, by the place it names and the words it quotes; null where that is the whole file, or a thing with no line. */
function lineAt(file: Reading): LineOf {
  if (file.format === "workbook") return inBook(file);
  if (file.format === "deck") return inDeck(file);
  if (file.format === "pdf") return inPdf(file);
  const lines = file.lines.map((l) => [l.line, bare(l.text)] as const);
  return ({ at, seen, among }) => quoted(at, lines, among) ?? (NO_MORE.test(seen) || at === "the file" ? null : quoted(seen, lines));
}

/** A sentence's first letter a capital; the name of a sheet stays as it is, `fees!B4`. */
const upper = (t: string): string => (/^(?:'|[^\s"']+!)/u.test(t) ? t : t.charAt(0).toUpperCase() + t.slice(1));

/** What is found in `file` that was not so in `was`, the worst first, or why the two cannot be held against each other. */
export async function foundSince(file: Uint8Array, format: Format, was: Uint8Array, limitMs: number = LIMIT_MS): Promise<Pick<Checked, "found" | "notes"> | Refused> {
  const refused = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });
  const other = formatOf(was);
  if (other !== null && other !== format) return refused("other_format", "The file in `against` is of another format: give this one as it was.");
  if (Buffer.compare(file, was) === 0) return { found: [], notes: [] };
  const notes: Note[] = [];
  const failed = (rule: string): void => void notes.push({ code: "rule_failed", line: null, said: `One rule, ${rule}, failed on these files, and what it looks for was not looked at.` });
  const all = await BETWEEN[format]({ was, now: file, today: new Date().toISOString().slice(0, 10), failed }, limitMs, notes);
  if (all === null) return refused("file_unreadable", "The file in `against` does not read.");
  const misfits = format === "deck" ? misfitsFound(file, was) : [];
  if (all.length === 0) return { found: misfits, notes };
  const now = await read(file, {});
  const lineOf = now.ok ? lineAt(now) : () => null;
  const once = new Map(all.toSorted((a, b) => a.rank - b.rank).map((f) => [`${f.key} ${f.at}`, f] as const));
  return { found: [...[...once.values()].map((f): Found => ({ code: findingCode(f.key), line: lineOf(f), said: `${upper(f.at)}: ${f.seen}.` })), ...misfits], notes };
}
