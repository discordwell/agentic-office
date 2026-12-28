// check with `against`: what a change since that file lost, broke or left as it was, by the rules of ao check that need
// nothing but the two files (ao/found). Each finding stands on the line that `read` names, where it is about one.
import { bookBetween, findingCode, deckBetween, pdfBetween, wordBetween, workedOut, type Pair } from "@agentic-office/service/ao/found";
import { pdfRead, type Finding } from "@agentic-office/service/ao/check";
import { parseA1 } from "@agentic-office/types";
import { addressOf } from "../book/address.ts";
import { calculator } from "../book/calculator.ts";
import { formatOf, read } from "../by-format.ts";
import { engineHere } from "../pdf/open.ts";
import type { Format, Reading, Refused } from "../types.ts";
import type { Found } from "./types.ts";

/** What the formulas of a workbook may take. */
const LIMIT_MS = 20_000;

const BETWEEN: Readonly<Record<Format, (pair: Pair) => Promise<readonly Finding[] | null>>> = {
  word: wordBetween,
  workbook: (pair) => bookBetween(pair, (now, was) => workedOut(now, was, calculator(), LIMIT_MS)),
  deck: deckBetween,
  pdf: (pair) => pdfBetween(pair, (file, beside) => pdfRead(file, engineHere(), beside)),
};

const QUOTED = /"([^"]+)"/gu;
/** Words as they stand in a line, without the marks round them: `**Fees**`, `⟦tab⟧`. */
const bare = (text: string): string => text.replace(/\{[^}]*\}|⟦[^⟧]*⟧|[*_`]/gu, "").replace(/\s+/gu, " ");

/** The line that a finding is about, by the place it names; null where that is the whole file, or a thing with no line. */
function lineAt(file: Reading): (at: string, seen: string) => string | null {
  const texts = file.lines.map((l) => [l.line, bare(l.text)] as const);
  /** The one line that holds the first words quoted, cut or whole. */
  const quoted = (at: string, among: readonly (readonly [string, string])[]): string | null => {
    for (const [, words = ""] of at.matchAll(QUOTED)) {
      const said = bare(words).replace(/\s*…$/u, "").trim();
      const held = said.length < 3 ? [] : among.filter(([, text]) => text.includes(said));
      if (held.length === 1) return held[0]?.[0] ?? null;
    }
    return null;
  };
  if (file.format === "workbook") {
    const sheets = file.sheets.map((s) => s.name);
    const NAME = /^(?:sheet )?("[^"]+"|'(?:[^']|'')+'|[^\s!,"']+)(?:(?:!|, )(\$?[A-Z]{1,3}\$?\d+|\d+:\d+|[A-Z]+:[A-Z]+)(?![\p{L}\p{N}]))?/u;
    return (at) => {
      const [, name = "", first = ""] = NAME.exec(at) ?? [];
      const sheet = sheets.find((s) => s === name.replace(/^["']|["']$/gu, "").replaceAll("''", "'"));
      const cells = first.replaceAll("$", "");
      return sheet === undefined ? null : cells === "" || !parseA1(cells).ok ? sheet : addressOf(sheet, cells);
    };
  }
  if (file.format === "deck") {
    const slides = file.facts.slides;
    return (at) => {
      const slide = slides[Number(/\bslide (\d+)/u.exec(at)?.[1] ?? 0) - 1];
      if (slide === undefined) return quoted(at, texts);
      // `slide 3 "Visitors"` is the slide itself, by its title.
      if (/^slide \d+(?: "[^"]*")?$/u.test(at)) return slide.line;
      const own = file.lines.filter((l) => l.slideId === slide.slideId);
      return quoted(at, own.map((l) => [l.line, bare(l.text)] as const)) ?? slide.line;
    };
  }
  if (file.format === "pdf")
    return (at, seen) => {
      // A field is named by the words beside it, cut short where these are long.
      const label = at === "the form" ? /"([^"…]+)/u.exec(seen)?.[1] : /^the form's "([^"…]+)/u.exec(at)?.[1];
      const field = label === undefined ? undefined : file.lines.find((l) => l.part === "fields" && [l.label ?? "", l.field, l.text].some((t) => t.startsWith(label)));
      if (field !== undefined) return field.line;
      const page = Number(/\bpage (\d+)/u.exec(at)?.[1] ?? 0);
      return file.lines.find((l) => l.part === "pages" && l.page === page)?.line ?? quoted(at, texts);
    };
  return (at) => quoted(at, texts);
}

const upper = (t: string): string => t.charAt(0).toUpperCase() + t.slice(1);

/** What is found in `file` that was not so in `was`, the worst first, or why the two cannot be held against each other. */
export async function foundSince(file: Uint8Array, format: Format, was: Uint8Array): Promise<readonly Found[] | Refused> {
  const refused = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });
  const other = formatOf(was);
  if (other !== null && other !== format) return refused("other_format", "The file in `against` is of another format: give this one as it was.");
  if (Buffer.compare(file, was) === 0) return [];
  const all = await BETWEEN[format]({ was, now: file, today: new Date().toISOString().slice(0, 10), failed: () => undefined });
  if (all === null) return refused("file_unreadable", "The file in `against` does not read.");
  if (all.length === 0) return [];
  const now = await read(file, {});
  const lineOf = now.ok ? lineAt(now) : () => null;
  const once = new Map(all.toSorted((a, b) => a.rank - b.rank).map((f) => [`${f.key} ${f.at}`, f] as const));
  return [...once.values()].map((f): Found => ({ code: findingCode(f.key), line: lineOf(f.at, f.seen), said: `${upper(f.at)}: ${f.seen}.` }));
}
