// What a look says of the letters that no typeface here has: LibreOffice draws a box in the place of each, or nothing,
// and a reader of the drawing takes that for the file's own. The file is as it was written, so this is no fault of it.
import { realpathSync } from "node:fs";
import { dirname, join } from "node:path";
import type { OpenDocument } from "@agentic-office/contracts";
import { sofficeOf } from "@agentic-office/host/soffice";
import { and } from "@agentic-office/service/ao";
import { decodeText, DEFAULT_LIMITS, openPackage, packageParts, partBytes, relationshipsOf } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { machineFonts, type DiskFonts } from "./pdf/machine-fonts.ts";

/** A page as it was drawn: its number and its words. */
interface DrawnWords {
  readonly page: number;
  readonly lines: readonly string[];
}
/** Words, and where a reader finds them; null: somewhere in the file. */
interface Words {
  readonly on: string | null;
  readonly text: string;
}

/** A letter, a figure or a sign that a typeface draws: none that is private to one font, or that stands for no letter. */
const DRAWN = /(?![\p{Co}\u2800\ufffc\ufffd])[\p{L}\p{N}\p{S}]/u;
/** Above the first 0x250 characters, which every text face has. */
const RARE = /[^\u0000-\u024f]/u;
const TEXT = /<(?:w:t|a:t|m:t|t|c:v)(?:\s[^>]*)?>([^<]*)</gu;
/** The letters of pages LibreOffice draws outside Unicode's first plane, which are lost where its PDF is read. */
const BEYOND = /[\u{10000}-\u{10ffff}]/u;
const NAMED = 3;
const LONG = 12;

/** The folder of the typefaces LibreOffice brings along; none where it is not found. */
function brought(env: NodeJS.ProcessEnv): string[] {
  try {
    const program = dirname(realpathSync(sofficeOf(env) ?? ""));
    return [join(program, "../share/fonts"), join(program, "../Resources/fonts")];
  } catch {
    return [];
  }
}

const textOf = (doc: OpenDocument, part: Parameters<typeof partBytes>[1]): string => {
  const read = partBytes(doc, part);
  return read?.ok === true ? [...new TextDecoder().decode(read.bytes).matchAll(TEXT)].map((m) => decodeText(m[1] ?? "")).join("\n") : "";
};

/** What each of the slides numbered `among` shows: its own words, its charts' and its diagrams'. */
function slideWords(doc: OpenDocument, among: readonly number[]): Words[] {
  const read = readDeck(doc);
  if (!read.ok) return [];
  return among.flatMap((n) => {
    const s = read.model.slides[n - 1];
    if (s === undefined) return [];
    const beside = relationshipsOf(doc, s.part).flatMap((r) => (r.part !== null && /\/(?:charts|diagrams)\//u.test(r.part) ? [r.part] : []));
    return [{ on: `slide ${n}`, text: [s.part, ...beside].map((part) => textOf(doc, part)).join("\n") }];
  });
}

/** What the pages show, and the letters of the file that a page's words lack. */
function pageWords(doc: OpenDocument, pages: readonly DrawnWords[]): Words[] {
  const beyond = packageParts(doc)
    .filter(({ name }) => /\/(?:document|header\d*|footer\d*|footnotes|endnotes|sharedStrings|sheet\d+)\.xml$/u.test(name))
    .flatMap(({ name }) => textOf(doc, name).match(/\S+/gu) ?? [])
    .filter((w) => BEYOND.test(w));
  return [...pages.map((g) => ({ on: `page ${g.page}`, text: g.lines.join("\n") })), { on: null, text: beyond.join(" ") }];
}

/** The runs of letters in a text that no typeface here has, each once. */
function lacking(text: string, fonts: DiskFonts): string[] {
  const known = new Map<string, boolean>();
  const drawn = (ch: string): boolean => {
    if (!RARE.test(ch) || !DRAWN.test(ch)) return true;
    const had = known.get(ch) ?? (fonts.has(ch) || (ch.normalize("NFD") !== ch && [...ch.normalize("NFD")].every((part) => fonts.has(part))));
    known.set(ch, had);
    return had;
  };
  const runs = new Set<string>();
  for (const word of text.split(/\s+/u)) {
    const letters = [...word];
    const first = letters.findIndex((ch) => !drawn(ch));
    if (first === -1) continue;
    const run = letters.slice(first, letters.findLastIndex((ch) => !drawn(ch)) + 1);
    runs.add(run.length > LONG ? `${run.slice(0, LONG).join("")}…` : run.join(""));
  }
  return [...runs];
}

/**
 * The line, where there are any. `drawn`: the pages of a Word file or a workbook with their words, or the numbers of a
 * deck's slides.
 */
export function boxedSaid(bytes: Uint8Array, env: NodeJS.ProcessEnv, drawn: readonly DrawnWords[] | readonly number[]): string[] {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  // LibreOffice draws with the typefaces that a file brings along.
  if (!opened.ok || packageParts(opened.doc).some(({ name }) => /\/fonts\//u.test(name))) return [];
  const isPages = (of: typeof drawn): of is readonly DrawnWords[] => typeof of[0] === "object";
  const words = isPages(drawn) ? pageWords(opened.doc, drawn) : slideWords(opened.doc, drawn);
  if (!words.some(({ text }) => RARE.test(text))) return [];
  const fonts = machineFonts(null, env, brought(env));
  const seen = new Set<string>();
  const found = words.flatMap(({ on, text }) => {
    const runs = lacking(text, fonts).filter((r) => on !== null || !seen.has(r));
    for (const r of runs) seen.add(r);
    if (runs.length === 0) return [];
    const some = runs.slice(0, NAMED).map((r) => `"${r}"`);
    const rest = runs.length - some.length;
    return [`${and(rest > 0 ? [...some, `${rest} more`] : some)}${on === null ? "" : ` on ${on}`}`];
  });
  if (found.length === 0) return [];
  return [`Not in the drawing, where boxes or gaps stand for them, as no typeface here has these letters: ${found.join("; ")}. The file has them.`];
}
