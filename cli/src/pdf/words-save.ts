// A save's printed words: each line of pages/NN.md the agent changed, written into its page's own content
// (session/pdf/words.ts) as a version of the file, before the values, notes and pages of the same save, so a note can
// quote the new words. A line not written is named with what to write, and the page's file then holds what the page
// prints again.
import { randomBytes } from "node:crypto";
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import type { RefusalReason } from "@agentic-office/contracts";
import { changePdfWords, type Opening, type PdfWords } from "@agentic-office/service/session/pdf";
import {
  asItWas,
  newNow,
  newRuns,
  newWhy,
  pageWordsDiff,
  reasonWords,
  wordsNow,
  wordsWhy,
  type FreshLine,
  type PageWordsDiff,
  type WordsLine,
  type WordsProblem,
} from "@agentic-office/service/ao/pdf";
import type { NewLine } from "@agentic-office/service/core/pdf/print";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { readUndos, writeUndos, type HostRecord, type Paths } from "@agentic-office/host/state";
import { textIn } from "../laid.ts";
import type { Ports } from "../ports.ts";
import { editedPages, type PdfBase } from "./folder.ts";
import { machineFonts } from "./machine-fonts.ts";
import { pagesWord } from "./pages-now.ts";
import { listed } from "./pages-receipt.ts";
import { toldAlike, type Line } from "./told-alike.ts";
import { wordsShown, type WordsShown } from "./unshown.ts";

export interface WordsAsked {
  readonly lines: readonly WordsLine[];
  readonly fresh: readonly FreshLine[];
  readonly problems: readonly WordsProblem[];
  /** The page files the agent took away: the layout puts each back. */
  readonly gone: readonly string[];
}

/** Each page's file the agent changed with what it asks, null for one taken away. */
const pageDiffs = (p: Paths, base: PdfBase): { readonly path: string; readonly d: PageWordsDiff | null }[] =>
  editedPages(p, base).map((path) => {
    const now = textIn(p.folder, path);
    const page = Number(/(\d+)\.md$/u.exec(path)?.[1] ?? "0");
    return { path, d: now === null ? null : pageWordsDiff(path, page, base.files[path] ?? "", now) };
  });
const asksNothing = (d: PageWordsDiff): boolean => d.lines.length + d.fresh.length + d.problems.length === 0;

/** Puts back each page's file with changes only in ao's own lines, which print nothing and so ask nothing. */
export function ownLinesBack(p: Paths, base: PdfBase): void {
  for (const { path, d } of pageDiffs(p, base))
    if (d !== null && asksNothing(d)) writeFileSync(join(p.folder, path), base.files[path] ?? "");
}

/** What the agent changed of the pages' files, or null when nothing. */
export function wordsAsked(p: Paths, base: PdfBase): WordsAsked | null {
  const diffs = pageDiffs(p, base);
  const read = diffs.flatMap(({ d }) => (d === null || asksNothing(d) ? [] : [d]));
  const gone = diffs.flatMap(({ path, d }) => (d === null ? [path] : []));
  if (read.length + gone.length === 0) return null;
  return {
    lines: read.flatMap((d) => d.lines),
    fresh: read.flatMap((d) => d.fresh),
    problems: read.flatMap((d) => d.problems),
    gone,
  };
}

export interface WordsSaved {
  readonly written: boolean;
  /** Every change was written. */
  readonly all: boolean;
  /** The pages whose print it changed, from 1. */
  readonly pages: readonly number[];
  /** The save's lines about them, first in its receipt; `more`: it wrote other parts of the folder. */
  readonly lines: (more: boolean) => readonly string[];
  /** How readers show the pages it changed; null where it wrote none. */
  readonly shown: WordsShown | null;
}

/** The words as a version of the file, with an undo record from the version before it. */
export async function committed(p: Paths, host: HostRecord, w: Extract<PdfWords, { k: "written" }>): Promise<boolean> {
  const door = new DiskVersionDoor(p, host.file, null);
  const before = door.onDisk().version;
  const c = await door.commitWrite({
    file: host.file,
    baseVersion: before,
    bytes: w.bytes,
    via: "tool",
    actor: aoHost().actor(host.author),
    provenance: null,
  });
  if ("staleBase" in c) return false;
  writeUndos(p, [...readUndos(p), { before, after: c.committed }]);
  await aoHost().sidecar(p.file).putAnchorMap(c.committed, w.anchors);
  return true;
}

/** What a change of the file's words is read, set and looked at with. */
export const openingOf = (p: Paths, ports: Ports, env: NodeJS.ProcessEnv): Opening => ({
  engine: ports.of("pdf").pdfium,
  second: ports.of("pdf").pdfjs,
  sidecar: aoHost().sidecar(p.file),
  entropy: { bytes: (n) => new Uint8Array(randomBytes(n)) },
  fonts: machineFonts(dirname(p.file), env),
});

interface At {
  readonly path: string;
  readonly line: number;
}
const at = (l: At): string => `${l.path} line ${l.line}`;

/** A line written, as the receipt tells it. */
interface Done extends Line {
  readonly fresh: boolean;
  /** It put a word or a figure in print, and not only a link or a bookmark. */
  readonly inPrint: boolean;
  /** Words of it stand in another face than the page's own. */
  readonly otherFace?: true;
}

/** Each line asked for with its answer: what the page prints now, or why the line was not written. */
function answered(asked: WordsAsked, r: PdfWords, name: string): { done: Done[]; not: string[]; had: string[] } {
  if (r.k === "refused" || r.k === "failed") return { done: [], not: [], had: [] };
  const had: string[] = [];
  const done: Done[] = [];
  const not: string[] = [];
  const answers = new Map(r.answers.map((a) => [a.asked, a] as const));
  const printed = new Map(r.printed.map((a) => [a.line, a] as const));
  const tell = (l: At, line: NewLine): void => {
    const a = printed.get(line);
    if (a === undefined) return;
    if ("refused" in a) not.push(`  ${at(l)}: ${newWhy(a.refused, line)}.`);
    else if ("runs" in a && a.runs.there) had.push(`${at(l)}: ${newRuns(a)}.`);
    else if (!("runs" in a) && asItWas(a)) had.push(`${at(l)}: ${newNow(a)}.`);
    else if ("runs" in a) done.push({ page: line.page, fresh: true, inPrint: true, like: null, text: `${at(l)}: ${newRuns(a)}.` });
    else done.push({ page: line.page, fresh: true, inPrint: a.lacks?.length !== 0, like: a.instead.length > 0 || a.lacks !== null ? null : "new", text: `${at(l)}: ${newNow(a)}.` });
  };
  for (const l of asked.lines) {
    const a = answers.get(l.asked);
    if (a === undefined) continue;
    if ("refused" in a) not.push(`  ${at(l)}: ${wordsWhy(a.refused, name)}.`);
    else {
      if (a.done.length > 0) done.push({ page: l.asked.page, fresh: false, inPrint: true, ...(a.standIns.length === 0 ? { like: "words" } : { like: null, otherFace: true }), text: `${at(l)}: ${wordsNow(a)}.` });
      for (const row of a.rows) tell(l, row);
    }
  }
  for (const l of asked.fresh) tell(l, l.asked);
  return { done, not, had };
}

/** More pages than this are named by their ranges. */
const NAMED = 5;

/** What the save says first of the words it wrote. */
function headOf(name: string, done: readonly Done[]): string {
  const pages = [...new Set(done.map((d) => d.page))];
  const [changed, fresh] = [done.some((d) => !d.fresh), done.some((d) => d.fresh)];
  const what = changed && fresh ? "words changed and new words" : fresh ? "new words" : "words changed";
  if (!done.some((d) => d.inPrint)) return `Saved ${name}: links and bookmarks put in on ${listed(pages.map((n) => `page ${n}`))}. The file is written whole, and drawn before and after, nothing on its pages differs:`;
  const letters = changed && !done.some((d) => d.otherFace) ? ", in the page's own letters" : "";
  const [the, it] = pages.length === 1 ? ["the page", "it"] : ["the pages", "them"];
  const where = pages.length > NAMED ? pagesWord(pages, null) : listed(pages.map((n) => `page ${n}`));
  return `Saved ${name}: ${what} in print on ${where}${letters}. The file is written whole, so no earlier look of ${the} stays in it, and drawn before and after, nothing else of ${it} differs:`;
}

/** The words written: where, and each line as the page prints it now, many lines by the first few and a count. */
function writtenLines(name: string, done: readonly Done[]): string[] {
  if (done.length === 0) return [];
  const told = (fresh: boolean, more: string): string[] =>
    toldAlike(done.filter((d) => d.fresh === fresh), null, "pages/", more);
  return [headOf(name, done), ...[...told(false, "lines changed"), ...told(true, "lines put in")].map((l) => `  ${l}`)];
}

export async function saveWords(
  p: Paths,
  host: HostRecord,
  asked: WordsAsked,
  ports: Ports,
  env: NodeJS.ProcessEnv,
): Promise<WordsSaved> {
  const version = new DiskVersionDoor(p, host.file, null).onDisk().version;
  const r: PdfWords =
    asked.lines.length + asked.fresh.length === 0
      ? { k: "nothing", answers: [], printed: [], run: [] }
      : await changePdfWords(
          { bytes: new Uint8Array(readFileSync(p.file)), version },
          { changed: asked.lines.map((l) => l.asked), fresh: asked.fresh.map((l) => l.asked) },
          openingOf(p, ports, env),
        );
  const kept = r.k !== "written" || (await committed(p, host, r));
  const { done, not: refused, had } = kept ? answered(asked, r, p.name) : { done: [], not: [], had: [] };
  const not = [...refused, ...asked.problems.map((x) => `  ${at(x)}: ${x.why}.`)];
  const whole = !kept
    ? `${p.name} changed on disk while ao read it`
    : r.k === "refused"
      ? forbidden(p.name, r.reason)
      : r.k === "failed"
        ? `ao's own check found that ${r.why}`
        : null;
  const paths = [...new Set([...asked.lines, ...asked.fresh, ...asked.problems].map((l) => l.path))];
  const said = listed(paths);
  const pages = [...new Set(done.map((d) => d.page))].sort((a, b) => a - b);
  const shown = r.k === "written" && kept ? await wordsShown(p, pages, r.second) : null;
  return {
    written: r.k === "written" && kept,
    all: whole === null && not.length === 0 && asked.gone.length === 0,
    shown,
    pages,
    lines: (more) => [
      ...writtenLines(p.name, done),
      ...had,
      ...(shown?.lines ?? []),
      ...(whole === null
        ? []
        : [`Not ${more ? "written" : "saved"}: ${whole}, so no printed word was changed, and ${said} ${paths.length === 1 ? "is" : "are"} as laid out again.`]),
      ...(not.length === 0
        ? []
        : [`Not written, and ${said} ${paths.length === 1 ? "holds" : "hold"} what the page prints again:`, ...not]),
      ...asked.gone.map((path) => `${path} was gone, and is put back: to take words off a page, take them out of its lines.`),
    ],
  };
}

/** Why a file takes no change of its pages' words, as a change of its page list says it. */
function forbidden(name: string, r: RefusalReason): string {
  if (r.code !== "signature_forbids") return reasonWords(r, (a) => a, "it is read only, so nothing can be written into it");
  if (r.kind === "permissions")
    return `${name} is encrypted, and the permissions its owner set forbid a change to its pages. Tell the user: whoever holds the owner password can save a copy that allows it, and ao changes that copy`;
  const stem = name.replace(/\.pdf$/iu, "");
  return `${name} is signed${r.signer === null ? "" : ` by ${r.signer}`}, and a change to its pages would break the signature. Make a copy to change: ao new "${stem} copy.pdf" --from "${name}", then change the copy's pages/NN.md`;
}
