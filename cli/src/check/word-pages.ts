// The pages of a Word file, drawn: a last page that holds a line or two, a table's last row or a heading left alone. ao's
// saves look for the same (page-notes.ts) in their folder; here the file is laid out in a private folder of its own, gone
// with the look. Nothing is said with no program to draw pages, or where a face that sets much of the text is not here or
// tracked changes stand in the text, as its pages then end elsewhere.
import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { copyFolder } from "@agentic-office/host/copy-folder";
import { newHost, openTurn } from "@agentic-office/host/session";
import { pathsOf } from "@agentic-office/host/state";
import { newSince, type Fault } from "@agentic-office/service/ao/found";
import { DEFAULT_LIMITS, openPackage, packageParts } from "@agentic-office/service/core";
import { marginLines } from "../drawn-words.ts";
import { laidOut } from "../laid-pages.ts";
import type { Limit } from "../limit.ts";
import { placed } from "../page-ends.ts";
import { folderLines } from "../page-lines.ts";
import type { Laid, PageNote } from "../page-note.ts";
import { isFew, saveNotes } from "../page-notes.ts";

/** The file's lines on its pages; null where they are not known. */
async function drawnIn(dir: string, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Promise<Laid | null> {
  mkdirSync(dir);
  const p = pathsOf(join(dir, "file.docx"));
  writeFileSync(p.file, bytes);
  await (await openTurn(p, newHost())).close();
  const by = await laidOut(p, bytes, env, limit);
  if (!by.ok || by.off.length > 0) return null;
  const lines = folderLines(p.folder);
  return { pages: by.pages, lines, placing: placed(by.pages, lines, marginLines(p.folder)) };
}

/** What puts each kind right, as Word and its file name it. */
const FIXES: readonly (readonly [RegExp, string])[] = [
  [/^alone/u, 'Set "keep with next" (w:keepNext) on the paragraph before, so that it goes along, or gain the room on the page before from empty lines and the space between paragraphs'],
  [/^last row/u, 'Set "keep with next" (w:keepNext) on the paragraphs of the row before it, so that two go over, or make room for it on the page before'],
  [/^heading/u, 'Set "keep with next" (w:keepNext) on it'],
];

/** More words than this are a clause that a heading's style numbers, and no heading. */
const HEADING = 14;
/** At most this many words name a line. */
const QUOTED = 6;
/** The words of the folder line at `at` as a page draws them. */
const drawnWords = ({ pages, placing }: Laid, at: number): string => {
  const words = placing.of.flatMap((of, i) => of.flatMap((k, line) => (k === at ? [pages[i]?.lines[line] ?? ""] : []))).join(" ").split(/\s+/u).filter((w) => w !== "");
  return `${words.slice(0, QUOTED).join(" ")}${words.length > QUOTED ? " …" : ""}`;
};
const ANCHOR = /\{([0-9a-z]{6})\}/gu;

function faultOf(n: PageNote, laid: Laid): Fault[] {
  const { lines, placing } = laid;
  const fix = FIXES.find(([is]) => is.test(n.key))?.[1];
  const named = [...n.seen.matchAll(ANCHOR)].flatMap(([, a]) => lines.filter((l) => l.anchor === a));
  if (fix === undefined || (!isFew(n) && named.some((l) => l.heading !== undefined && l.draws.words.length > HEADING))) return [];
  // A last page of a few lines that a heading starts is a part of its own, and none that ran over.
  if (isFew(n) && (n.page !== placing.of.length || lines[placing.ends[n.page - 2]?.next ?? -1]?.heading !== undefined)) return [];
  const wordsOf = (a: string): string => drawnWords(laid, lines.findIndex((l) => (l.anchor === a || l.row?.table === a) && l.draws.words.length > 0));
  const seen = n.seen.replace(/,? ?\{[0-9a-z]{6}\}(?= ")/gu, "").replace(ANCHOR, (_, a: string) => `"${wordsOf(a)}"`);
  const empty = /\bwithout the empty\b/iu.test(n.fix) ? ", and take out the empty lines under it" : "";
  const kind = n.key.split(" {")[0] ?? "";
  return [{ at: `${n.at}, as LibreOffice ends the pages`, seen, fix: `${/^its last lines are /u.test(n.seen) ? fix.replace(/on it$/u, "on each of them") : fix}${empty}`, sign: `${kind} ${named[0]?.words ?? ""}`, place: `${kind} ${n.page}` }];
}

const isTracked = (bytes: Uint8Array): boolean => {
  const read = openPackage(bytes, DEFAULT_LIMITS);
  return !read.ok || packageParts(read.doc).some((p) => /<w:(?:ins|del|moveFrom|moveTo) /u.test(p.xml?.text ?? ""));
};

/** `was`: the file as it was, whose own are left out; null for none. */
export async function pageFaults(bytes: Uint8Array, was: Uint8Array | null, env: NodeJS.ProcessEnv, limit: Limit): Promise<Fault[]> {
  if (isTracked(bytes)) return [];
  const dir = copyFolder("ao-check-");
  const faultsIn = (laid: Laid): Fault[] => saveNotes(laid).flatMap((n) => faultOf(n, laid));
  try {
    const now = await drawnIn(join(dir, "now"), bytes, env, limit);
    const all = now === null ? [] : faultsIn(now);
    if (was === null || all.length === 0) return all;
    const had = await drawnIn(join(dir, "was"), was, env, limit);
    return had === null ? [] : newSince(all, faultsIn(had));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}
