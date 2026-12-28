// The pages of a Word file, drawn: a page that holds a few lines or a typed page number alone, a table's last row alone
// over the page, a row cut in two, a heading at a page's foot, an empty page. ao's saves look for the same (page-notes.ts)
// in their folder; here each file is laid out in a private folder of its own, gone with the check. Nothing is said
// with no program to draw pages, or where a face that sets much of the text is not here, as its pages end elsewhere.
import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { copyFolder } from "@agentic-office/host/copy-folder";
import { newHost, openTurn } from "@agentic-office/host/session";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import { emptyBetween, headlessTables, newFaults, ownPages, pagedContents, recordsAnew, wordStops, type Finding } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, docxStarter, openPackage } from "@agentic-office/service/core";
import { marginLines } from "../drawn-words.ts";
import { isFull } from "../full-page.ts";
import { laidOut, type LaidPages } from "../laid-pages.ts";
import type { Limit } from "../limit.ts";
import { placed } from "../page-ends.ts";
import { folderLines } from "../page-lines.ts";
import type { Laid, PageNote } from "../page-note.ts";
import { isFew, saveNotes } from "../page-notes.ts";
import { spillNote } from "../page-news.ts";
import { pushedFeet } from "../typed-foot.ts";
import { wideIn } from "@agentic-office/service/ao/found";
import { emptyColumn } from "./word-columns.ts";
import { cutLabels, cutNumbers, cutSaid, cutSigns } from "./word-cut-numbers.ts";
import { cutWords, cutWordsSaid, wordsNamed } from "./word-cut-words.ts";
import { listedAstray, listedSaid } from "./word-listed.ts";
import { asWordEnds } from "./word-own-ends.ts";
import { emptyBetweenSaid, emptyPages, newNotes, pageSaid, pagesSaid, ruledEnd } from "./word-said.ts";

interface Drawn {
  readonly p: Paths;
  readonly laid: Laid;
  readonly by: LaidPages;
}

/** The file's lines and pages; "none" with nothing to go by, "refused" where LibreOffice does not open it, null where the layout did not come to an end. */
async function drawnIn(dir: string, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Promise<Drawn | "none" | "refused" | null> {
  mkdirSync(dir);
  const p = pathsOf(join(dir, "file.docx"));
  writeFileSync(p.file, bytes);
  const turn = await openTurn(p, newHost());
  await turn.close();
  const by = await laidOut(p, bytes, env, limit);
  if (!by.ok) return by.why === null ? "none" : by.why === "load_failed" ? "refused" : null;
  if (by.off.length > 0) return "none";
  const lines = folderLines(p.folder);
  const { pages } = by;
  return { p, by, laid: { pages, lines, placing: placed(pages, lines, marginLines(p.folder)) } };
}

/** More words than this are a clause that a heading's style numbers, and no heading. */
const HEADING = 14;
/** Whether a note is of a heading, or of headings one under the other, one of which is such a clause. */
const isClause = (n: PageNote, { lines }: Laid): boolean =>
  n.key.startsWith("heading ") && [...n.seen.matchAll(/\{([0-9a-z]{6})\}/gu)].some(([, a]) => lines.some((l) => l.anchor === a && l.heading !== undefined && l.draws.words.length > HEADING));

/** A last page of a few lines that a heading starts is a part of its own, and none that ran over. */
const startsPart = (n: PageNote, { lines, placing }: Laid): boolean => isFew(n) && lines[placing.ends[n.page - 2]?.next ?? -1]?.heading !== undefined;

const notesOf = (laid: Laid): PageNote[] => {
  const kept = saveNotes(laid).filter((n) => !isFull(n) && !startsPart(n, laid) && !isClause(n, laid));
  // A table named at the foot of the page before takes its empty rows along: they are not to be taken out.
  const ruled = ruledEnd(laid).filter((r) => !kept.some((n) => n.page === r.page - 1));
  return [...emptyPages(laid), ...ruled, ...emptyColumn(laid), ...kept];
};

/** Faults of a file's package that one line gives as the reason. */
const WHY = 3;

/** A file LibreOffice does not open, though it opens a plain one, and opened the file as it was; null where it opens none. */
async function notOpened(dir: string, old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Promise<Finding[] | null> {
  const plain = await drawnIn(join(dir, "plain"), docxStarter("letter"), env, limit);
  if (plain === null || typeof plain === "string") return null;
  if (old !== null && (await drawnIn(join(dir, "was"), old, env, limit)) === "refused") return [];
  const [now, was] = [bytes, old].map((b) => (b === null ? null : openPackage(b, DEFAULT_LIMITS)));
  // What keeps Word from opening it is said already, and is the reason here too.
  if (now?.ok === true && wordStops(now.doc).some((f) => f.key.startsWith("stops Word"))) return [];
  const why = now?.ok === true ? newFaults(was?.ok === true ? was.doc : null, now.doc) : [];
  const open = { key: "LibreOffice does not open", at: "the file", rank: 0 } as const;
  return [
    why.length === 0
      ? { ...open, seen: "LibreOffice does not open it, though it opens others, so another program may refuse it too", fix: "Find what in it stands against the format's rules, and mend that" }
      : { ...open, seen: `LibreOffice does not open it, and another program may refuse it too: ${why.slice(0, WHY).join("; ")}${why.length > WHY ? `; and ${why.length - WHY} more` : ""}`, fix: `Mend ${why.length === 1 ? "that" : "those"}` },
  ];
}

/** Whether the file records new changes: its pages are drawn with what they take out and put in, one after the other, and end elsewhere once they are answered. */
function redlined(old: Uint8Array | null, bytes: Uint8Array): boolean {
  const [was, now] = [old, bytes].map((b) => (b === null ? null : openPackage(b, DEFAULT_LIMITS)));
  return now?.ok === true && recordsAnew(was?.ok === true ? was.doc : null, now.doc);
}

/** A page of a few lines is one thing, however many of them it is. */
const onePerPage = (notes: readonly PageNote[]): PageNote[] => notes.filter((n, k) => notes.findIndex((x) => x.page === n.page) === k);

/** The words Word's own pages of the file start with, as it last laid it out. */
function startsIn(bytes: Uint8Array): string[] {
  const r = openPackage(bytes, DEFAULT_LIMITS);
  return r.ok ? ownPages(r.doc) : [];
}

/** What the file's own marks say of its pages, where these cannot be drawn: the empty ones that its breaks make and the old file has not, and tables that go on with no first row over them. */
function byMarks(old: Uint8Array | null, bytes: Uint8Array): Finding[] {
  const [before = null, after = null] = [old, bytes].map((b) => {
    const read = b === null ? null : openPackage(b, DEFAULT_LIMITS);
    return read?.ok === true ? read.doc : null;
  });
  if (after === null) return [];
  const [was, now] = [before === null ? [] : emptyBetween(before), emptyBetween(after)];
  const empty = was.length < now.length ? emptyBetweenSaid(now.filter((n) => !was.some((w) => w.before === n.before))) : [];
  return [...empty, ...headlessTables(before, after)];
}

/** What the pages show now and did not show then; null where they were not drawn within the limit. */
export async function wordPages(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Promise<Finding[] | null> {
  const dir = copyFolder("ao-check-");
  try {
    const now = await drawnIn(join(dir, "now"), bytes, env, limit);
    if (now === "refused") return await notOpened(dir, old, bytes, env, limit);
    if (now === null) return null;
    if (now === "none") return byMarks(old, bytes);
    if (redlined(old, bytes)) return [];
    const { laid } = now;
    const notes = notesOf(laid);
    const starts = old === null ? startsIn(bytes) : [];
    if (starts.length > 0) return pagesSaid(onePerPage(asWordEnds(notes, laid, starts)), laid);
    const spill = spillNote(laid);
    const feet = old === null ? [] : await pushedFeet(now.p, old, now.by, env, limit);
    const paged = (b: Uint8Array, l: Laid): ReturnType<typeof listedAstray> => {
      const r = openPackage(b, DEFAULT_LIMITS);
      return r.ok ? listedAstray(pagedContents(r.doc), l) : [];
    };
    const astray = paged(bytes, laid);
    const pushed = feet.map((f) => pageSaid({ key: `foot ${f.page}`, page: f.page, at: `page ${f.page}`, seen: `it ${f.seen}`, fix: f.fix }, laid));
    const cut = [...cutNumbers(laid), ...cutSigns(laid), ...cutLabels(laid), ...cutWords(laid)].length > 0;
    if (notes.length === 0 && !cut && astray.every((l) => l.length === 0) && (spill === null || old === null)) return pushed;
    const was = old === null ? "none" : await drawnIn(join(dir, "was"), old, env, limit);
    if (was === null || was === "refused") return null;
    // What the end of the first page parts is said there, and is why the file runs over.
    const parted = notes.some((n) => n.page === 1);
    const grown = spill !== null && !parted && was !== "none" && was.laid.pages.length === 1 ? [spill] : [];
    const made = [...notes, ...grown];
    const fresh = (was === "none" ? made : newNotes(made, laid, notesOf(was.laid), was.laid)).filter((n) => !feet.some((f) => f.page === n.page));
    const listed = listedSaid(astray, old === null || was === "none" ? null : paged(old, was.laid));
    const before = was === "none" ? null : was.laid;
    return [...listed, ...cutSaid(laid, before), ...cutWordsSaid(laid, before, wordsNamed(laid.lines, wideIn(bytes))), ...pushed, ...pagesSaid(onePerPage(fresh), laid)];
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}
