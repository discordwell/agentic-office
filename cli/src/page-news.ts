// A save's lines on its pages: what a person would mind of where they end (page-notes.ts) that the file did not have
// when it was opened. The file as opened is laid out only once a note is to be held against it, and what it had is
// kept in the state folder for the saves after. Nothing is said with no converter, or of a layout past the call's
// limit.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { VersionIdSchema } from "@agentic-office/contracts";
import { plural } from "@agentic-office/contracts/view";
import { keptBytes, versionAt } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { readHost, readJson, writeJson, type Paths } from "@agentic-office/host/state";
import { holdsRevisions } from "@agentic-office/service/ao";
import { inFolderOrder } from "@agentic-office/service/folder";
import type { VersionId } from "@agentic-office/types";
import { z } from "zod";
import { and } from "./and.ts";
import { leavesBlank } from "./blank-equations.ts";
import { marginLines, marginLinesIn } from "./drawn-words.ts";
import { laidBy, laidPages, type LaidPages } from "./laid-pages.ts";
import { LIBRE } from "./page-drawer.ts";
import { endMarks, endsKept, keepEnds, type PageEnds } from "./page-marks.ts";
import { shortLastPage } from "./last-page.ts";
import { keepPages, pagesKept, type KeptPages } from "./kept-pages.ts";
import type { Limit } from "./limit.ts";
import { linesDown } from "./lines-down.ts";
import { placed } from "./page-ends.ts";
import { bodyLinesIn, folderLines, type BodyLine, type PageText } from "./page-lines.ts";
import { asked, noteLine, type Laid, type PageNote } from "./page-note.ts";
import { isFull } from "./full-page.ts";
import { saveNotes } from "./page-notes.ts";
import { backTo } from "./page-tails.ts";
import type { StillFault } from "./still-faults.ts";
import { footLines, savedFeet } from "./typed-foot.ts";

/** The file as opened: its version, its folder's texts, and once it was laid out, its pages and their notes. */
const OpenedSchema = z.strictObject({
  version: VersionIdSchema,
  /** The version the session's last save wrote: another on disk is a person's, and counts as opened anew. */
  last: VersionIdSchema,
  body: z.array(z.string()),
  styles: z.string(),
  margins: z.array(z.string()),
  laid: z.nullable(z.strictObject({ by: z.string(), pages: z.number().int(), keys: z.array(z.string()) })),
  /** Whether a save has said that the file, of one page as opened, has two. */
  grown: z.boolean(),
});
type Opened = z.infer<typeof OpenedSchema>;
const pathOf = (p: Paths): string => join(p.state, "pages-opened.json");

const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");

/** The file as opened, taken from the folder before this save where it is the first since, and kept with this save. */
function openedOf(p: Paths, { before, after, base }: Pick<Saved, "before" | "after" | "base">): Opened {
  const had = readJson(pathOf(p), OpenedSchema);
  const bodies = [...base].filter(([path]) => isBody(path)).sort(([a], [b]) => inFolderOrder(a, b));
  const opened: Opened =
    had !== null && (before === had.last || before === had.version)
      ? { ...had, last: after }
      : {
          version: before,
          last: after,
          body: bodies.map(([, text]) => text),
          styles: base.get("styles.md") ?? "",
          margins: marginLinesIn(base.get("header-footer.md") ?? ""),
          laid: null,
          grown: false,
        };
  writeJson(pathOf(p), opened);
  return opened;
}

const wordy = (lines: readonly BodyLine[]): boolean => lines.some((l) => l.draws.words.length > 0);

/** What the file had as it was opened, as `by` lays it out, at the first call that asks; null where it does not. */
async function hadAtOpen(
  p: Paths,
  opened: Opened,
  by: string,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<Opened["laid"]> {
  if (opened.laid?.by === by) return opened.laid;
  const lines = bodyLinesIn(opened.body, opened.styles);
  const bytes = wordy(lines) ? keptBytes(p, opened.version) : null;
  if (bytes === null && wordy(lines)) return null;
  const drawn: LaidPages | null = bytes === null ? { pages: [], by, off: [] } : await laidPages(p, bytes, env, limit);
  if (drawn?.by !== by) return null;
  const { pages } = drawn;
  const laid = {
    by,
    pages: pages.length,
    keys: saveNotes({ pages, lines, placing: placed(pages, lines, opened.margins) }).map((n) => n.key),
  };
  writeJson(pathOf(p), { ...opened, laid });
  return laid;
}

/** The ends of the pages, for the marks in the body; none for a file whose words were drawn in other widths, or whose
 * equations were left blank. */
const endsOf = (laid: Laid, { by, off }: LaidPages, env: NodeJS.ProcessEnv): PageEnds => ({
  by,
  marks: off.length > 0 || (by === LIBRE && leavesBlank(laid.lines, env)) ? [] : endMarks(laid),
});

/** What is known of a file's pages, and the program that laid them out. */
type Found = KeptPages & { readonly by: string };

/** What a layout tells of the file's pages, kept for the next open of the same bytes where LibreOffice made it. */
function foundIn(p: Paths, laid: Laid, drawn: LaidPages, notes: readonly PageNote[], env: NodeJS.ProcessEnv): Found {
  const { by, marks } = endsOf(laid, drawn, env);
  const found = { marks, pages: laid.pages.length, keys: notes.map((n) => n.key) };
  if (by === LIBRE) keepPages(p, env, found);
  return { ...found, by };
}

/** What an open or a save before told of the same bytes, where the folder's lines have the anchors it speaks of. */
function keptFor(p: Paths, lines: readonly BodyLine[], env: NodeJS.ProcessEnv): Found | null {
  const kept = pagesKept(p, env);
  const anchors = new Set(lines.map((l) => l.anchor));
  return kept?.marks.every((m) => anchors.has(m.anchor)) === true ? { ...kept, by: LIBRE } : null;
}

async function foundNow(
  p: Paths,
  lines: readonly BodyLine[],
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<Found | null> {
  const drawn = await laidPages(p, new Uint8Array(readFileSync(p.file)), env, limit);
  if (drawn === null) return null;
  const { pages } = drawn;
  const laid = { pages, lines, placing: placed(pages, lines, marginLines(p.folder)) };
  return foundIn(p, laid, drawn, saveNotes(laid), env);
}

/**
 * The pages of the file as an open found it, laid out by `limit`, kept with where they end; what a save's pages are
 * held against comes from the same layout. `texts`: the folder's files, by path; null where they hold edits the file
 * has not.
 */
export async function pagesOpened(
  p: Paths,
  texts: ReadonlyMap<string, string> | null,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<void> {
  const lines = folderLines(p.folder);
  if (endsKept(p) !== null || !wordy(lines)) return;
  const found = keptFor(p, lines, env) ?? (await foundNow(p, lines, env, limit));
  if (found === null) return;
  const { by, marks, pages, keys } = found;
  keepEnds(p, { by, marks });
  if (texts === null) return;
  const version = versionAt(p.file);
  const opened = openedOf(p, { before: version, after: version, base: texts });
  if (opened.version !== version || opened.laid !== null) return;
  writeJson(pathOf(p), { ...opened, laid: { by, pages, keys: [...keys] } });
}

/**
 * Where the pages end that a look read of the file on disk, `drawn`, written into a body that an open laid out from the
 * same file without them, as its converter was slow; the files that changed.
 */
export async function pagesLooked(p: Paths, drawn: LaidPages, env: NodeJS.ProcessEnv): Promise<string[]> {
  const host = readHost(p);
  if (host === null || endsKept(p) !== null) return [];
  const laidOut = await aoHost().sidecar(p.file).carried(host.session, host.file);
  const lines = folderLines(p.folder);
  if (laidOut?.version !== versionAt(p.file) || !wordy(lines)) return [];
  const { pages } = drawn;
  const laid = { pages, lines, placing: placed(pages, lines, marginLines(p.folder)) };
  const { by, marks } = foundIn(p, laid, drawn, saveNotes(laid), env);
  return keepEnds(p, { by, marks });
}

/** A second page of at most this many lines is the first one run over, not a file that grew. */
const OVER = 8;

/** The note of a file of one page as opened that now runs onto a second with a few lines. */
export function spillNote(laid: Laid): PageNote | null {
  const { pages, lines, placing } = laid;
  const second = pages.length === 2 ? linesDown(pages[1] as PageText, placing.body[1] ?? []) : 0;
  const end = placing.ends[0] ?? null;
  if (end === null || second === 0 || second > OVER) return null;
  const at = end.next;
  // A page that a break or a heading starts is a part of its own, and no first page run over.
  if (asked(lines, end) || lines[at]?.heading !== undefined) return null;
  return {
    key: GROWN,
    page: 2,
    at: "page 2",
    seen: `the file was one page when it was opened, and its last ${second === 1 ? "line" : `${second} lines`}, from {${lines[at]?.anchor ?? ""}} on, now ${second === 1 ? "stands" : "stand"} on a second`,
    fix: backTo(laid, 1, second),
  };
}
/** Its key: said once, for the file may well need its second page. */
const GROWN = "second page";

interface News {
  readonly notes: readonly PageNote[];
  readonly count: string;
  readonly by: string;
  readonly off: readonly string[];
  /** Whether it left the file's equations blank. */
  readonly blank: boolean;
  /** Whether the file holds tracked changes, which its pages are laid out without: a program that shows them ends its pages elsewhere. */
  readonly accepted: boolean;
}
const ACCEPTED = "with its tracked changes accepted";

/** What is new on the pages since the file was opened, null where that is not known; and where the pages end. */
async function newOn(
  p: Paths,
  save: Saved,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<{ readonly news: News | null; readonly ends: PageEnds | null }> {
  const opened = openedOf(p, save);
  const lines = folderLines(p.folder);
  if (!wordy(lines)) return { news: null, ends: null };
  const bytes = new Uint8Array(readFileSync(p.file));
  const drawn = await laidPages(p, bytes, env, limit);
  if (drawn === null) return { news: null, ends: null };
  const accepted = holdsRevisions(bytes);
  const { pages, by, off } = drawn;
  const laid = { pages, lines, placing: placed(pages, lines, marginLines(p.folder)) };
  const all = saveNotes(laid);
  const blank = by === LIBRE && leavesBlank(lines, env);
  const ends = { by, marks: foundIn(p, laid, drawn, all, env).marks };
  const spill = all.some((n) => n.page === 2) ? null : spillNote(laid);
  if (all.length === 0 && spill === null) return { news: { notes: [], count: "", by, off, blank, accepted }, ends };
  const had = await hadAtOpen(p, opened, by, env, limit);
  if (had === null) return { news: null, ends };
  const grown = had.pages === 1 && pages.length === 2 && !opened.grown;
  const found = [...(spill !== null && grown ? [spill] : []), ...all].filter((n) => !had.keys.includes(n.key));
  const notes = found.filter((n) => !isFull(n) || found.every((x) => x === n || (x.page !== n.page && x.page !== n.page + 1)));
  // A page full by a hair is said once, as though the file had had it.
  const full = notes.filter(isFull).map((n) => n.key);
  if (grown || full.length > 0)
    writeJson(pathOf(p), { ...opened, laid: { ...had, keys: [...had.keys, ...full] }, grown: opened.grown || grown });
  const counted = had.pages > 0 && had.pages !== pages.length;
  const news = {
    notes,
    count: counted ? ` (${had.pages} then, ${pages.length} now)` : "",
    by,
    off,
    blank,
    accepted,
  };
  return { news, ends };
}

/** A save that wrote the file: its versions, the folder's files before it, and the file as the session first read it. */
export interface Saved {
  readonly before: VersionId;
  readonly after: VersionId;
  readonly base: ReadonlyMap<string, string>;
  readonly seed: Uint8Array | null;
}

/** At most this many kinds of fault are said, and of each this many places after the first; the rest are counted. */
const KINDS = 3;
const PLACES = 8;

/** The notes of each kind, in the order given: a key is its kind, then the anchor it is of. */
function byKind(notes: readonly PageNote[]): PageNote[][] {
  const kinds = new Map<string, PageNote[]>();
  for (const n of notes) {
    const kind = n.key.replace(/ \{.*$/u, "");
    const had = kinds.get(kind);
    if (had === undefined) kinds.set(kind, [n]);
    else had.push(n);
  }
  return [...kinds.values()];
}

/** Its page and its line there, for one said before of another page. */
const pageOf = (n: PageNote): string => `page ${n.page} ${/\{.*\}/u.exec(n.key)?.[0] ?? ""}`.trimEnd();

/** The first of a kind in full, and where the same is so again. */
function kindLines([first, ...rest]: readonly PageNote[]): string[] {
  if (first === undefined) return [];
  const shown = rest.slice(0, PLACES);
  const more = rest.length - shown.length;
  const at = shown.map(pageOf);
  return [
    `- ${noteLine(first)}`,
    ...(rest.length === 0 ? [] : [`- the same on ${at.join(", ")}${more > 0 ? ` and ${more} more` : ""}`]),
  ];
}

/** How far the pages may differ from those of the person who opens the file. */
function elsewhere({ by, off, blank }: News): string {
  if (by !== LIBRE) return "";
  if (blank) return " (this LibreOffice draws no equation, so Word ends its pages elsewhere)";
  return off.length === 0
    ? " (Word can end a page a line or two elsewhere)"
    : ` (${and(off.map((f) => `"${f}"`))} ${off.length === 1 ? "is" : "are"} not installed here, so Word ends its pages elsewhere)`;
}

function newsLines(news: News): string[] {
  const { notes, count, by, accepted } = news;
  const kinds = byKind(notes);
  const more = kinds.slice(KINDS).flat().length;
  return notes.length === 0
    ? []
    : [
        `New on its pages since ao open${count}, ${laidBy(by)}${accepted ? ` ${ACCEPTED}` : ""}${elsewhere(news)}:`,
        ...kinds.slice(0, KINDS).flatMap(kindLines),
        ...(more > 0 ? [`- and ${more} more, which ao look names`] : []),
      ];
}

/** What a save says of its pages, and each fault that stands, for the end of the work (still-faults.ts). */
export interface PagesSaid {
  readonly lines: readonly string[];
  readonly faults: readonly StillFault[];
  /** Where the pages end; null where they are not laid out. */
  readonly ends: PageEnds | null;
}

/** Of the file on disk. `splits`: what the receipt says already of tables that new margins split. */
export async function pagesSaid(
  p: Paths,
  save: Saved,
  splits: readonly string[],
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<PagesSaid> {
  const { news, ends } = await newOn(p, save, env, limit);
  const notes = news?.notes ?? [];
  const signs = notes.some((n) => n.key.startsWith("signing"));
  const short = signs ? [] : await shortLastPage(p, save.base, env, limit);
  const feet = await savedFeet(p, save.seed, env, limit);
  // A new document's short last page is said in its own words, a table that new margins split at its line.
  const said = notes.filter(
    (n) =>
      !(short.length > 0 && n.key === "alone at the end") &&
      !splits.some((l) => l.includes(/\{[0-9a-z]{6}\}/u.exec(n.key)?.[0] ?? "\n")),
  );
  const counted = new Set(byKind(said).slice(KINDS).flat());
  const first = new Set(byKind(said).flatMap(([n]) => n ?? []));
  const foot = (of: typeof feet.notes): string[] => footLines(of, `As ${feet.by} lays the pages out, `, "");
  return {
    ends,
    lines: [
      ...short,
      ...foot(feet.notes),
      ...(news === null ? [] : newsLines({ ...news, notes: said })),
    ],
    faults: [
      ...feet.notes.map((f) => ({
        key: `foot ${f.page}`,
        at: `page ${f.page}`,
        seen: `it ${f.seen}`,
        fix: `${f.fix.slice(0, 1).toUpperCase()}${f.fix.slice(1)}`,
        rank: 2,
        named: true,
        line: foot([f])[0],
      })),
      ...notes.flatMap((n) => {
        const { key, at, seen, fix } = n;
        const rank = key.startsWith("signing") ? 2 : 3;
        return key === GROWN || isFull(n) ? [] : [{ key, at: news?.accepted === true ? `${at}, ${ACCEPTED}` : at, seen, fix, rank, named: !counted.has(n), line: first.has(n) ? noteLine(n) : pageOf(n) }];
      }),
    ],
  };
}
