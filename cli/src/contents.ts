// A save's tables of contents, once its own turn has written the agent's lines: a turn of their own updates each one
// whose entries no longer match the headings (update_toc), so a fault there never holds back the agent's lines. The
// page numbers then come from the saved file's pages as the converter of ao look lays them out, read as text, each
// line's page found from the folder's lines; a third turn writes them where they differ. A file whose face is not here
// is drawn in another, its pages ending elsewhere: they measure nothing, so each entry keeps the number it had. ao
// undo's record of the save ends at each version a turn writes, so a fault after one still leaves undo the whole save.
// The receipt says why page numbers were not checked: no converter, a layout that failed, a face not here, a write
// refused, or entries no layout checks.
import { readFileSync } from "node:fs";
import type { AnchorId, CallId, VersionId } from "@agentic-office/types";
import { pagesUncheckedText } from "@agentic-office/contracts/results";
import {
  contentsBefore,
  contentsNamed,
  contentsUnpaged,
  updateContents,
  type ContentsBefore,
  type ContentsNamed,
  type ContentsOutcome,
  type Unchecked,
} from "@agentic-office/service/ao";
import { openTurn } from "@agentic-office/host/session";
import { readHost, readUndos, writeUndos, type Paths } from "@agentic-office/host/state";
import { and } from "./and.ts";
import { marginLines, marginLinesIn } from "./drawn-words.ts";
import { laidOut, laysOutAs, type LaidPages } from "./laid-pages.ts";
import type { laidOutAgain } from "./layout.ts";
import type { Limit } from "./limit.ts";
import { LIBRE } from "./page-drawer.ts";
import { placed } from "./page-ends.ts";
import {
  bodyLinesIn,
  bodyLinesOf,
  folderLines,
  pageSpans,
  withoutEntries,
  type BodyLine,
} from "./page-lines.ts";
import { inFolderOrder } from "@agentic-office/service/folder";

/** Whether the folder's body shows a table of contents: a save of a file with none opens no turn for one. */
export const showsContents = (base: ReadonlyMap<string, string>): boolean =>
  bodiesOf(base).some((text) => /⟦(?:field TOC|table of contents)/u.test(text));

/** The texts of the body's files in a folder's, by path, in order. */
const bodiesOf = (folder: ReadonlyMap<string, string>): string[] =>
  [...folder]
    .filter(([path]) => path === "body.md" || path.startsWith("body/"))
    .sort(([a], [b]) => inFolderOrder(a, b))
    .map(([, text]) => text);

interface Turned {
  readonly outcome: ContentsOutcome;
  readonly unchecked: Unchecked | null;
  /** The folder as the file laid it out before the turn wrote: what the files a save kept were laid out from. */
  readonly base?: ReadonlyMap<string, string>;
  /** The turn's edits are tracked. */
  readonly tracked?: boolean;
}

/**
 * One turn that updates the tables of contents, with these pages when given, closed whatever happens in it; when it
 * writes the file, ao undo's record of the save that began at `before` ends at the version it wrote.
 */
async function contentsTurn(
  p: Paths,
  held: ContentsBefore["held"],
  pages: ReadonlyMap<AnchorId, number> | null,
  before: VersionId,
): Promise<Turned> {
  const host = readHost(p);
  if (host === null) return { outcome: "refused", unchecked: null };
  const t = await openTurn(p, host);
  const was = t.door.onDisk().version;
  let out: Turned = { outcome: "refused", unchecked: null, base: t.base };
  try {
    out = {
      ...(await updateContents(t.doc, t.file, held, pages, `ao-contents-${host.turns + 1}` as CallId)),
      base: t.base,
      tracked: t.tracked,
    };
  } finally {
    const closed = await t.close([before]);
    if (closed.documents.some((d) => d.applied === "failed_checks"))
      out = { outcome: "refused", unchecked: null, base: t.base };
  }
  const now = t.door.onDisk().version;
  const undos = readUndos(p);
  if (now !== was) {
    const others = undos.at(-1)?.before === before ? undos.slice(0, -1) : undos;
    writeUndos(p, [...others, { before, after: now }]);
  }
  return out;
}

/**
 * Each of the folder's `lines`' page as these pages show it, counted from 1: the page its own words are drawn on, and
 * for a line whose words are found on none, the page of the lines round it. `margins`: the headers' and footers' words.
 */
function pagesOf({ pages: drawn }: LaidPages, lines: readonly BodyLine[], margins: readonly string[]): Map<AnchorId, number> {
  const pages = withoutEntries(drawn, lines);
  const out = new Map<AnchorId, number>();
  const give = (at: number, k: number): void => {
    const anchor = lines[at]?.anchor as AnchorId | undefined;
    if (anchor !== undefined && !out.has(anchor)) out.set(anchor, pages[k]?.page ?? 0);
  };
  placed(pages, lines, margins).of.forEach((of, k) => of.forEach((at) => give(at, k)));
  const spans = pageSpans(bodyLinesOf(pages.map(({ page, lines }) => ({ page, lines }))), lines);
  spans.forEach((s, k) => {
    if (s === null) return;
    const next = spans.slice(k + 1).find((x) => x !== null)?.first ?? lines.length;
    for (let i = s.first; i < Math.max(next, s.last + 1); i++) give(i, k);
  });
  return out;
}

/** The file before a save wrote it: its version, its bytes and the folder's files then. */
export interface Before {
  readonly version: VersionId;
  readonly bytes: Uint8Array;
  readonly base: ReadonlyMap<string, string>;
}

/**
 * Whether a heading the file had stands on another page than before the save, both drawn the same way, in other faces
 * than the file's own; true where that cannot be told.
 */
async function headingsMoved(
  p: Paths,
  { bytes, base }: Before,
  now: LaidPages,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<boolean> {
  const drawn = await laidOut(p, bytes, env, limit);
  if (!drawn.ok || drawn.by !== now.by) return true;
  const was = pagesOf(drawn, bodyLinesIn(bodiesOf(base), base.get("styles.md")), marginLinesIn(base.get("header-footer.md") ?? ""));
  const lines = folderLines(p.folder);
  const pages = pagesOf(now, lines, marginLines(p.folder));
  return lines.some(({ heading, anchor }) => {
    const had = was.get(anchor as AnchorId);
    return heading !== undefined && had !== undefined && had !== pages.get(anchor as AnchorId);
  });
}

/** What became of the page numbers of the tables of contents after a save: laid out, written or not, or why not. */
type PagesOutcome =
  | { readonly k: "checked"; readonly wrote: boolean; readonly unchecked: Unchecked | null; readonly by: string }
  | { readonly k: "none" }
  | { readonly k: "failed"; readonly why: string }
  | { readonly k: "refused" }
  /** The pages were drawn without these faces of the file's; `moved`: a heading may stand on another page now. */
  | { readonly k: "faceless"; readonly off: readonly string[]; readonly moved: boolean };

/**
 * The entries given the pages the saved file is drawn on, `toc` the turn that brought them to the headings; left as
 * they are where the file is drawn without its own faces. `since`: the folder as the turn opened on it.
 */
async function pagesPass(
  p: Paths,
  file: Before,
  held: ContentsBefore["held"],
  toc: Turned,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<{ readonly pages: PagesOutcome; readonly since?: ReadonlyMap<string, string> | undefined }> {
  const unpaged = new Uint8Array(readFileSync(p.file));
  const drawn = await laidOut(p, unpaged, env, limit);
  if (!drawn.ok)
    return { pages: drawn.why === null ? { k: "none" } : { k: "failed", why: drawn.why } };
  const { off, by } = drawn;
  if (off.length > 0) {
    const moved = toc.outcome === "updated" || (await headingsMoved(p, file, drawn, env, limit));
    return { pages: { k: "faceless", off, moved } };
  }
  try {
    const paged = await contentsTurn(p, held, pagesOf(drawn, folderLines(p.folder), marginLines(p.folder)), file.version);
    laysOutAs(new Uint8Array(readFileSync(p.file)), unpaged, env, by);
    if (paged.outcome === "refused") return { pages: { k: "refused" }, since: paged.base };
    const wrote = paged.outcome === "updated";
    // An update that changed no number says nothing of the entries no layout checks: the first one did.
    const unchecked = wrote ? paged.unchecked : toc.unchecked;
    return { pages: { k: "checked", wrote, unchecked, by }, since: paged.base };
  } catch (error) {
    return { pages: { k: "failed", why: error instanceof Error ? error.message : String(error) } };
  }
}

type Laid = Awaited<ReturnType<typeof laidOutAgain>>;

/**
 * After a save's own turn wrote the file: its tables of contents brought to the headings, then, as any edit can move
 * a heading to another page, given the pages of a layout; the folder laid out again by `lay`, from the layout each
 * turn opened on, so a file the save kept for its refused lines takes the new entries too; the line the receipt adds;
 * what the receipt names the tables that either turn wrote an entry of, null where none did.
 */
export async function contentsPass(
  p: Paths,
  file: Before,
  lay: (since?: ReadonlyMap<string, string>) => Promise<Laid>,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<{ readonly laid: Laid; readonly line: string | null; readonly wrote: string | null }> {
  const { version: before } = file;
  const was = contentsBefore(file.bytes);
  const toc = await contentsTurn(p, was.held, null, before);
  const updated = toc.outcome === "updated";
  const laid = await lay(toc.base);
  const named = contentsNamed(file.bytes);
  if (toc.outcome === "refused")
    return {
      laid,
      line: `The ${named.list} was not updated: it is as it was before this save.`,
      wrote: null,
    };
  const { pages, since } = await pagesPass(p, file, was.held, toc, env, limit);
  const again = pages.k === "checked" && pages.wrote ? await lay(since) : null;
  const written = [...new Set([...laid.written, ...(again?.written ?? [])])].sort(inFolderOrder);
  const lost = [...laid.lost, ...(again?.lost ?? [])];
  return {
    laid: { ...laid, written, lost },
    line: [contentsLine(updated, pages, toc.tracked === true, named), unpagedLine(p, pages.k !== "faceless"), ...behindLines(was, p)]
      .filter((l) => l !== null)
      .join("\n") || null,
    wrote: updated || (pages.k === "checked" && pages.wrote) ? named.list.replace(/,$/u, "") : null,
  };
}

const REFRESH = "tell the user to click in it in Word and press F9";

/** The line that names the entries with no page number, those of new headings no layout placed; `tells`: what to do. */
function unpagedLine(p: Paths, tells: boolean): string | null {
  const bare = contentsUnpaged(new Uint8Array(readFileSync(p.file)));
  if (bare.length === 0) return null;
  const more = bare.length > 3 ? [`${bare.length - 3} more`] : [];
  const named = and([...bare.slice(0, 3).map((e) => `"${e}"`), ...more]);
  const none = `${bare.length === 1 ? "has" : "have"} no page number yet`;
  return `In the table of contents ${named} ${none}${tells ? `: ${REFRESH}` : ""}.`;
}

/** The line that says which table of contents this save left behind the headings, and why. */
const behindLines = (was: ContentsBefore, p: Paths): string[] =>
  was
    .behind(new Uint8Array(readFileSync(p.file)))
    .map(
      (why) =>
        `The table of contents was left as it was: ${why}. Its entries no longer fit the headings: ${REFRESH}.`,
    );

/**
 * What the receipt says of the tables of contents: their entries brought to the headings, and what became of their
 * page numbers, and that the change is tracked where the save's are; nothing where neither changed nor could be checked
 * for want of LibreOffice.
 */
function contentsLine(entries: boolean, pages: PagesOutcome, tracked: boolean, named: ContentsNamed): string | null {
  const line = updateLine(entries, pages, named);
  const wrote = entries || (pages.k === "checked" && pages.wrote);
  return line === null || !wrote || !tracked
    ? line
    : `${line} That is tracked too, each entry on its own.`;
}

function updateLine(entries: boolean, pages: PagesOutcome, { list, of, pages: numbers }: ContentsNamed): string | null {
  if (pages.k === "faceless") {
    const faces = and(pages.off.map((f) => `"${f}"`));
    const are = pages.off.length === 1 ? "is" : "are";
    const why = `${faces} ${are} not installed here, so ao cannot tell where its pages end: ${REFRESH}.`;
    return entries
      ? `The ${list} was updated to the ${of}, each with the page number it had. ${why}`
      : pages.moved
        ? `The ${list} keeps the page numbers it had, though ${of} may stand on other pages now. ${why}`
        : null;
  }
  const why =
    pages.k === "none"
      ? "no LibreOffice was found"
      : pages.k === "failed"
        ? `LibreOffice did not lay the file out (${pages.why})`
        : pages.k === "refused"
          ? "the file refused their write"
          : null;
  const but =
    pages.k === "checked" && pages.unchecked !== null
      ? `, but ${pagesUncheckedText(pages.unchecked)}`
      : "";
  const by = pages.k === "checked" ? pages.by : LIBRE;
  if (entries)
    return why === null
      ? `The ${list} was updated to the ${of}, with their pages as ${by} lays them out${but}.`
      : `The ${list} was updated to the ${of}; its page numbers were not checked, as ${why}.`;
  if (pages.k === "none" || (pages.k === "checked" && !pages.wrote)) return null;
  return why === null
    ? `The ${numbers} were brought to the pages as ${by} lays them out${but}.`
    : `The ${numbers} were not checked, as ${why}.`;
}
