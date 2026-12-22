// A save's tables of contents, once its own turn has written the agent's lines: a turn of their own updates each one
// whose entries no longer match the headings (update_toc), so a fault there never holds back the agent's lines. The
// page numbers then come from the saved file's pages as the converter of ao look lays them out, read as text, each
// line's page found from the folder's lines; a third turn writes them where they differ. ao undo's record of the save
// ends at each version a turn writes, so a fault after one still leaves undo the whole save. The receipt says why
// page numbers were not checked: no converter, a layout that failed, a write refused, or entries no layout checks.
import { readFileSync } from "node:fs";
import type { AnchorId, CallId, VersionId } from "@agentic-office/types";
import { pagesUncheckedText } from "@agentic-office/contracts/results";
import {
  contentsBefore,
  updateContents,
  type ContentsBefore,
  type ContentsOutcome,
  type Unchecked,
} from "@agentic-office/service/ao";
import { openTurn } from "@agentic-office/host/session";
import { readHost, readUndos, writeUndos, type Paths } from "@agentic-office/host/state";
import { laidOut, laysOutAs } from "./laid-pages.ts";
import type { laidOutAgain } from "./layout.ts";
import type { Limit } from "./limit.ts";
import { LIBRE } from "./page-drawer.ts";
import { bodyLinesOf, folderLines, pageSpans, withoutEntries } from "./page-lines.ts";
import { inFolderOrder } from "@agentic-office/service/folder";

/** Whether the folder's body shows a table of contents: a save of a file with none opens no turn for one. */
export const showsContents = (base: ReadonlyMap<string, string>): boolean =>
  [...base].some(
    ([path, text]) =>
      (path === "body.md" || path.startsWith("body/")) &&
      /⟦(?:field TOC|table of contents)/u.test(text),
  );

interface Turned {
  readonly outcome: ContentsOutcome;
  readonly unchecked: Unchecked | null;
  /** The folder as the file laid it out before the turn wrote: what the files a save kept were laid out from. */
  readonly base?: ReadonlyMap<string, string>;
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
    };
  } finally {
    const closed = await t.close([before]);
    if (closed.documents.some((d) => d.applied === "failed_checks"))
      out = { outcome: "refused", unchecked: null, base: t.base };
  }
  const now = t.door.onDisk().version;
  const undos = readUndos(p);
  if (now !== was && undos.at(-1)?.before === before)
    writeUndos(p, [...undos.slice(0, -1), { before, after: now }]);
  return out;
}

/** What a layout gave: each folder line's page, or why there is none. */
type Drawn =
  | { readonly k: "pages"; readonly pages: Map<AnchorId, number>; readonly by: string }
  | { readonly k: "none" }
  | { readonly k: "failed"; readonly why: string };

/** Each folder line's page in the file on disk as a save's program lays it out (page-drawer.ts), counted from 1. */
async function linePages(p: Paths, env: NodeJS.ProcessEnv, limit: Limit): Promise<Drawn> {
  const drawn = await laidOut(p, new Uint8Array(readFileSync(p.file)), env, limit);
  if (!drawn.ok) return drawn.why === null ? { k: "none" } : { k: "failed", why: drawn.why };
  const pages = drawn.pages.map(({ page, lines }) => ({ page, lines }));
  const lines = folderLines(p.folder);
  const spans = pageSpans(bodyLinesOf(withoutEntries(pages, lines)), lines);
  const out = new Map<AnchorId, number>();
  spans.forEach((s, k) => {
    if (s === null) return;
    const next = spans.slice(k + 1).find((x) => x !== null)?.first ?? lines.length;
    for (let i = s.first; i < Math.max(next, s.last + 1); i++) {
      const anchor = lines[i]?.anchor as AnchorId | undefined;
      if (anchor !== undefined && !out.has(anchor)) out.set(anchor, pages[k]?.page ?? 0);
    }
  });
  return { k: "pages", pages: out, by: drawn.by };
}

/** What became of the page numbers of the tables of contents after a save: laid out, written or not, or why not. */
type PagesOutcome =
  | { readonly k: "checked"; readonly wrote: boolean; readonly unchecked: Unchecked | null; readonly by: string }
  | { readonly k: "none" }
  | { readonly k: "failed"; readonly why: string }
  | { readonly k: "refused" };

type Laid = Awaited<ReturnType<typeof laidOutAgain>>;

/**
 * After a save's own turn wrote the file: its tables of contents brought to the headings, then, as any edit can move
 * a heading to another page, given the pages of a layout; the folder laid out again by `lay`, from the layout each
 * turn opened on, so a file the save kept for its refused lines takes the new entries too; the line the receipt adds;
 * whether either turn wrote an entry.
 */
export async function contentsPass(
  p: Paths,
  { version: before, bytes }: { readonly version: VersionId; readonly bytes: Uint8Array },
  lay: (since?: ReadonlyMap<string, string>) => Promise<Laid>,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<{ readonly laid: Laid; readonly line: string | null; readonly wrote: boolean }> {
  const was = contentsBefore(bytes);
  const toc = await contentsTurn(p, was.held, null, before);
  const laid = await lay(toc.base);
  if (toc.outcome === "refused")
    return {
      laid,
      line: "The table of contents was not updated: it is as it was before this save.",
      wrote: false,
    };
  const drawn = await linePages(p, env, limit);
  let pages: PagesOutcome = drawn.k === "pages" ? { k: "refused" } : drawn;
  let since: ReadonlyMap<string, string> | undefined;
  if (drawn.k === "pages")
    try {
      const unpaged = new Uint8Array(readFileSync(p.file));
      const paged = await contentsTurn(p, was.held, drawn.pages, before);
      laysOutAs(new Uint8Array(readFileSync(p.file)), unpaged, env, drawn.by);
      const wrote = paged.outcome === "updated";
      since = paged.base;
      // An update that changed no number says nothing of the entries no layout checks: the first one did.
      pages =
        paged.outcome === "refused"
          ? { k: "refused" }
          : { k: "checked", wrote, unchecked: wrote ? paged.unchecked : toc.unchecked, by: drawn.by };
    } catch (error) {
      pages = { k: "failed", why: error instanceof Error ? error.message : String(error) };
    }
  const again = pages.k === "checked" && pages.wrote ? await lay(since) : null;
  const written = [...new Set([...laid.written, ...(again?.written ?? [])])].sort(inFolderOrder);
  const lost = [...laid.lost, ...(again?.lost ?? [])];
  return {
    laid: { ...laid, written, lost },
    line: [contentsLine(toc.outcome === "updated", pages), ...behindLines(was, p)]
      .filter((l) => l !== null)
      .join("\n") || null,
    wrote: toc.outcome === "updated" || (pages.k === "checked" && pages.wrote),
  };
}

/** The line that says which table of contents this save left behind the headings, and why. */
const behindLines = (was: ContentsBefore, p: Paths): string[] =>
  was
    .behind(new Uint8Array(readFileSync(p.file)))
    .map(
      (why) =>
        `The table of contents was left as it was: ${why}. Its entries no longer fit the headings: tell the user to click in it in Word and press F9.`,
    );

/**
 * What the receipt says of the tables of contents: their entries brought to the headings, and what became of their
 * page numbers; nothing where neither changed nor could be checked for want of LibreOffice.
 */
function contentsLine(entries: boolean, pages: PagesOutcome): string | null {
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
      ? `The table of contents was updated to the headings, with their pages as ${by} lays them out${but}.`
      : `The table of contents was updated to the headings; its page numbers were not checked, as ${why}.`;
  if (pages.k === "none" || (pages.k === "checked" && !pages.wrote)) return null;
  return why === null
    ? `The table of contents' page numbers were brought to the pages as ${by} lays them out${but}.`
    : `The table of contents' page numbers were not checked, as ${why}.`;
}
