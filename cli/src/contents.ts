// A save's tables of contents, once its own turn has written the agent's lines: a turn of their own updates each one
// whose entries no longer match the headings (update_toc), so a fault there never holds back the agent's lines. The
// page numbers then come from the saved file's pages as the converter of ao look lays them out, read as text, each
// heading's page found from the folder's lines; a third turn writes them where they differ. With no converter the
// numbers stay the old entries' and the receipt says they were not checked.
import { readFileSync } from "node:fs";
import type { AnchorId, CallId, VersionId } from "@agentic-office/types";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import { updateContents, type ContentsOutcome } from "@agentic-office/service/ao";
import { officeConverter, openDrawing } from "@agentic-office/service/render";
import { aoHost } from "@agentic-office/host/host";
import { openTurn } from "@agentic-office/host/session";
import { readHost, readUndos, writeUndos, type Paths } from "@agentic-office/host/state";
import type { laidOutAgain } from "./layout.ts";
import type { Limit } from "./limit.ts";
import { bodyLinesOf, folderLines, pageSpans } from "./page-lines.ts";
import { wordLook } from "./word-look.ts";

/** The most pages update_toc takes (its schema). */
const MOST = 5000;

/** One turn that updates the tables of contents, with these pages when given; what it did, and the file's version. */
export async function contentsTurn(
  p: Paths,
  pages: ReadonlyMap<AnchorId, number> | null,
  keep: readonly VersionId[],
): Promise<{ readonly outcome: ContentsOutcome; readonly version: VersionId | null }> {
  const host = readHost(p);
  if (host === null) return { outcome: "refused", version: null };
  const t = await openTurn(p, host);
  const call = `ao-contents-${host.turns + 1}` as CallId;
  const out = await updateContents(t.doc, t.file, pages, call);
  const closed = await t.close(keep);
  const failed = closed.documents.some((d) => d.applied === "failed_checks");
  return { outcome: failed ? "refused" : out, version: t.door.onDisk().version };
}

/** Each folder line's page in the file on disk as the converter lays it out; null with no converter or no drawing. */
export async function linePages(
  p: Paths,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<Map<AnchorId, number> | null> {
  const transport = aoHost().converter(env, limit);
  if (transport === null) return null;
  const engine = pdfiumEngine();
  try {
    const bytes = new Uint8Array(readFileSync(p.file));
    const clean = wordLook(bytes, "clean");
    const drawn = await openDrawing(
      { name: p.name, bytes: typeof clean === "string" ? bytes : clean },
      { converter: officeConverter(transport), engine },
      limit.left(),
    );
    if (!drawn.ok) return null;
    const pages = drawn.value.pages.map((g) => ({
      page: g.page,
      lines: g.lines.map((l) => l.text),
    }));
    drawn.value.close();
    const lines = folderLines(p.folder);
    const spans = pageSpans(bodyLinesOf(pages), lines);
    const out = new Map<AnchorId, number>();
    spans.forEach((s, k) => {
      if (s === null) return;
      const next = spans.slice(k + 1).find((x) => x !== null)?.first ?? lines.length;
      for (let i = s.first; i < Math.max(next, s.last + 1) && out.size < MOST; i++) {
        const anchor = lines[i]?.anchor as AnchorId | undefined;
        if (anchor !== undefined && !out.has(anchor)) out.set(anchor, pages[k]?.page ?? 0);
      }
    });
    return out;
  } finally {
    await engine.close();
  }
}

type Laid = Awaited<ReturnType<typeof laidOutAgain>>;

/**
 * After a save's own turn wrote the file: its tables of contents updated, then given their pages; the folder laid out
 * again by `lay`, and ao undo's record of the save made to end at the last version; the line the receipt adds.
 */
export async function contentsPass(
  p: Paths,
  before: VersionId,
  lay: () => Promise<Laid>,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<{ readonly laid: Laid; readonly line: string | null }> {
  const toc = await contentsTurn(p, null, [before]);
  const laid = await lay();
  if (toc.outcome !== "updated") return { laid, line: contentsLine(toc.outcome, false) };
  const pages = await linePages(p, env, limit);
  const paged = pages === null ? null : await contentsTurn(p, pages, [before]);
  const again = paged?.outcome === "updated" ? await lay() : null;
  const last = paged?.outcome === "updated" ? paged.version : toc.version;
  const undos = readUndos(p);
  if (last !== null && undos.at(-1)?.before === before)
    writeUndos(p, [...undos.slice(0, -1), { before, after: last }]);
  const written = [...new Set([...laid.written, ...(again?.written ?? [])])].sort();
  return {
    laid: { ...laid, written },
    line: contentsLine("updated", paged !== null && paged.outcome !== "refused"),
  };
}

/** What the receipt says of the tables of contents: updated, and whether a layout checked their page numbers. */
export function contentsLine(updated: ContentsOutcome, checked: boolean): string | null {
  if (updated === "same") return null;
  if (updated === "refused")
    return "The table of contents was not updated: it is as it was before this save.";
  return checked
    ? "The table of contents was updated to the headings, with their pages as LibreOffice lays them out."
    : "The table of contents was updated to the headings; its page numbers were not checked, as no LibreOffice was found.";
}
