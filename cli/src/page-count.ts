// A save's page counts, once its own turn has written the agent's lines: each ⟦field NUMPAGES⟧ the save typed in a
// header or footer holds as its stored result the count of the saved file's pages as ao look's converter lays them out
// (the clean look, word-look.ts), so a viewer that does not count the pages again shows what ao look shows. Where the
// count differs, a turn of its own writes it: the field replaced by one holding the count, inside the save's own
// change when it is tracked. ao undo's record of the save ends at the version that turn writes. With no converter, or
// a layout that fails, the field keeps the count it was typed with, and the receipt says nothing.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import type { AnchorId, CallId, DocOp, VersionId } from "@agentic-office/types";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import { officeConverter, openDrawing } from "@agentic-office/service/render";
import { aoHost } from "@agentic-office/host/host";
import { openTurn } from "@agentic-office/host/session";
import { readHost, readUndos, writeUndos, type Paths } from "@agentic-office/host/state";
import type { laidOutAgain } from "./layout.ts";
import type { Limit } from "./limit.ts";
import { wordLook } from "./word-look.ts";

type Laid = Awaited<ReturnType<typeof laidOutAgain>>;

const FILE = "header-footer.md";
const COUNT = /⟦field NUMPAGES: "(\d+)"⟧/gu;

/** Each line of header-footer.md, by its anchor, with the NUMPAGES tokens it holds. */
function countsOf(text: string): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const line of text.split("\n")) {
    const anchor = /^\{([0-9a-z]{6})\} /u.exec(line)?.[1];
    if (anchor !== undefined)
      out.set(
        anchor,
        [...line.matchAll(COUNT)].map((m) => m[0]),
      );
  }
  return out;
}

/** The NUMPAGES tokens the save typed: on lines of the folder now that the base's same line did not hold. */
function typedCounts(
  base: ReadonlyMap<string, string>,
  folder: string,
): { readonly anchor: AnchorId; readonly token: string }[] {
  const path = join(folder, FILE);
  if (!existsSync(path)) return [];
  const was = countsOf(base.get(FILE) ?? "");
  return [...countsOf(readFileSync(path, "utf8"))].flatMap(([anchor, tokens]) =>
    tokens
      .filter((t) => !(was.get(anchor) ?? []).includes(t))
      .map((token) => ({ anchor: anchor as AnchorId, token })),
  );
}

/** The saved file's page count as ao look's converter lays it out; null with no converter or a failed layout. */
async function pageCount(p: Paths, env: NodeJS.ProcessEnv, limit: Limit): Promise<number | null> {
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
    const count = drawn.value.pageCount;
    drawn.value.close();
    return count;
  } catch {
    return null;
  } finally {
    await engine.close();
  }
}

/** One turn that writes `count` into each typed field; the folder it opened on, or null when nothing was written. */
async function countTurn(
  p: Paths,
  fields: readonly { readonly anchor: AnchorId; readonly token: string }[],
  count: number,
  before: VersionId,
): Promise<ReadonlyMap<string, string> | null> {
  const host = readHost(p);
  if (host === null) return null;
  const t = await openTurn(p, host);
  const was = t.door.onDisk().version;
  let wrote = false;
  try {
    const draft = t.doc.drafts().find((d) => d.file === t.file)?.draft;
    const token = `⟦field NUMPAGES: "${count}"⟧`;
    const ops: DocOp[] = fields.map((f) => ({
      op: "replace_text",
      anchor: f.anchor,
      expect: f.token,
      replace: token,
      fields: [token],
    }));
    if (draft !== undefined) {
      const call = `ao-pages-${host.turns + 1}` as CallId;
      const out = await t.doc.apply(t.file, { base: draft, ops }, call);
      wrote = out.result.outcome === "applied";
    }
  } finally {
    const closed = await t.close([before]);
    if (closed.documents.some((d) => d.applied === "failed_checks")) wrote = false;
  }
  const now = t.door.onDisk().version;
  const undos = readUndos(p);
  if (now !== was && undos.at(-1)?.before === before)
    writeUndos(p, [...undos.slice(0, -1), { before, after: now }]);
  return wrote && now !== was ? t.base : null;
}

/**
 * After a save's own turn and its tables of contents: each NUMPAGES field the save typed given the saved file's page
 * count, the folder laid out again by `lay` from the layout the turn opened on where it wrote, and the receipt's line.
 */
export async function pageCountPass(
  p: Paths,
  before: VersionId,
  base: ReadonlyMap<string, string>,
  lay: (since?: ReadonlyMap<string, string>) => Promise<Laid>,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<{ readonly laid: Laid | null; readonly line: string | null }> {
  const typed = typedCounts(base, p.folder);
  if (typed.length === 0) return { laid: null, line: null };
  const count = await pageCount(p, env, limit);
  if (count === null) return { laid: null, line: null };
  const off = typed.filter((f) => f.token !== `⟦field NUMPAGES: "${count}"⟧`);
  const said = `⟦field NUMPAGES⟧ holds ${count}, the pages of the file as LibreOffice lays it out; Word counts them again as it opens the file.`;
  if (off.length === 0) return { laid: null, line: said };
  const since = await countTurn(p, off, count, before);
  if (since === null) return { laid: null, line: null };
  return { laid: await lay(since), line: said };
}
