// A save's page counts, once its own turn has written the agent's lines: each ⟦field NUMPAGES⟧ of a header or footer
// that the saved file holds keeps as its stored result the count of the saved file's pages as ao look's converter lays
// them out (the clean look, word-look.ts), so a viewer that does not count the pages again shows what ao look shows,
// after a later save that moves the pages too. Where the count differs, a turn of its own writes it: the field
// replaced by one holding the count, inside the agent's own pending insertion where it is one, else directly, as Word
// writes a count it lays out, tracked edits or not (inference). A count that was wrong before the save is said to have
// been, from the file as it was laid out too. ao undo's record of the save ends at the version that turn writes. With
// no converter, or a layout that fails, the field keeps its count, and the receipt says nothing.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { plural } from "@agentic-office/contracts/view";
import type { AnchorId, CallId, DocOp, VersionId } from "@agentic-office/types";
import { folderText } from "@agentic-office/host/page-marks";
import { openTurn } from "@agentic-office/host/session";
import { readHost, readUndos, writeUndos, type Paths } from "@agentic-office/host/state";
import { laidPages, laysOutAs } from "./laid-pages.ts";
import type { laidOutAgain } from "./layout.ts";
import type { Limit } from "./limit.ts";

type Laid = Awaited<ReturnType<typeof laidOutAgain>>;

const FILE = "header-footer.md";
const COUNT = /⟦field NUMPAGES: "(\d+)"⟧/gu;

/** A line's NUMPAGES tokens, and whether the agent's own pending insertion under it holds one. */
interface Counts {
  readonly tokens: string[];
  own: boolean;
}

/** Each line of header-footer.md, by its anchor, with its NUMPAGES tokens (Counts). */
function countsOf(text: string): Map<string, Counts> {
  const out = new Map<string, Counts>();
  let at: Counts | undefined;
  for (const line of text.split("\n")) {
    const anchor = /^\{([0-9a-z]{6})\} /u.exec(line)?.[1];
    if (anchor !== undefined) {
      at = { tokens: [...line.matchAll(COUNT)].map((m) => m[0]), own: false };
      out.set(anchor, at);
    } else if (
      at !== undefined &&
      /^\s*↳ your pending insertion, [^:]*: ".*⟦field NUMPAGES/u.test(line)
    )
      at.own = true;
  }
  return out;
}

/** A NUMPAGES field of header-footer.md: its line, its token, whether the save typed it, whether it is the agent's own. */
interface Field {
  readonly anchor: AnchorId;
  readonly token: string;
  readonly typed: boolean;
  readonly own: boolean;
}

/** Each NUMPAGES token of the folder the save left; typed: one the base's same line did not hold. */
function countFields(base: ReadonlyMap<string, string>, folder: string): Field[] {
  const path = join(folder, FILE);
  if (!existsSync(path)) return [];
  const was = countsOf(base.get(FILE) ?? "");
  return [...countsOf(folderText(path))].flatMap(([anchor, c]) =>
    c.tokens.map((token) => ({
      anchor: anchor as AnchorId,
      token,
      typed: !(was.get(anchor)?.tokens ?? []).includes(token),
      own: c.own,
    })),
  );
}

/** A file's page count and the program that laid it out (page-drawer.ts); null with none or a failed layout. */
async function pageCount(
  p: Paths,
  bytes: Uint8Array,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<{ readonly count: number; readonly by: string } | null> {
  const laid = await laidPages(p, bytes, env, limit);
  return laid === null ? null : { count: laid.pages.length, by: laid.by };
}

/**
 * What the receipt adds where a count the file came with was not its page count before the save either, by the same
 * layout: else the count that changed reads as a change of the document's length. "" where it was, or none is known.
 */
function staleText(fields: readonly Field[], was: number | null, count: number): string {
  const held = fields.flatMap((f) => (f.typed ? [] : [Number(/\d+/u.exec(f.token)?.[0])]));
  const stale = [...new Set(held)].filter((n) => n !== was);
  if (was === null || stale.length === 0) return "";
  const length =
    was === count
      ? `had ${plural(was, "page")} then too, so this save did not change its length`
      : `had ${plural(was, "page")} then`;
  return ` The ${stale.join(" and ")} stored before this save was not its page count either: laid out the same way, the file ${length}.`;
}

/**
 * One turn that writes `count` into each field, `direct` or as the session tracks; the folder it opened on, or null
 * when nothing was written.
 */
async function countTurn(
  p: Paths,
  fields: readonly Field[],
  count: number,
  before: VersionId,
  direct: boolean,
): Promise<ReadonlyMap<string, string> | null> {
  const host = readHost(p);
  if (host === null || fields.length === 0) return null;
  const t = await openTurn(p, host, undefined, direct);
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
 * After a save's own turn and its tables of contents: each NUMPAGES field of the saved file given its page count, the
 * folder laid out again by `lay` from the layout the first turn opened on where one wrote, and the receipt's line where
 * the save typed a field or a count changed. `before`: the file as the save found it.
 */
export async function pageCountPass(
  p: Paths,
  before: { readonly version: VersionId; readonly bytes: Uint8Array },
  base: ReadonlyMap<string, string>,
  lay: (since?: ReadonlyMap<string, string>) => Promise<Laid>,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<{ readonly laid: Laid | null; readonly line: string | null }> {
  const fields = countFields(base, p.folder);
  if (fields.length === 0) return { laid: null, line: null };
  const counted = await pageCount(p, new Uint8Array(readFileSync(p.file)), env, limit);
  if (counted === null) return { laid: null, line: null };
  const { count, by } = counted;
  const off = fields.filter((f) => f.token !== `⟦field NUMPAGES: "${count}"⟧`);
  const said = `⟦field NUMPAGES⟧ holds ${count}, the pages of the file as ${by} lays it out; Word counts them again as it opens the file.`;
  if (off.length === 0) return { laid: null, line: fields.some((f) => f.typed) ? said : null };
  const laid = new Uint8Array(readFileSync(p.file));
  const own = await countTurn(
    p,
    off.filter((f) => f.own),
    count,
    before.version,
    false,
  );
  const plain = await countTurn(
    p,
    off.filter((f) => !f.own),
    count,
    before.version,
    true,
  );
  const since = own ?? plain;
  laysOutAs(new Uint8Array(readFileSync(p.file)), laid, env, by);
  if (since === null) return { laid: null, line: null };
  const was = off.every((f) => f.typed)
    ? null
    : await pageCount(p, before.bytes, env, limit);
  return { laid: await lay(since), line: `${said}${staleText(off, was?.by === by ? was.count : null, count)}` };
}
