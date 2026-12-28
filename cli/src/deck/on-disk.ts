// A deck's folder on disk: each file of a layout written under a temporary name and renamed, the read-only ones with mode
// 0444, and the layout's base kept in the state folder. The file laid out as it is on disk, with what its first open kept.
import { existsSync, mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import type { VersionId } from "@agentic-office/files";
import { readJson, writeJson, type HostRecord, type Paths } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { z } from "zod";
import { aoPorts, type Ports } from "../ports.ts";
import { isScratch } from "../working.ts";
import { openDeckTurn } from "./engine.ts";
import { overflowing, overflowingLeft, ownAtOpen } from "./faults.ts";
import { isEditable, type DeckBase, type Layout } from "@agentic-office/deck/folder";
import { laidFrom } from "@agentic-office/deck/laid-out";
import type { Before } from "@agentic-office/deck/lone-words";

const SlideSchema = z.strictObject({
  anchor: z.string(),
  number: z.number(),
  file: z.string(),
  part: z.string().default(""),
  title: z.nullable(z.string()),
  layout: z.string(),
  section: z.nullable(z.string()),
  hidden: z.boolean(),
});
const BaseSchema = z.strictObject({
  schema: z.literal(1),
  version: z.string(),
  slides: z.array(SlideSchema),
  pieces: z.array(z.string()),
  names: z.array(z.tuple([z.string(), z.string()])),
  bullets: z.array(z.tuple([z.string(), z.string()])),
  layouts: z.record(z.string(), z.array(z.string())),
  footers: z.nullable(z.record(z.string(), z.array(z.string()))).default(null),
  comes: z.nullable(z.record(z.string(), z.array(z.string()))).default(null),
  usualBacks: z
    .record(
      z.string(),
      z.strictObject({ color: z.nullable(z.string()), usual: z.boolean(), fill: z.nullable(z.string()) }),
    )
    .default({}),
  grounds: z.record(z.string(), z.array(z.string())).default({}),
  filled: z.nullable(z.array(z.string())).default(null),
  masters: z
    .strictObject({
      labels: z.array(z.string()),
      pieces: z.array(z.tuple([z.string(), z.array(z.string())])),
    })
    .default({ labels: [], pieces: [] }),
  quiet: z.record(z.string(), z.array(z.string())).default({}),
  advised: z.record(z.string(), z.number()).default({}),
  ink: z.record(z.string(), z.array(z.number())).default({}),
  files: z.record(z.string(), z.string()),
});

/** A base kept as text, as it was. */
export const baseFrom = (text: string): DeckBase => BaseSchema.parse(JSON.parse(text));

const basePath = (p: Paths): string => join(p.state, "deck-base.json");

export const readBase = (p: Paths): DeckBase | null => readJson(basePath(p), BaseSchema);

/** The file laid out as it is on disk now, in a turn of its own. */
export function laidOut(
  p: Paths,
  host: HostRecord,
  ports: Ports,
  was: Before | null = null,
  keep: readonly VersionId[] = [],
  flagged: ReadonlySet<string> = new Set(),
): Promise<Layout> {
  const guide = host.guide === undefined ? {} : { guide: host.guide };
  return laidFrom(openDeckTurn(p, host, ports), { base: readBase(p), own: ownAtOpen(p), was, flagged, keep, ...guide });
}

export async function laidOutNow(
  p: Paths,
  host: HostRecord,
  env: NodeJS.ProcessEnv,
  base: DeckBase | null,
): Promise<Layout> {
  const ports = aoPorts(env);
  try {
    return await laidOut(p, host, ports, null, [], base === null ? overflowingLeft(p) : overflowing(base));
  } finally {
    await ports.close();
  }
}

let temps = 0;
function put(folder: string, path: string, text: string, editable: boolean): void {
  const to = join(folder, path);
  mkdirSync(dirname(to), { recursive: true });
  const temp = join(dirname(to), `.ao-${process.pid}-${++temps}`);
  writeFileSync(temp, text, { mode: editable ? 0o644 : 0o444 });
  try {
    renameSync(temp, to);
  } catch (error) {
    rmSync(temp, { force: true });
    throw error;
  }
}

/**
 * The layout written: every file, but an editable one `keep` holds, which gets that text; `keep` may also hold a file
 * the layout has none of (a new slide the save did not write). A file in neither is removed, but the agent's scratch
 * under work/ and a file of its own that is no slide's, which no layout wrote. Then the base.
 */
export function writeLayout(
  p: Paths,
  layout: Layout,
  keep: ReadonlyMap<string, string | null> = new Map(),
): void {
  const was = readBase(p)?.files;
  const own = (path: string): boolean => was !== undefined && !isEditable(path) && !(path in was);
  for (const path of filesUnder(p.folder))
    if (keep.get(path) === null || (!layout.files.has(path) && !keep.has(path) && !isScratch(path) && !own(path)))
      rmSync(join(p.folder, path));
  // A deck with no slide has no file there, and its new slides' files go in it.
  mkdirSync(join(p.folder, "slides"), { recursive: true });
  for (const [path, f] of layout.files) {
    const text = keep.has(path) ? keep.get(path) : f.text;
    if (text != null) put(p.folder, path, text, f.editable);
  }
  for (const [path, text] of keep) if (text !== null && !layout.files.has(path)) put(p.folder, path, text, true);
  writeJson(basePath(p), { schema: 1, ...layout.base });
}

/** README.md alone, for a folder that holds edits: an open can ask for another form of it. */
export const writeGuide = (p: Paths, layout: Layout): void =>
  put(p.folder, "README.md", layout.files.get("README.md")?.text ?? "", false);

/** A text file's words: with no byte order mark, and a `\n` at each line's end, as some editors write neither. */
const plain = (text: string): string => text.replace(/^\uFEFF/u, "").replaceAll("\r\n", "\n");

/** The folder's editable files as they are now, by path. */
export function folderNow(p: Paths): Map<string, string> {
  return new Map(
    filesUnder(p.folder)
      .filter(isEditable)
      .map((path) => [path, plain(readFileSync(join(p.folder, path), "utf8"))] as const),
  );
}

/** The files that differ from the base: changed, added or gone. */
export function unsavedOf(p: Paths, base: DeckBase): string[] {
  const now = folderNow(p);
  const changed = [...now].filter(([path, text]) => base.files[path] !== text).map(([x]) => x);
  const gone = Object.keys(base.files).filter(
    (path) => isEditable(path) && !existsSync(join(p.folder, path)),
  );
  const strays = filesUnder(p.folder).filter((path) => !isEditable(path) && !(path in base.files));
  return [...changed, ...gone.map((x) => `${x} (deleted)`), ...strays];
}
