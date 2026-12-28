// Where ao keeps a document's folder and its hidden state: the folder `<file>.ao/` beside the file, and
// `<file>.ao/.state/` for what the session's doors hold between commands. Every state file is written to a
// temporary name beside it and renamed, so a reader or a kill sees the old file or the new one, and in bytes that no
// search and replace over the folder finds a word in (sealed.ts).
import { existsSync, mkdirSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from "node:fs";
import { basename, dirname, join, resolve } from "node:path";
import { FileIdSchema, VersionIdSchema, type OwnList } from "@agentic-office/contracts";
import { GUIDE_FORMS, type GuideForm, type KeptRows } from "@agentic-office/contracts/folder";
import type { Layout } from "@agentic-office/service/folder";
import type { AnchorId, FileId, SessionId, VersionId } from "@agentic-office/types";
import { SessionIdSchema, type Schema } from "@agentic-office/tools";
import { z } from "zod";
import { sealedText, unsealedText } from "./sealed.ts";

/** The folder's hidden state, which the folder store and every listing pass by. */
export const STATE_DIR = ".state";

export interface Paths {
  /** The document, absolute. */
  readonly file: string;
  /** Its name, as the session and the folder name it. */
  readonly name: string;
  readonly folder: string;
  readonly state: string;
  /** One file a version the door keeps, named by its version. */
  readonly versions: string;
  readonly host: string;
  readonly sidecar: string;
}

/**
 * The document a bare name names from inside that document's folder, `<name>.ao` or a folder under it: the file
 * beside the folder. Null where the name is a file here, or this is no folder of a document so named.
 */
function fromInside(name: string): string | null {
  if (basename(name) !== name || existsSync(name)) return null;
  for (let dir = process.cwd(); dirname(dir) !== dir; dir = dirname(dir)) {
    if (basename(dir) !== `${name}.ao`) continue;
    const file = dir.slice(0, -3);
    return existsSync(file) ? file : null;
  }
  return null;
}

/**
 * The document a path names: the path itself, or, where it names a document's folder, `<file>.ao`, the file the folder
 * stands for, so a command given the folder works on its document; or, from a shell that stands inside that folder,
 * the document its bare name names.
 */
export function documentOf(path: string): string {
  const bare = path.replace(/[\\/]+$/u, "");
  return bare.endsWith(".ao") && statSync(bare, { throwIfNoEntry: false })?.isDirectory() === true
    ? bare.slice(0, -3)
    : (fromInside(path) ?? path);
}

export function pathsOf(file: string): Paths {
  const abs = resolve(file);
  const folder = `${abs}.ao`;
  const state = join(folder, STATE_DIR);
  return {
    file: abs,
    name: basename(abs),
    folder,
    state,
    versions: join(state, "versions"),
    host: join(state, "host.json"),
    sidecar: join(state, "sidecar.json"),
  };
}

/**
 * What names the document's session between commands. `turns`: the turns run so far; each command is one. `track`:
 * --track was given, so edits are tracked even in a file that does not track; `author`: the name tracked edits carry;
 * `guide`: the form of the guide last asked for, which every later layout of the folder keeps.
 */
export interface HostRecord {
  readonly file: FileId;
  readonly session: SessionId;
  readonly turns: number;
  readonly track: boolean;
  readonly author: string;
  readonly guide?: GuideForm;
}

const HostSchema = z.strictObject({
  schema: z.literal(1),
  file: FileIdSchema,
  session: SessionIdSchema,
  turns: z.number().int().min(0),
  track: z.boolean(),
  author: z.string().min(1),
  guide: z.exactOptional(z.enum(GUIDE_FORMS)),
});

let temps = 0;

/** The whole file, through a temporary name in its own directory and a rename. */
export function writeAtomic(path: string, data: string | Uint8Array): void {
  mkdirSync(dirname(path), { recursive: true });
  const temp = join(dirname(path), `.${basename(path)}.${process.pid}-${++temps}.tmp`);
  writeFileSync(temp, data);
  try {
    renameSync(temp, path);
  } catch (error) {
    rmSync(temp, { force: true });
    throw error;
  }
}

/** A state file that is not as ao wrote it: what the agent changed can no longer be told. Nothing was written. */
export class StateDamaged extends Error {
  constructor(path: string, why: string) {
    const folder = path.slice(0, path.lastIndexOf(STATE_DIR));
    const name = basename(folder).slice(0, -3);
    super(
      `ao's own record in ${folder}${STATE_DIR}/ was changed by something other than ao, so ao cannot tell which lines of the folder you edited. Nothing was written or removed. Copy out the lines you edited, then run ao open "${name}" --fresh: it lays the folder out again from the file, without them. (${basename(path)}: ${why})`,
    );
  }
}

function jsonIn(path: string): unknown {
  try {
    return JSON.parse(unsealedText(readFileSync(path)));
  } catch (error) {
    throw new StateDamaged(path, error instanceof Error ? error.message : String(error));
  }
}

/** The JSON a state file holds, parsed by `schema`; null when the file is not there. A file that does not parse throws. */
export function readJson<T>(path: string, schema: Schema<T>): T | null {
  if (!existsSync(path)) return null;
  const parsed = z.safeParse(schema, jsonIn(path));
  if (!parsed.success)
    throw new StateDamaged(path, `it is not ao's state: ${z.prettifyError(parsed.error)}`);
  return parsed.data;
}

/** A state file's JSON, written whole. */
export const writeJson = (path: string, value: unknown): void =>
  writeAtomic(path, sealedText(JSON.stringify(value)));

export function readHost(p: Paths): HostRecord | null {
  const h = readJson(p.host, HostSchema);
  if (h === null) return null;
  const { schema: _, ...host } = h;
  return host;
}

export function writeHost(p: Paths, h: HostRecord): void {
  writeJson(p.host, { schema: 1, ...h });
}

/**
 * The body files the session laid out, in order, and the file each anchor's line is in: later turns keep them, so the
 * agent's next command finds the files it was editing. A save lays the body out anew, and its receipt names the files.
 */
const LayoutSchema = z.strictObject({
  paths: z.array(z.string()),
  fileOf: z.record(z.string(), z.string()),
});
const layoutPath = (p: Paths): string => join(p.state, "layout.json");

export function readLayout(p: Paths): Layout | null {
  const l = readJson(layoutPath(p), LayoutSchema);
  return l === null
    ? null
    : { paths: l.paths, fileOf: new Map(Object.entries(l.fileOf) as [AnchorId, string][]) };
}

/** A layout whose blocks are all known, as the host keeps it. */
export interface WholeLayout extends Layout {
  readonly fileOf: ReadonlyMap<AnchorId, string>;
}

export function writeLayout(p: Paths, l: WholeLayout): void {
  const fileOf = Object.fromEntries(l.fileOf);
  writeJson(layoutPath(p), { paths: l.paths, fileOf });
}

/** The next turn lays the body out anew: ao open --fresh. */
export const forgetLayout = (p: Paths): void => rmSync(layoutPath(p), { force: true });

/**
 * The tables a save of the session kept its last two rows together in by its own rule, each by the version that save
 * wrote: no later save keeps them again, so a keep the agent took off stays off; ao undo of that save, which takes the
 * keep back, forgets them, so a later save may keep them again.
 */
const KeptSchema = z.record(z.string(), VersionIdSchema);
const keptPath = (p: Paths): string => join(p.state, "kept-tables.json");
const keptOf = (p: Paths): Record<string, VersionId> => readJson(keptPath(p), KeptSchema) ?? {};

export const readKeptTables = (p: Paths): AnchorId[] => Object.keys(keptOf(p)) as AnchorId[];

/** The save that wrote `save` kept these tables so, or took that keep off again: a later one may keep those anew. */
export function keepTables(p: Paths, tables: readonly KeptRows[], save: VersionId): void {
  const of = (how: KeptRows["how"]): AnchorId[] =>
    tables.flatMap((t) => (t.how === how ? [t.table] : []));
  const [kept, freed] = [of("kept"), new Set<string>(of("freed"))];
  if (kept.length + freed.size === 0) return;
  const all = { ...Object.fromEntries(kept.map((t) => [t, save])), ...keptOf(p) };
  writeJson(keptPath(p), Object.fromEntries(Object.entries(all).filter(([t]) => !freed.has(t))));
}

/** The tables the save that wrote `save` kept, forgotten as ao undo takes that save back. */
export function forgetKept(p: Paths, save: VersionId): void {
  const all = Object.entries(keptOf(p)).filter(([, v]) => v !== save);
  writeJson(keptPath(p), Object.fromEntries(all));
}

/** The lists the file this one was made like used (ao new --like), which its new lists take while the session lasts. */
const OwnListsSchema = z.array(
  z.strictObject({ abstract: z.string(), style: z.string().nullable() }),
);
const ownListsPath = (p: Paths): string => join(p.state, "own-lists.json");

export const readOwnLists = (p: Paths): OwnList[] => readJson(ownListsPath(p), OwnListsSchema) ?? [];

export function keepOwnLists(p: Paths, lists: readonly OwnList[]): void {
  if (lists.length > 0) writeJson(ownListsPath(p), lists);
}

/** The table that looks as the tables of that file do (DocPolicy.ownTable), which the new file's first table takes. */
const ownTablePath = (p: Paths): string => join(p.state, "own-table.json");

export const readOwnTable = (p: Paths): string | null => readJson(ownTablePath(p), z.string());

export function keepOwnTable(p: Paths, table: string | null): void {
  if (table !== null) writeJson(ownTablePath(p), table);
}

/** Kept while the lines of a PDF are saved into the Word file made from it (DocPolicy.tablesAsTyped). */
const typedTablesPath = (p: Paths): string => join(p.state, "typed-tables.json");
export const readTypedTables = (p: Paths): boolean =>
  readJson(typedTablesPath(p), z.literal(true)) ?? false;

export function keepTypedTables(p: Paths, typed: boolean): void {
  if (typed) writeAtomic(typedTablesPath(p), "true\n");
  else rmSync(typedTablesPath(p), { force: true });
}

/**
 * Kept for a file ao new made while its paper is still ao's choice and not the agent's (ao new's Letter, or what a save
 * made of it): "new" until a receipt said that nothing tells which paper it needs, "said" from then on.
 */
export type NewPaper = "new" | "said";
const NewPaperSchema: Schema<NewPaper> = z.enum(["new", "said"]);
const newPaperPath = (p: Paths): string => join(p.state, "new-paper.json");

export const readNewPaper = (p: Paths): NewPaper | null => readJson(newPaperPath(p), NewPaperSchema);

export function keepNewPaper(p: Paths, paper: NewPaper | null): void {
  if (paper === null) rmSync(newPaperPath(p), { force: true });
  else writeJson(newPaperPath(p), paper);
}

/** Kept for a file ao new made while its language is still ao's English, which its words may change, and not the agent's. */
const newLanguagePath = (p: Paths): string => join(p.state, "new-language.json");
export const readNewLanguage = (p: Paths): boolean =>
  readJson(newLanguagePath(p), z.literal(true)) ?? false;

export function keepNewLanguage(p: Paths, ours: boolean): void {
  if (ours) writeAtomic(newLanguagePath(p), "true\n");
  else rmSync(newLanguagePath(p), { force: true });
}

/** Kept for a file ao new made while its page numbers are still ao's to give, and no footer is the agent's. */
const newFootPath = (p: Paths): string => join(p.state, "new-foot.json");
export const readNewFoot = (p: Paths): boolean => readJson(newFootPath(p), z.literal(true)) ?? false;

export function keepNewFoot(p: Paths, ours: boolean): void {
  if (ours) writeAtomic(newFootPath(p), "true\n");
  else rmSync(newFootPath(p), { force: true });
}

/** A save ao undo can take back: the version on disk before it, and the one it wrote. */
export interface Undo {
  readonly before: VersionId;
  readonly after: VersionId;
}
const UndoSchema = z.array(z.strictObject({ before: VersionIdSchema, after: VersionIdSchema }));
/** The most saves ao undo keeps, so the kept versions stay few. */
const UNDOS = 10;
const undoPath = (p: Paths): string => join(p.state, "undo.json");

/** The saves of this folder ao undo can take back, oldest first. */
export const readUndos = (p: Paths): Undo[] => readJson(undoPath(p), UndoSchema) ?? [];

export function writeUndos(p: Paths, undos: readonly Undo[]): void {
  writeJson(undoPath(p), undos.slice(-UNDOS));
}
