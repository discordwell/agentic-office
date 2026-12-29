// A workbook's folder on disk: the laid-out files, and as the base in the state folder the version they were laid
// out from and each file's text, so a save knows what the agent changed. A save lays the base version out again for
// each line's key: a layout is the same for the same bytes. Only here do a file's words meet the disk, where a no-break
// space is ⍽ and a line break may be ↵ (ao/xlsx/spaces.ts): the base holds each text as it stands there.
import { readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { VersionIdSchema } from "@agentic-office/contracts";
import type { VersionId } from "@agentic-office/types";
import { z } from "zod";
import { withoutSigns, withSigns } from "@agentic-office/service/ao/xlsx";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { changedFiles, putText, textIn, writeFiles } from "../laid.ts";
import { readJson, writeJson, type HostRecord, type Paths } from "@agentic-office/host/state";
import { isEditable, layoutOf, modelOf, type WorkbookLayout } from "@agentic-office/service/folder/xlsx";

export interface XlsxBase {
  readonly version: VersionId;
  readonly files: Readonly<Record<string, string>>;
}

const BaseSchema = z.strictObject({
  schema: z.literal(1),
  version: VersionIdSchema,
  files: z.record(z.string(), z.string()),
});

const basePath = (p: Paths): string => join(p.state, "xlsx-base.json");

export const readBase = (p: Paths): XlsxBase | null => readJson(basePath(p), BaseSchema);

/** A version of the file and its layout. */
export interface LaidOut {
  readonly version: VersionId;
  readonly layout: WorkbookLayout;
}

/** The file on disk now, its version kept by the door; or why it cannot be laid out. */
export function laidOutNow(p: Paths, host: HostRecord): LaidOut | string {
  const version = new DiskVersionDoor(p, host.file, null).onDisk().version;
  const opened = modelOf(new Uint8Array(readFileSync(p.file)));
  if (typeof opened === "string") return opened;
  return { version, layout: layoutOf(p.name, opened, host.guide) };
}

/** The layout written, but each file `keep` holds, which gets that text; then the base. */
export function writeLayout(
  p: Paths,
  version: VersionId,
  layout: WorkbookLayout,
  keep: ReadonlyMap<string, string> = new Map(),
): void {
  const shown = new Map([...layout.files].map(([path, f]) => [path, { ...f, text: withSigns(f.text) }] as const));
  writeFiles(p.folder, shown, new Map([...keep].map(([path, text]) => [path, withSigns(text)] as const)));
  const files = Object.fromEntries([...shown].map(([path, f]) => [path, f.text]));
  writeJson(basePath(p), { schema: 1, version, files });
}

/**
 * The version of the file that a save of this folder wrote when it was ended before it laid the folder out again: the
 * file then holds the folder's edits, though it is no longer the file the folder was laid out from.
 */
const ownWritePath = (p: Paths): string => join(p.state, "own-write.json");
const OwnWriteSchema = z.strictObject({ version: z.string() });

export function noteOwnWrite(p: Paths, version: string): void {
  writeJson(ownWritePath(p), { version });
}

/** Whether the file at `version` is the one an ended save of this folder wrote; read once. */
export function isOwnWrite(p: Paths, version: string): boolean {
  let noted: string | null = null;
  try {
    noted = readJson(ownWritePath(p), OwnWriteSchema)?.version ?? null;
  } catch {
    // A note that does not parse says nothing.
  }
  rmSync(ownWritePath(p), { force: true });
  return noted === version;
}

/** The files the agent changed or added since the layout. */
export const unsavedOf = (p: Paths, base: XlsxBase): string[] =>
  changedFiles(p.folder, base.files, isEditable);

const read = (path: string, text: string | null): string | null => (text === null ? null : withoutSigns(text, path));

/** A file as the agent left it, each sign as the character it stands for, or null when it is gone. */
export const nowText = (p: Paths, path: string): string | null => read(path, textIn(p.folder, path));

/** Puts a text nowText read, with lines of it made anew, in the folder: each character stands there as its sign again. */
export const putRead = (p: Paths, path: string, text: string): void => putText(p.folder, path, withSigns(text));

/** A file as the folder was laid out, read alike; null for one it did not hold. */
export const laidText = (base: XlsxBase, path: string): string | null => read(path, base.files[path] ?? null);

/**
 * The files whose text is not what the save read at its start (`seen`, else the layout's): edits made while a save
 * that went on past its call ran, which laying the folder out again would drop.
 */
export const editedSince = (
  p: Paths,
  base: XlsxBase,
  seen: ReadonlyMap<string, string | null>,
): string[] =>
  unsavedOf(p, base).filter(
    (path) => nowText(p, path) !== (seen.has(path) ? seen.get(path) : laidText(base, path)),
  );
