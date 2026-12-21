// A workbook's folder on disk: the laid-out files, and as the base in the state folder the version they were laid
// out from and each file's text, so a save knows what the agent changed. A save lays the base version out again for
// each line's key: a layout is the same for the same bytes.
import { readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { VersionIdSchema } from "@agentic-office/contracts";
import type { VersionId } from "@agentic-office/types";
import { z } from "zod";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { changedFiles, textIn, writeFiles } from "../laid.ts";
import { readJson, writeAtomic, type HostRecord, type Paths } from "@agentic-office/host/state";
import { isEditable, layoutOf, modelOf, type WorkbookLayout } from "./layout.ts";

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

/** The file on disk now: its version, kept by the door, and its layout; or why it cannot be laid out. */
export function laidOutNow(
  p: Paths,
  host: HostRecord,
): { readonly version: VersionId; readonly layout: WorkbookLayout } | string {
  const version = new DiskVersionDoor(p, host.file, null).onDisk().version;
  const opened = modelOf(new Uint8Array(readFileSync(p.file)));
  if (typeof opened === "string") return opened;
  return { version, layout: layoutOf(p.name, opened) };
}

/** The layout written, but each file `keep` holds, which gets that text; then the base. */
export function writeLayout(
  p: Paths,
  version: VersionId,
  layout: WorkbookLayout,
  keep: ReadonlyMap<string, string> = new Map(),
): void {
  writeFiles(p.folder, layout.files, keep);
  const files = Object.fromEntries([...layout.files].map(([path, f]) => [path, f.text]));
  writeAtomic(basePath(p), `${JSON.stringify({ schema: 1, version, files })}\n`);
}

/**
 * The version of the file that a save of this folder wrote when it was ended before it laid the folder out again: the
 * file then holds the folder's edits, though it is no longer the file the folder was laid out from.
 */
const ownWritePath = (p: Paths): string => join(p.state, "own-write.json");
const OwnWriteSchema = z.strictObject({ version: z.string() });

export function noteOwnWrite(p: Paths, version: string): void {
  writeAtomic(ownWritePath(p), `${JSON.stringify({ version })}\n`);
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

/** A file as the agent left it, or null when it is gone. */
export const nowText = (p: Paths, path: string): string | null => textIn(p.folder, path);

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
    (path) => nowText(p, path) !== (seen.has(path) ? seen.get(path) : (base.files[path] ?? null)),
  );
