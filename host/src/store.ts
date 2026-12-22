// The folder store on disk for ao: the document's folder beside the file, each file written under a temporary
// name in its own directory and renamed, a read-only one with mode 0444. It passes the hidden state folder by.
// While quiet it writes nothing and keeps what the session wrote: a command rebuilds the base of the folder an
// earlier command laid out that way, and so learns which files the agent may change. It is FolderStore
// (@agentic-office/contracts/folder) on node:fs. A read gives the body without the marks of its pages' ends (page-marks.ts).
import {
  existsSync,
  mkdirSync,
  readdirSync,
  renameSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { dirname, join, relative, sep } from "node:path";
import type { FolderFile, FolderStore } from "@agentic-office/contracts/folder";
import { folderFile, inFolderOrder } from "@agentic-office/service/folder";
import type { FileId } from "@agentic-office/types";
import { folderText } from "./page-marks.ts";
import { STATE_DIR } from "./state.ts";

/** A temporary file's name begins with this, so a read passes it by. */
const TEMP = ".ao-";
let temps = 0;

/**
 * Every file under `dir` by its path inside it, with "/" between parts, a long document's parts in the document's order;
 * none when `dir` is not there.
 */
export function filesUnder(dir: string): string[] {
  if (!existsSync(dir)) return [];
  return readdirSync(dir, { recursive: true, withFileTypes: true })
    .filter((e) => e.isFile() && !e.name.startsWith(TEMP))
    .map((e) => relative(dir, join(e.parentPath, e.name)).split(sep).join("/"))
    .filter((path) => path.split("/")[0] !== STATE_DIR)
    .sort(inFolderOrder);
}

/** The files of a Word file's body under `dir`, in the document's order: body.md, or a long one's parts in body/. */
export const bodyUnder = (dir: string): string[] =>
  filesUnder(dir).filter((path) => path === "body.md" || (path.startsWith("body/") && path.endsWith(".md")));

export class DiskFolderStore implements FolderStore {
  readonly #file: FileId;
  readonly #dir: string;
  /** What the store last wrote at each path: why the agent may not change it, null when it may. */
  readonly #why: Map<string, string | null> = new Map();
  readonly #writable: Set<string> = new Set();
  /** Quiet: what a write would have put at each path. */
  #kept: Map<string, string> | null = null;
  /** The files of the last write, in the order the folder gave them, quiet or not. */
  #last: ReadonlyMap<string, string> = new Map();
  /** Texts a read gives in place of the files on disk, by path: a save's body without its citation markers. */
  #over: ReadonlyMap<string, string> | null = null;

  constructor(file: FileId, dir: string) {
    this.#file = file;
    this.#dir = dir;
  }

  /** From now until loud(), a write changes nothing on disk. */
  quiet(): void {
    this.#kept = new Map();
  }

  /** Ends quiet; what the quiet writes held, by path. */
  loud(): ReadonlyMap<string, string> {
    const kept = this.#kept ?? new Map<string, string>();
    this.#kept = null;
    return kept;
  }

  /** The files the folder last wrote, by path, in its order. */
  last(): ReadonlyMap<string, string> {
    return this.#last;
  }

  /** From now until over(null), a read gives these texts for their paths; the files on disk stay as the agent wrote. */
  over(texts: ReadonlyMap<string, string> | null): void {
    this.#over = texts;
  }

  /** Whether the agent may change the file the store last wrote at `path`. */
  mayChange(path: string): boolean {
    return this.#why.get(path) === null || this.#writable.has(path);
  }

  /** Writes each file again with the text given, as the store last wrote it. */
  rewrite(texts: ReadonlyMap<string, string>): void {
    for (const [path, text] of texts) {
      const f = folderFile(path, text, this.#why.get(path) ?? null);
      this.#put(this.#writable.has(path) ? { ...f, writable: true } : f);
    }
  }

  read(doc: FileId): Promise<readonly FolderFile[]> {
    this.#mine(doc);
    const out: FolderFile[] = [];
    for (const path of filesUnder(this.#dir)) {
      const text = this.#over?.get(path) ?? folderText(join(this.#dir, path));
      const why = this.#why.has(path)
        ? (this.#why.get(path) ?? null)
        : "it is not part of the document";
      const f = folderFile(path, text, why);
      out.push(this.#writable.has(path) ? { ...f, writable: true } : f);
    }
    return Promise.resolve(out);
  }

  write(doc: FileId, files: readonly FolderFile[]): Promise<void> {
    this.#mine(doc);
    this.#last = new Map(files.map((f) => [f.path, f.text] as const));
    for (const f of files) {
      this.#why.set(f.path, f.editable ? null : (f.why ?? "it is read only"));
      if (f.writable === true) this.#writable.add(f.path);
      else this.#writable.delete(f.path);
      if (this.#kept !== null) this.#kept.set(f.path, f.text);
      else this.#put(f);
    }
    return Promise.resolve();
  }

  #put(f: FolderFile): void {
    const to = join(this.#dir, f.path);
    mkdirSync(dirname(to), { recursive: true });
    const temp = join(dirname(to), `${TEMP}${process.pid}-${++temps}`);
    writeFileSync(temp, f.text, { mode: !f.editable && f.writable !== true ? 0o444 : 0o644 });
    try {
      renameSync(temp, to);
    } catch (error) {
      rmSync(temp, { force: true });
      throw error;
    }
  }

  #mine(doc: FileId): void {
    if (doc !== this.#file) throw new Error(`no folder for ${doc}`);
  }
}
