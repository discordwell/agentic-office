// A version door over one real file: the file on disk is the head, and each version a session may read again is kept in
// the state folder, named by its content and the file's own extension. A write goes to a temporary file beside the
// document and is renamed over it. The door can hold the head at the version a folder was laid out from, so a command
// first rebuilds that folder's base and then lets the session see what changed in the file since. A store that moved
// past that base refuses it, and nothing is written.
import { createHash } from "node:crypto";
import { existsSync, mkdirSync, readdirSync, readFileSync, rmSync } from "node:fs";
import { join } from "node:path";
import { VersionIdSchema } from "@agentic-office/contracts";
import { aoVersionOf, type AoStoreLink } from "@agentic-office/runtime/ao";
import type {
  ContentHash,
  FileId,
  FileVersionDoor,
  VersionId,
  WriteProvenance,
} from "@agentic-office/files";
import type { ToolActor } from "@agentic-office/ids";
import { unreadPart, type UnreadPart } from "@agentic-office/service/core";
import { ToolActorSchema } from "@agentic-office/tools";
import { z } from "zod";
import { aoHost } from "./host.ts";
import { sealed, unsealed } from "./sealed.ts";
import { readJson, StateDamaged, writeAtomic, writeJson, type Paths } from "./state.ts";

type Via = "seed" | "tool" | "person";
interface Known {
  readonly version: VersionId;
  readonly via: Via;
  readonly actor: ToolActor | null;
  /** The Claude Code session whose save wrote it; absent for a command of none, and for a version no save wrote. */
  readonly by?: string;
}
const KnownSchema = z.array(
  z.strictObject({
    version: VersionIdSchema,
    via: z.enum(["seed", "tool", "person"]),
    actor: z.nullable(ToolActorSchema),
    by: z.exactOptional(z.string()),
  }),
);

/** The Claude Code session this process's command runs in, null for one run by hand. */
let working: string | null = null;
export function worksFor(session: string | null): void {
  working = session;
}

/** A kept version's file ends so, not in the format's own extension: nothing that looks for documents takes an old version for one. */
const KEPT = ".kept";

const hashOf = (bytes: Uint8Array): ContentHash =>
  createHash("sha256").update(bytes).digest("hex") as ContentHash;
const versionOf = (hash: ContentHash): VersionId => aoVersionOf(hash);

/** The version of the file at `path`, read and kept by no door: for a process that must not write the state. */
export const versionAt = (path: string): VersionId =>
  versionOf(hashOf(new Uint8Array(readFileSync(path))));

/** Where the state at `p` keeps the bytes of a version. */
const keptFile = (p: Paths, v: VersionId): string => join(p.versions, `${v}${KEPT}`);

const knownAt = (p: Paths): Known[] => readJson(join(p.versions, "versions.json"), KnownSchema) ?? [];

/** Every version of the document its state keeps. */
export const keptVersions = (p: Paths): VersionId[] => knownAt(p).map((k) => k.version);

/** Whether a save of `session` wrote the version, or one that nothing says was another's. */
const isOwn = (k: Known, session: string | null): boolean => k.via === "tool" && (k.by === undefined || session === null || k.by === session);
/** The last version that no save of `session` wrote: a person's, another session's, else the seed. */
const lastGiven = (known: readonly Known[], session: string | null): Known | undefined => known.findLast((k) => !isOwn(k, session));

/** What a session's saves are held against: the last version none of them wrote. */
export interface Given {
  readonly bytes: Uint8Array;
  /** Whether somebody else saved it so since the folder was first laid out. */
  readonly later: boolean;
}

/** Null where no save of `session` wrote the file as it stands: what differs in it may be anybody's. */
export function givenTo(p: Paths, session: string | null): Given | null {
  const known = knownAt(p);
  const [version, given] = [versionAt(p.file), lastGiven(known, session)];
  if (given === undefined || !known.some((k) => k.version === version && isOwn(k, session))) return null;
  const bytes = keptBytes(p, given.version);
  return bytes === null ? null : { bytes, later: given.via !== "seed" };
}

/** Kept versions copied from one state to another, where each counts as one a save wrote: no person's change. */
export function versionsCopied(from: Paths, to: Paths, versions: readonly VersionId[]): void {
  const known = knownAt(to);
  for (const version of new Set(versions)) {
    if (known.some((k) => k.version === version)) continue;
    writeAtomic(keptFile(to, version), new Uint8Array(readFileSync(keptFile(from, version))));
    known.push({ version, via: "tool", actor: null });
  }
  writeJson(join(to.versions, "versions.json"), known);
}

/** A kept version's bytes, which its name proves; as they are where an older ao kept them so. Null when not kept. */
export function keptBytes(p: Paths, v: VersionId): Uint8Array | null {
  const path = keptFile(p, v);
  if (!existsSync(path)) return null;
  const stored = new Uint8Array(readFileSync(path));
  const bytes = [stored, unsealed(stored)].find((b) => versionOf(hashOf(b)) === v);
  if (bytes !== undefined) return bytes;
  if (versionAt(p.file) === v) return new Uint8Array(readFileSync(p.file));
  throw new StateDamaged(path, "a version of the file kept there is not the one it was");
}

/** A save the store refused because a version landed on it after the folder's base: nothing was written. */
export class ChangedInStore extends Error {
  constructor(name: string) {
    super(
      `Not saved: ${name} changed since the folder was laid out, and nothing was written. Run ao open on it to bring those changes into the folder; your edits stay.`,
    );
  }
}

/** A save the store did not take for a reason of its own, in the words the store gave: nothing was written. */
export class NotTakenByStore extends Error {}

/** A save whose file Word, Excel or PowerPoint would not open whole: nothing was written. */
export class PartNotRead extends Error {
  constructor(name: string, { part, detail }: UnreadPart) {
    super(
      `Not saved: ${name} is as it was, and your edits stay in the folder. The save would leave ${part} so that no program opens it whole (${detail.replace(`${part}: `, "")}), which is a fault of ao and not of your lines: save them in smaller parts to find the one that does it, leave that line out, and tell the user what the file does not hold.`,
    );
  }
}

/** By working copy, the store's version of each of its versions this process saw: the head it pulled, its commits. */
const stored = new Map<string, Map<VersionId, VersionId>>();
const storedOf = (path: string): Map<VersionId, VersionId> => {
  let known = stored.get(path);
  if (known === undefined) stored.set(path, (known = new Map()));
  return known;
};

/**
 * The files a command names, each on disk as its store has it now, before a verb looks for it: the host learns the
 * absolute paths, and each working copy is brought to its store's head.
 */
export async function brought(paths: readonly string[]): Promise<void> {
  await aoHost().ready(paths);
  for (const path of paths) await pulled(path);
}

/** Brings the working copy at `path` to its store's head; nothing for a file that is its own head. */
async function pulled(path: string): Promise<void> {
  const link = aoHost().store(path);
  if (link === null) return;
  const head = await link.head();
  const version = versionOf(hashOf(head.bytes));
  storedOf(path).set(version, head.version);
  if (!existsSync(path) || versionAt(path) !== version) writeAtomic(path, head.bytes);
}

/** A new version on the store, on the store's own version of `base`. */
async function committed(
  link: AoStoreLink,
  p: Paths,
  base: VersionId,
  bytes: Uint8Array,
): Promise<void> {
  const on = stored.get(p.file)?.get(base);
  if (on === undefined) throw new Error(`${p.name}: no version of the store is known for ${base}`);
  const r = await link.commit(on, bytes);
  if ("staleBase" in r) throw new ChangedInStore(p.name);
  if ("refused" in r) throw new NotTakenByStore(r.refused);
  storedOf(p.file).set(versionOf(hashOf(bytes)), r.committed);
}

export class DiskVersionDoor implements FileVersionDoor {
  readonly #p: Paths;
  readonly #file: FileId;
  readonly #known: Known[];
  readonly #link: AoStoreLink | null;
  #held: VersionId | null;

  /** `held`: the version head() answers until release(); null answers the file on disk. */
  constructor(p: Paths, file: FileId, held: VersionId | null) {
    this.#p = p;
    this.#file = file;
    this.#known = knownAt(p);
    this.#link = aoHost().store(p.file);
    this.#held = held;
  }

  /** The file put back to `bytes`, an earlier version's: through the store first when it has one (ao undo). */
  async putBack(bytes: Uint8Array): Promise<void> {
    if (this.#link !== null) await committed(this.#link, this.#p, this.onDisk().version, bytes);
    writeAtomic(this.#p.file, bytes);
  }

  /** From now on the head is the file on disk: a version no session wrote is a person's. */
  release(): void {
    this.#held = null;
  }

  /** The file on disk as a version, kept from now on. */
  onDisk(): Known {
    const bytes = new Uint8Array(readFileSync(this.#p.file));
    const version = versionOf(hashOf(bytes));
    const known = this.#known.find((k) => k.version === version);
    if (known !== undefined) return known;
    const via: Via = this.#known.length === 0 ? "seed" : "person";
    return this.#keep({ version, via, actor: null }, bytes);
  }

  /** The version the session first laid out, the file as it was before any save; null once it is not kept. */
  seed(): { readonly version: VersionId; readonly bytes: Uint8Array } | null {
    const seed = this.#known.find((k) => k.via === "seed");
    const bytes = seed === undefined ? null : keptBytes(this.#p, seed.version);
    return seed === undefined || bytes === null ? null : { version: seed.version, bytes };
  }

  /** The versions a look and a check hold the file against, kept as long as the folder: the seed, and for each session the last one it did not write. */
  grounds(): VersionId[] {
    const sessions = new Set([null, ...this.#known.flatMap((k) => k.by ?? [])]);
    const given = [...sessions].map((s) => lastGiven(this.#known, s));
    return [this.#known.find((k) => k.via === "seed"), ...given].flatMap((k) => (k === undefined ? [] : [k.version]));
  }

  /** Removes every kept version but these. */
  keepOnly(versions: ReadonlySet<VersionId>): void {
    const kept = this.#known.filter((k) => versions.has(k.version));
    this.#known.splice(0, this.#known.length, ...kept);
    this.#save();
    for (const name of readdirSync(this.#p.versions))
      if (name.endsWith(KEPT) && !versions.has(name.slice(0, -KEPT.length) as VersionId))
        rmSync(join(this.#p.versions, name), { force: true });
  }

  list(): Promise<
    readonly { readonly file: FileId; readonly name: string; readonly head: VersionId }[]
  > {
    return Promise.resolve([{ file: this.#file, name: this.#p.name, head: this.#head().version }]);
  }

  head(file: FileId): Promise<{
    readonly version: VersionId;
    readonly via: Via;
    readonly actor: ToolActor | null;
  }> {
    this.#mine(file);
    return Promise.resolve(this.#head());
  }

  read(
    file: FileId,
    version?: VersionId,
  ): Promise<{
    readonly version: VersionId;
    readonly bytes: Uint8Array;
    readonly hash: ContentHash;
  }> {
    this.#mine(file);
    const v = version ?? this.#head().version;
    const bytes = keptBytes(this.#p, v);
    if (bytes === null) throw new Error(`${this.#p.name} has no kept version ${v}`);
    return Promise.resolve({ version: v, bytes, hash: hashOf(bytes) });
  }

  /**
   * Stale against the file on disk, never against the held head: a person's newer file is never written over. A store
   * file's write is the store's first (committed): ChangedInStore when the store moved past the base.
   */
  async commitWrite(input: {
    readonly file: FileId;
    readonly baseVersion: VersionId;
    readonly bytes: Uint8Array;
    readonly via: "tool" | "person";
    readonly actor: ToolActor;
    readonly provenance: WriteProvenance | null;
  }): Promise<{ readonly committed: VersionId } | { readonly staleBase: VersionId }> {
    this.#mine(input.file);
    const disk = this.onDisk();
    if (disk.version !== input.baseVersion) return { staleBase: disk.version };
    const version = versionOf(hashOf(input.bytes));
    // A version the file had before, which an undo writes again, is taken back as it was.
    const again = this.#known.some((k) => k.version === version);
    const unread = again ? null : unreadPart(new Uint8Array(readFileSync(this.#p.file)), input.bytes);
    if (unread !== null) throw new PartNotRead(this.#p.name, unread);
    if (this.#link !== null) await committed(this.#link, this.#p, input.baseVersion, input.bytes);
    this.#keep({ version, via: input.via, actor: input.actor, ...(working === null ? {} : { by: working }) }, input.bytes);
    writeAtomic(this.#p.file, input.bytes);
    return { committed: version };
  }

  #head(): Known {
    if (this.#held === null) return this.onDisk();
    const held = this.#held;
    const known = this.#known.find((k) => k.version === held);
    if (known === undefined) throw new Error(`${this.#p.name}: the state keeps no version ${held}`);
    return known;
  }

  #keep(k: Known, bytes: Uint8Array): Known {
    mkdirSync(this.#p.versions, { recursive: true });
    writeAtomic(this.#bytesPath(k.version), sealed(bytes));
    const at = this.#known.findIndex((x) => x.version === k.version);
    if (at < 0) this.#known.push(k);
    else this.#known[at] = k;
    this.#save();
    return k;
  }

  #save(): void {
    writeJson(join(this.#p.versions, "versions.json"), this.#known);
  }

  #bytesPath(v: VersionId): string {
    return keptFile(this.#p, v);
  }

  #mine(file: FileId): void {
    if (file !== this.#file) throw new Error(`this door holds ${this.#file}, not ${file}`);
  }
}
