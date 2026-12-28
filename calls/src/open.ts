// The files opened last, held by the hash of their bytes. A caller reads a file, changes it, reads what it got and changes
// that: each of these begins with what the one before made of the same bytes. What is held of a file depends on its bytes
// alone, so no answer depends on whether it is held.
import { whenStopped } from "@agentic-office/contracts/turns";
import { digest } from "@agentic-office/crypto/keyless";
import type { ContentHash } from "@agentic-office/files";

/** So many files at most, and so much in all, by what each weighs. The one opened last is held whatever it weighs. */
const FILES = 6;
const WEIGHT = 48_000_000;

export class OpenFile {
  /** A copy: a caller may write into the bytes it gave. */
  readonly bytes: Uint8Array;
  readonly hash: ContentHash;
  /** What it takes to hold it, in bytes: its own, or what its format says once it is unpacked. */
  weight: number;
  readonly #held = new Map<string, unknown>();

  constructor(bytes: Uint8Array, hash: ContentHash) {
    this.bytes = new Uint8Array(bytes);
    this.hash = hash;
    this.weight = bytes.length;
  }

  has(what: string): boolean {
    return this.#held.has(what);
  }

  /**
   * What `make` makes of the file, once for as long as it is held: `what` names it, a format's own word first
   * ("word layout"). A promise that fails is made again. Nobody changes what it gives.
   */
  held<T>(what: string, make: () => T): T {
    if (this.#held.has(what)) return this.#held.get(what) as T;
    const made = make();
    this.#held.set(what, made);
    if (made instanceof Promise) made.catch(() => this.#held.delete(what));
    return made;
  }
}

/** The one used last at the end. */
const open = new Map<ContentHash, OpenFile>();

/** The SHA-256 of a file's bytes, in hex, by which it is held. */
export const hashOf = (bytes: Uint8Array): ContentHash => digest("sha256", bytes).slice("sha256:".length) as ContentHash;
export const isOpen = (bytes: Uint8Array): boolean => open.has(hashOf(bytes));

/** The file with these bytes, as it is held or opened now. */
export function openFile(bytes: Uint8Array): OpenFile {
  const hash = hashOf(bytes);
  const had = open.get(hash);
  const file = had ?? new OpenFile(bytes, hash);
  if (had === undefined) whenStopped(() => open.get(hash) === file && open.delete(hash));
  open.delete(hash);
  open.set(hash, file);
  let weight = 0;
  for (const [k, f] of [...open].reverse().entries()) {
    weight += f[1].weight;
    if (k > 0 && (k >= FILES || weight > WEIGHT)) open.delete(f[0]);
  }
  return file;
}

/** Lets go of every file that is held open. A call after it answers the same, and takes the time of a first one. */
export function forget(): void {
  open.clear();
}
