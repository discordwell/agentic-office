// The files opened last, held by the hash of their bytes. A caller reads a file, changes it, reads what it got and changes
// that: each of these begins with what the one before made of the same bytes. What is held of a file depends on its bytes
// alone, so no answer depends on whether it is held.
import { digest } from "@agentic-office/crypto/keyless";
import type { ContentHash } from "@agentic-office/files";
import { keptBytes } from "@agentic-office/service/core";

/**
 * So many files at most, and so much memory in all, by what each weighs: three Word files of 12,600 paragraphs, as a join
 * has open. The one opened last is held whatever it weighs.
 */
const FILES = 6;
const WEIGHT = 300_000_000;

export class OpenFile {
  /** Its own: a caller may write into the bytes it gave. */
  readonly bytes: Uint8Array;
  readonly hash: ContentHash;
  /** The same object for files read beside one another, which share most of what they hold: one takes little beside the other. */
  family: object = {};
  /** About the bytes of memory it takes to hold it: its own, and what its format adds for what is made of it. */
  get weight(): number {
    return this.#weight;
  }
  set weight(bytes: number) {
    this.#weight = bytes;
    shut();
  }
  #weight: number;
  readonly #held = new Map<string, unknown>();

  constructor(bytes: Uint8Array, hash: ContentHash) {
    this.bytes = keptBytes(bytes);
    this.hash = hash;
    this.#weight = bytes.length;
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

/** The file with these bytes, as it is held or opened now; `beside`: one that it is most likely made from, or that from it. */
export function openFile(bytes: Uint8Array, beside?: OpenFile): OpenFile {
  const hash = hashOf(bytes);
  const had = open.get(hash);
  const file = had ?? new OpenFile(bytes, hash);
  if (had === undefined && beside !== undefined) file.family = beside.family;
  open.delete(hash);
  open.set(hash, file);
  shut();
  return file;
}

/** So many files that share their insides with the one opened last are held with it, whatever they weigh: a join has three, and makes one. */
const KIN = 3;

/** Lets go of the files used longest ago that are more than the limits hold. */
function shut(): void {
  const files = [...open].reverse();
  const family = files[0]?.[1].family;
  let [weight, kin] = [0, 0];
  for (const [k, [hash, file]] of files.entries()) {
    if (k > 0 && k < FILES && kin < KIN && file.family === family) kin++;
    else {
      weight += file.weight;
      if (k > 0 && (k >= FILES || weight > WEIGHT)) open.delete(hash);
    }
  }
}

/** Lets go of every file that is held open. A call after it answers the same, and takes the time of a first one. */
export function forget(): void {
  open.clear();
}

interface Files {
  readonly file?: Uint8Array;
  readonly cut?: { readonly file: Uint8Array };
}

/**
 * An answer with files of its caller's own, who may write into them: what is held open keeps others. A file that the
 * caller gave, one of `given`, it gets back as it is.
 */
export function handedOver<T extends object>(answer: T, given: readonly unknown[]): T {
  const { file, cut }: Files = answer;
  const own = (bytes: Uint8Array): Uint8Array => (given.includes(bytes) ? bytes : new Uint8Array(bytes));
  return { ...answer, ...(file === undefined ? {} : { file: own(file) }), ...(cut === undefined ? {} : { cut: { ...cut, file: own(cut.file) } }) };
}
