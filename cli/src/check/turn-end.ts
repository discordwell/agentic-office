// What the end of a turn is held for. A turn that is held costs the person a second answer, so a model that seldom mends
// what it is told there is held by sure faults alone: a file that its program does not open, an error where a value
// belongs, a number that its own rows no longer make, a day that is not its date's, and what the work took out of the
// person's own changes (since-turn.ts). What else is found of a document waits, and stands beside the next request where
// the document is still as the turn left it (plugin/hooks/since.sh). It is looked for once the turn is over (after-turn.ts), and nobody
// waits for it. A small model mends most of what it is told there: it is held by every line, and so is a session whose
// record names no model; but by none that says only which name a new note carries.
import { closeSync, existsSync, fstatSync, mkdirSync, openSync, readdirSync, readSync, statSync, utimesSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { z } from "zod";
import { isUnsigned, type Finding } from "@agentic-office/service/ao/check";
import type { StillFault } from "../still-faults.ts";
import { copiesOf, putLink } from "./copy-of.ts";
import { findingLines, findingOf } from "./say.ts";

/** Values that are errors, another line's or of another thing than they are said to be, numbers that no longer follow from what they are made of, a choice or a tick that is not taken as it shows, a citation that leads to another work, words run together, days that are not their dates', and words off a PDF's pages that its file still holds, by the keys of their findings. */
const WRONG =
  /^(?:error|not found|comes to an error|errortext|errorwords|prefix|unread formula|unknown name|semicolons|stale values|stayedcells|lost tab|left out|table total|shorttotal|undertotal|counted twice|put twice|one chart|circle|list ends above|control box|shifted (?:formulas|names|links|notes|hidden|pictures)|stale pivot|wrong day|lost zeros|garbled letters|markup garbled|links apart|under merged|uneven rows|other column|total among|percent times|bound behind|parted frame|answers as text|pictures under|crossed|days turned|thousandths|tails|(?:untrue )?(?:sum|count|drawn|slots|said|made|works moved))(?: |$)|^left behind$/u;

type Found = Pick<Finding, "key"> & { readonly rank: number };
/** Whether nobody can have meant it. A file that ao alone cannot read may open where it is meant to. */
export const isSure = (f: Found): boolean => (f.rank === 0 && f.key !== "not read") || WRONG.test(f.key);

/** What sort of fault a finding is of, by its key: "answers lost" of "answers lost anew Rent", "overflows" of "p3>overflows". */
const sortOf = (key: string): string => /(?<=>)[^>]*$/u.exec(key)?.[0] ?? /^\S+(?: [a-z]\S*)?/u.exec(key)?.[0] ?? key;
/** Whether a finding is news where a document was told of before in the turn, by the keys `said`: one of another sort, a
 *  sure fault or one more loss. What is left of a sort that was told, the turn left. */
export const isNews = (f: Found, said: readonly string[]): boolean => isSure(f) || f.key.startsWith("gone ") || !said.some((k) => sortOf(k) === sortOf(f.key));

/** Lines of a document that wait for the next request; past this many the rest are counted. */
const WAIT = 3;

/** What is said of a document at the next request: what was found of it and does not hold its turn, or these lines. */
type Waiting = { readonly file: string } & ({ readonly found: readonly Finding[] } | { readonly lines: readonly string[] });

/** A turn that would end, by the model that gave its last answer, null where nothing names one; or one that is over. */
export class TurnEnd {
  /** Whether it is held for all that is due. */
  readonly forAll: boolean;
  /** Whether it came to its end: then nothing holds it, and what is found waits. */
  readonly isOver: boolean;
  /** Whether it was held already, and is looked at once more in what it wrote since. */
  readonly isSecond: boolean;
  /** Where the session's record lies; null where nothing says it. */
  readonly record: string | null;
  readonly #waiting: Waiting[] = [];
  #isHeld = false;

  constructor(model: string | null = null, isOver = false, record: string | null = null, isSecond = false) {
    this.record = record;
    this.isSecond = isSecond;
    this.forAll = !isOver && (model === null || /haiku/iu.test(model));
    this.isOver = isOver;
  }

  /** Whether it is held for what is found in `file`, which waits where it is not. `missed`: whether a part of the check came to no end. */
  isHeldFor(file: string, found: readonly (Finding | StillFault)[], missed = false): boolean {
    if (this.forAll ? found.some((f) => !isUnsigned(f)) || missed : !this.isOver && found.some(isSure)) {
      this.#isHeld = true;
      return true;
    }
    if (found.length > 0) this.#waiting.push({ file, found: found.map((f) => ("named" in f ? findingOf(f) : f)) });
    return false;
  }

  /** Whether it goes on: then it may write its documents again. */
  get isHeld(): boolean {
    return this.#isHeld;
  }
  hold(): void {
    this.#isHeld = true;
  }

  /** Has these lines of `file` wait for the next request. */
  wait(file: string, lines: readonly string[]): void {
    this.#waiting.push({ file, lines });
  }

  /** Leaves what waits beside the copies of session `id`, for its next request: a file a document, its path first. */
  leave(id: string, nameOf: (file: string) => string, env: NodeJS.ProcessEnv): void {
    const dir = copiesOf(id, env);
    if (dir === null || this.#waiting.length === 0) return;
    // A look after the turn goes by copies of its own, in the session's folder.
    const to = join(this.isOver ? dirname(dir) : dir, "later");
    mkdirSync(to, { recursive: true });
    const had = readdirSync(to).length;
    // Found after the turn, it is of the document as the turn left it, and no news of one that was written since.
    const ended = this.isOver ? statSync(join(dir, "ended"), { throwIfNoEntry: false })?.mtime : undefined;
    const linesOf = (file: string, found: readonly Finding[]): string[] => {
      const was = join(dir, "was", file);
      const gone = found.some((f) => f.key.startsWith("gone ")) && existsSync(was);
      if (gone) putLink(was, join(to, "was", file));
      return [
        `ao check on "${nameOf(file)}", as your last turn left it:`,
        ...findingLines(found, WAIT),
        ...(gone ? [`The file as it was before that turn is ${join(dirname(to), "hand/was", file)}.`] : []),
        "Mend what is wrong as you work on this request, and tell the person what you mended or what stands open, not that a check found it. Leave what was meant.",
      ];
    };
    // What somebody else changed before what a check found.
    for (const [k, one] of this.#waiting.toSorted((a, b) => Number("found" in a) - Number("found" in b)).entries()) {
      const at = join(to, String(had + k));
      writeFileSync(at, `${[one.file, ...("found" in one ? linesOf(one.file, one.found) : one.lines)].join("\n")}\n`);
      if (ended !== undefined) utimesSync(at, ended, ended);
    }
  }
}

/** As much of a session's record as its last answers are looked for in, from its end. */
const TAIL = 8 * 1024 * 1024;
const AnswerSchema = z.object({ type: z.literal("assistant"), isSidechain: z.literal(false).optional(), message: z.object({ model: z.string().regex(/^[^<]/u) }) });

/** The end of a session's record, no more than `most` bytes of it. */
export function tailOf(path: string, most: number = TAIL): string {
  const fd = openSync(path, "r");
  try {
    const { size } = fstatSync(fd);
    const tail = Buffer.alloc(Math.min(size, most));
    return tail.toString("utf8", 0, readSync(fd, tail, 0, tail.length, size - tail.length));
  } finally {
    closeSync(fd);
  }
}

/** The model that gave the last answer of the session whose record lies at `path`; null where nothing names one. */
export function modelIn(path: string): string | null {
  try {
    for (const line of tailOf(path).split("\n").reverse()) {
      if (!line.includes('"assistant"')) continue;
      const read = AnswerSchema.safeParse(asJson(line));
      if (read.success) return read.data.message.model;
    }
  } catch {
    // No record to read.
  }
  return null;
}

const TextSchema = z.object({ type: z.literal("assistant"), message: z.object({ content: z.array(z.object({ type: z.string(), text: z.string().optional() })) }) });
/** What the session whose record lies at `path` has told the person, one text after another; "" where nothing can be read. */
export function toldIn(path: string): string {
  try {
    return tailOf(path).split("\n").flatMap((line) => {
      const read = line.includes('"assistant"') ? TextSchema.safeParse(asJson(line)) : null;
      return read?.success === true ? read.data.message.content.flatMap((c) => (c.type === "text" ? [c.text ?? ""] : [])) : [];
    }).join("\n");
  } catch {
    return "";
  }
}

export function asJson(line: string): unknown {
  try {
    return JSON.parse(line);
  } catch {
    return null;
  }
}
