// The calls: a file's format found from its bytes, and that format's own ones.
import { DEFAULT_LIMITS, kindOfBytes } from "@agentic-office/service/core";
import { changeBook } from "./book/change.ts";
import { readBook } from "./book/read.ts";
import { compareBooks } from "./book-pairs/compare.ts";
import { joinWorkbooks } from "./book-pairs/join.ts";
import { called } from "./called.ts";
import { changeWord } from "./change.ts";
import { compareWord } from "./compare/compare.ts";
import { isOfCut, joinCut } from "./cut/join.ts";
import { changeDeck } from "./deck/change.ts";
import { readDeck } from "./deck/read.ts";
import { compareDeck } from "./deck-pairs/compare.ts";
import { joinDeck } from "./deck-pairs/join.ts";
import { joinWord } from "./join/join.ts";
import { originOf } from "./origin.ts";
import { comparePdf } from "./pdf/between.ts";
import { changePdf } from "./pdf/change.ts";
import { joinPdf } from "./pdf/join.ts";
import { originPdf } from "./pdf/origin.ts";
import { readPdf } from "./pdf/read.ts";
import { readWord } from "./read.ts";
import type { CallOptions, Changed, ChangeOptions, Compared, CompareOptions, CutVersions, Edit, Format, Joined, JoinOptions, Origin, Reading, ReadOptions, Refused, Versions, WordJoined } from "./types.ts";

interface Calls {
  read(file: Uint8Array, options: ReadOptions): Promise<Reading | Refused>;
  change(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<Changed | Refused>;
  compare(old: Uint8Array, now: Uint8Array, options: CompareOptions): Promise<Compared | Refused>;
  join(files: Versions, options: JoinOptions): Promise<Joined | Refused>;
}

const SERVED: Readonly<Record<Format, Calls>> = {
  word: { read: readWord, change: changeWord, compare: compareWord, join: joinWord },
  workbook: { read: readBook, change: changeBook, compare: compareBooks, join: joinWorkbooks },
  deck: { read: readDeck, change: changeDeck, compare: compareDeck, join: joinDeck },
  pdf: { read: readPdf, change: changePdf, compare: comparePdf, join: joinPdf },
};

const FORMATS = { wordprocessing: "word", spreadsheet: "workbook", presentation: "deck" } as const;
/** A PDF's header stands in its first kilobyte, and not always first in it. */
const isPdf = (file: Uint8Array): boolean => new TextDecoder("latin1").decode(file.subarray(0, 1024)).includes("%PDF-");

export function formatOf(file: Uint8Array): Format | null {
  const kind = kindOfBytes(file, DEFAULT_LIMITS);
  if (kind !== null) return FORMATS[kind];
  return isPdf(file) ? "pdf" : null;
}

const refused = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });
/** Word's own refusal says why such a file does not read, an encrypted one's too, but for one of another format. */
const ofNone = <T extends { readonly ok: true }>(r: T | Refused): T | Refused =>
  r.ok || r.refused[0]?.code !== "format_not_served" ? r : refused("format_not_served", "This is no Word file (.docx), no workbook (.xlsx), no deck (.pptx) and no PDF, the formats read and changed here.");
/** For a file of no format served. */
const NONE: Pick<Calls, "read" | "change"> = { read: async (file, options) => ofNone(await readWord(file, options)), change: async (file, edits, options) => ofNone(await changeWord(file, edits, options)) };

const callsOf = (file: Uint8Array): Pick<Calls, "read" | "change"> => {
  const format = formatOf(file);
  return format === null ? NONE : SERVED[format];
};

/** The bytes of a file as a program that is in no typed language may give them; null for what is none. */
const bytesOf = (file: unknown): Uint8Array | null =>
  file instanceof Uint8Array ? file : file instanceof ArrayBuffer ? new Uint8Array(file) : null;
const NO_BYTES: Refused = {
  ok: false,
  refused: [{ edit: null, code: "file_unread", said: "The file is given as its bytes, in a Uint8Array." }],
};

/** A file's lines, in the order its folder has them, and its facts. */
export async function read(file: Uint8Array, options: ReadOptions = {}): Promise<Reading | Refused> {
  const bytes = bytesOf(file);
  if (bytes === null) return NO_BYTES;
  const { part, find, struck } = (options ?? {}) as Readonly<Record<string, unknown>>;
  if ([part, find].some((x) => x !== undefined && typeof x !== "string"))
    return { ok: false, refused: [{ edit: null, code: "options_unread", said: "`part` and `find` are words." }] };
  if (struck !== undefined && typeof struck !== "boolean") return { ok: false, refused: [{ edit: null, code: "options_unread", said: "`struck` is true or false." }] };
  return called(options, [bytes], async (own) => {
    const r = await callsOf(own).read(own, options ?? {});
    return r.ok && options?.only === "facts" ? { ...r, lines: [] } : r;
  });
}

export async function change(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<Changed | Refused> {
  const bytes = bytesOf(file);
  return bytes === null ? NO_BYTES : called(options, [bytes, edits], async (own, asked) => callsOf(own).change(own, asked, options));
}

const NAMES: Readonly<Record<Format, string>> = { word: "Word documents", workbook: "workbooks", deck: "decks", pdf: "PDFs" };

/** The calls of the one format that all files have, or why there is none. */
function together(files: readonly Uint8Array[], what: string): Calls | Refused {
  const formats = [...new Set(files.map(formatOf).filter((f) => f !== null))];
  if (formats.length > 1) return refused("formats_differ", `The files are ${formats.map((f) => NAMES[f]).join(" and ")}: \`${what}\` takes files of one format.`);
  return SERVED[formats[0] ?? "word"];
}

/** What `now` has otherwise than `old`. */
export async function compare(old: Uint8Array, now: Uint8Array, options: CompareOptions = {}): Promise<Compared | Refused> {
  return called(options, [old, now], async (a, b) => {
    const calls = together([a, b], "compare");
    return "ok" in calls ? calls : calls.compare(a, b, options ?? {});
  });
}

/** What `theirs` did to `base`, put onto `now`. */
export async function join(files: CutVersions, options: JoinOptions): Promise<WordJoined | Refused>;
export async function join(files: Versions, options: JoinOptions): Promise<Joined | Refused>;
export async function join(files: Versions | CutVersions, options: JoinOptions): Promise<Joined | Refused> {
  return called(options, [files], async (own) => {
    if (isOfCut(own)) return joinCut(own, options);
    const calls = together([own.base, own.theirs, own.now], "join");
    return "ok" in calls ? calls : calls.join(own, options);
  });
}

/** Which of some earlier versions, from the first on, a file was made from that came back from another program. */
export async function origin(theirs: Uint8Array, earlier: readonly Uint8Array[], options: CallOptions = {}): Promise<Origin | Refused> {
  const [its, versions] = [bytesOf(theirs), Array.isArray(earlier) ? earlier.map(bytesOf) : [null]];
  if (its === null || !versions.every((v) => v !== null)) return NO_BYTES;
  return called(options, [its, versions], async (file, before) => (formatOf(file) === "pdf" ? originPdf(file, before) : originOf(file, before)));
}
