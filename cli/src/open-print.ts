// What a call that opens files prints. A harness shows a command's answer whole up to about 30,000 characters, and of
// a longer one its first lines alone, so an answer past that is read again file by file. Everything one call prints
// stays under PRINTED: of each file first where its folder is and its guide, a guide of the same kind as one above by
// the lines that differ from it, then as much of each file's text as fits, in equal shares, and one line that names
// where the rest is read. `numbered` and `size` are every format's own.
import type { Said } from "./verbs.ts";

/** The most one call prints, in characters, and in bytes 1 / BYTE times that: some harnesses count these, some those. */
export const PRINTED = 28_000;
const BYTE = 0.95;

/** Kept free for each file: its words that change with what is printed, and the line that names where the rest is. */
const ROOM_FOR_REST = 300;

/** A file's lines as `cat -n` numbers them; the newline after the last line starts no line. */
export const numbered = (text: string): string[] =>
  text
    .replace(/\n$/u, "")
    .split("\n")
    .map((l, i) => `${String(i + 1).padStart(6)}\t${l}`);

export const size = (lines: readonly string[]): number =>
  lines.reduce((n, l) => n + Math.max(l.length, BYTE * Buffer.byteLength(l, "utf8")) + 1, 0);

/** What an open prints of a folder's files: `then` names it after the words that name the guide, as ", then body.md". */
export interface Shown {
  readonly then: string;
  readonly lines: readonly string[];
}

/** What one file's open has to print. */
export interface Opened {
  readonly kind: "docx" | "xlsx" | "pptx" | "pdf";
  readonly name: string;
  readonly folder: string;
  /** What became of the file and its folder, above all else. */
  readonly first: readonly string[];
  /** Its first sentence: which folder holds the file, and as what. */
  readonly holds: string;
  /** The line on how to work (working.ts). */
  readonly working: string;
  /** README.md. */
  readonly guide: string;
  /** The folder's other files in at most `room`, by `size`, but for the line that names where the rest is. */
  readonly text: (room: number) => Shown;
  /** Below all else: the sums the file prints that do not work out, a PDF's pages as drawn. */
  readonly last: readonly string[];
}

/** What the call printed before these files: its size, and the guide of each kind that stands whole in it. */
export interface Before {
  readonly taken: number;
  readonly guides: ReadonlyMap<Opened["kind"], { readonly name: string; readonly text: string }>;
}
const NOTHING: Before = { taken: 0, guides: new Map() };

/** The line that names where to read what an answer did not hold. */
export const readOn = (folder: string, at: string): string =>
  `The rest did not fit in this answer: read on in ${folder}/${at}.`;

/** `lines` whole where `room` holds them, else as many as it holds and one line that names where to read on. */
export function within(
  lines: readonly string[],
  room: number,
  folder: string,
  paths: readonly string[],
): string[] {
  if (size(lines) <= room) return [...lines];
  const heads = (l: string): string | undefined => paths.find((p) => l.trimStart().startsWith(p));
  let end = 0;
  for (let used = 0; end < lines.length; end++) {
    used += size([lines[end] ?? ""]);
    if (used > room) break;
  }
  // No file's name stands last with nothing of the file under it.
  while (end > 0 && (lines[end - 1] === "" || lines[end - 1]?.endsWith(".md:") === true)) end--;
  const next = lines.slice(end).find((l) => l !== "") ?? "";
  const line = /^ *(\d+)\t/u.exec(next)?.[1];
  const path = heads(next) ?? lines.slice(0, end).map(heads).findLast((p) => p !== undefined);
  const at = path === undefined ? "" : path + (line === undefined ? "" : ` from line ${line}`);
  return [
    ...lines.slice(0, end),
    ...(end === 0 ? [] : [""]),
    readOn(folder, at),
  ];
}

const FOLLOWS = "follows";
/** How a file's guide is printed: the words after "Its guide, README.md,", and the lines. */
interface GuideShown {
  readonly said: string;
  readonly lines: readonly string[];
}

function guideIn(f: Opened, above: Before["guides"], room: number, alone: boolean): GuideShown {
  const same = above.get(f.kind);
  const its = f.guide.split("\n");
  const known = new Set(same?.text.split("\n"));
  const lines = same === undefined ? its : its.filter((l) => !known.has(l));
  if (same === undefined && (alone || size(lines) <= room))
    return { said: FOLLOWS, lines: within(lines, room, f.folder, ["README.md"]) };
  if (same !== undefined && size(lines) <= room)
    return { said: `is that of ${same.name} above, but for the lines that follow`, lines };
  return { said: `did not fit in this answer: read ${f.folder}/README.md whole before you edit`, lines: [] };
}

/** `room` shared out: a text that needs less than an equal share leaves what is over to the others. */
function shares(wants: readonly number[], room: number): number[] {
  const out = wants.map(() => 0);
  let [left, others] = [room, wants.length];
  for (const [k, want] of [...wants.entries()].sort((a, b) => a[1] - b[1])) {
    out[k] = Math.max(0, Math.floor(left / others));
    left -= Math.min(want, out[k] ?? 0);
    others--;
  }
  return out;
}

/** The answer: every file's first lines and guide, then every file's text. */
function laid(files: readonly Opened[], guides: readonly GuideShown[], texts: readonly Shown[]): string {
  const one = files.length === 1;
  const heads = files.flatMap((f, k) => {
    const { said = "", lines = [] } = guides[k] ?? {};
    const then = one && said === FOLLOWS ? (texts[k]?.then ?? "") : "";
    const working = files.findIndex((g) => g.working === f.working) === k ? [f.working] : [];
    const own = [...f.first, `${f.holds} Its guide, README.md, ${said}${then}.`, ...working];
    return [...(k === 0 ? [] : [""]), ...own, ...(lines.length === 0 ? [] : ["", ...lines])];
  });
  const bodies = files.flatMap((f, k) => {
    const lines = texts[k]?.lines ?? [];
    const from = one ? [] : [`From ${f.folder}/:`];
    return [...(lines.length === 0 ? [] : ["", ...from, ...lines]), ...f.last];
  });
  return [...heads, ...bodies].join("\n");
}

/** The first `n` of the files as they are printed, and where the others are laid out. */
function withoutRoom(files: readonly Opened[], n: number, before: Before): string {
  const [f] = files;
  if (n === 0 && files.length === 1 && f !== undefined)
    return [
      ...f.first,
      `${f.holds} This answer has no room for more: read ${f.folder}/README.md, its guide, whole before you edit, then its other files.`,
    ].join("\n");
  const more = `${files.length - n} ${n === 0 ? "" : "more "}files are laid out, each in its own folder beside it, <file>.ao/: read README.md there, its guide, whole before you edit one.`;
  if (n === 0) return more;
  const taken = before.taken + size(["", more]);
  return `${printed(files.slice(0, n), { ...before, taken })}\n\n${more}`;
}

/** What a call prints of the files it opened, after `before`. */
export function printed(files: readonly Opened[], before: Before = NOTHING): string {
  const alone = files.length === 1 && before.taken === 0;
  const all = PRINTED - before.taken;
  const own = (f: Opened): number =>
    size([...f.first, f.holds, f.working, ...f.last, f.folder]) + ROOM_FOR_REST;
  // The first files whose own lines take no more than half the answer are printed, one alone always.
  let [room, n] = [all, 0];
  while (n < files.length && (alone || room - own(files[n] as Opened) > all / 2)) room -= own(files[n++] as Opened);
  if (n < files.length) return withoutRoom(files, n, before);
  const known = new Map(before.guides);
  const guides = files.map((f) => {
    const guide = guideIn(f, known, room, alone);
    if (guide.said === FOLLOWS) known.set(f.kind, { name: f.name, text: f.guide });
    room -= size(guide.lines);
    return guide;
  });
  const texts = files.map((f) => f.text(Infinity));
  const whole = laid(files, guides, texts);
  if (size([whole]) <= all) return whole;
  const rooms = shares(texts.map((t) => size(t.lines)), room);
  return laid(files, guides, files.map((f, k) => f.text(rooms[k] ?? 0)));
}

/** An open's answer. */
export const openedSaid = (f: Opened): Said => ({ exit: 0, text: printed([f]), opened: [f] });

/** `said` with `lines` above it, all of it still under PRINTED where it opened a file. */
export function above(lines: readonly string[], said: Said, exit: Said["exit"] = said.exit): Said {
  const [f, ...others] = said.opened ?? [];
  if (f === undefined) return { ...said, exit, text: [...lines, said.text].join("\n") };
  const opened = [{ ...f, first: [...lines, ...f.first] }, ...others];
  return { ...said, exit, opened, text: printed(opened) };
}

/** The most files a call says did not open, each with why. */
const REFUSED = 10;

/** The answer of one call that opened several files: what each one that did not open says, then the others together. */
export function together(each: readonly Said[]): Said {
  const opened = each.flatMap((s) => s.opened ?? []);
  const not = each.filter((s) => s.opened === undefined).map((s) => s.text);
  const more = not.length - REFUSED;
  const refused = more <= 1 ? not : [...not.slice(0, REFUSED), `${more} more did not open: open one alone to see why.`];
  const exit = each.map((s) => s.exit).reduce((a, b) => (b > a ? b : a), 0);
  return opened.length === 0
    ? { exit, text: refused.join("\n") }
    : above([...refused, ...(refused.length === 0 ? [] : [""])], { exit, text: "", opened });
}
