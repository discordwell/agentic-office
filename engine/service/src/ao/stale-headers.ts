// A header or footer that repeats words of the body a save has changed: the revision, the date or the title that stood
// in both, the body's now another. The receipt names its line in header-footer.md once, with the line to write. By the
// file's own words alone: a line's words changed for others, or a row added at the end of a table, or at its top, whose
// cell takes the place of the last one's, "C" under "B" in a column Rev where the header reads Revision B. Words of a
// field are Word's to change, and a text box's are named by stale-boxes.ts.
import type { SaveReport } from "@agentic-office/contracts/folder";
import { names, NOT_WORDS } from "./replaced-words.ts";

type Files = ReadonlyMap<string, string>;
const FILE = "header-footer.md";
/** The longest line the receipt writes out. */
const LONGEST = 300;
/** The most words of a line that are compared. */
const COMPARED = 400;
const WORD = /[\p{L}\p{N}](?:[\p{L}\p{N}\p{M}.,/\-‐‑–_'’&+]*[\p{L}\p{N}])?/gu;
const DIGIT = /\p{N}/u;

/** A word and where it stands in its line. */
interface Word {
  readonly text: string;
  readonly from: number;
  readonly to: number;
}
const wordsOf = (line: string): Word[] =>
  [...line.replace(NOT_WORDS, (m) => " ".repeat(m.length)).matchAll(WORD)].map((m) => ({
    text: m[0],
    from: m.index,
    to: m.index + m[0].length,
  }));
const said = (words: readonly Word[]): string => words.map((w) => w.text).join(" ");

/** The line's text from its first of these words to its last, null where a look or a mark stands among them. */
function between(line: string, words: readonly Word[]): string | null {
  const text = line.slice(words[0]?.from ?? 0, words.at(-1)?.to ?? 0);
  return /[[\]{}⟦⟧*_|\\]/u.test(text) ? null : text;
}

/** Words of the body another took the place of. */
interface Swap {
  readonly was: readonly string[];
  /** The words beside them on their line, which a repeat of them has too. */
  readonly before: readonly string[];
  readonly after: readonly string[];
  readonly now: string;
  /** The words over their column. */
  readonly label: readonly string[];
  /** All the words of their line or cell. */
  readonly whole: boolean;
  /** A row added beside the one that holds them, which stays. */
  readonly row: boolean;
  readonly at: string;
}

/** Two lines' words that differ, by the longest run of words they share in order: from and to in each. */
function hunks(a: readonly string[], b: readonly string[]): (readonly [number, number, number, number])[] {
  const best = Array.from({ length: a.length + 1 }, () => new Uint16Array(b.length + 1));
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--)
      (best[i] as Uint16Array)[j] =
        a[i] === b[j] ? (best[i + 1]?.[j + 1] ?? 0) + 1 : Math.max(best[i + 1]?.[j] ?? 0, best[i]?.[j + 1] ?? 0);
  const out: [number, number, number, number][] = [];
  let [i, j, from, to] = [0, 0, 0, 0];
  const close = (): void => {
    if (i > from || j > to) out.push([from, i, to, j]);
  };
  while (i < a.length && j < b.length)
    if (a[i] === b[j]) {
      close();
      [from, to] = [++i, ++j];
    } else if ((best[i + 1]?.[j] ?? 0) >= (best[i]?.[j + 1] ?? 0)) i++;
    else j++;
  [i, j] = [a.length, b.length];
  close();
  return out;
}

/** What one text's change to another swapped. */
function swapsIn(was: string, now: string, label: readonly string[], at: string): Swap[] {
  const [a, b] = [wordsOf(was), wordsOf(now)];
  if (a.length === 0 || b.length === 0 || Math.max(a.length, b.length) > COMPARED) return [];
  const [old, fresh] = [a.map((w) => w.text), b.map((w) => w.text)];
  const all = { before: [], after: [], label, whole: true, row: false, at };
  const whole: Swap = { ...all, was: old, now: between(now, b) ?? said(b) };
  return [
    ...(old.join(" ") === fresh.join(" ") ? [] : [whole]),
    ...hunks(old, fresh).flatMap(([i0, i1, j0, j1]): Swap[] => {
      const put = b.slice(j0, j1);
      if (i0 === i1 || j0 === j1 || (i0 === 0 && i1 === old.length)) return [];
      return [{ ...all, whole: false, was: old.slice(i0, i1), before: old.slice(0, i0), after: old.slice(i1), now: between(now, put) ?? said(put) }];
    }),
  ];
}

interface Row {
  readonly anchor: string | null;
  readonly cells: readonly string[];
  readonly at: string;
}
interface Line {
  readonly text: string;
  readonly at: string;
}
interface Body {
  readonly lines: ReadonlyMap<string, Line>;
  readonly tables: ReadonlyMap<string, readonly Row[]>;
  readonly all: readonly string[];
}

/** The body's lines and tables by their anchors. */
function bodyOf(files: Files): Body {
  const lines = new Map<string, Line>();
  const tables = new Map<string, Row[]>();
  const all: string[] = [];
  for (const [path, text] of files) {
    if (path !== "body.md" && !path.startsWith("body/")) continue;
    let rows: Row[] | null = null;
    text.split("\n").forEach((line, k) => {
      const [, anchor = null, rest = ""] = /^(?:\{([0-9a-z]{6})\} )?(.*)$/u.exec(line) ?? [];
      const at = `${path} line ${k + 1}`;
      const bare = rest.replace(/^\[[^\]]*\] (?=\|)/u, "");
      all.push(said(wordsOf(line)));
      if (bare.startsWith("|")) {
        rows?.push({ anchor, cells: bare.split(/(?<!\\)\|/u).slice(1, -1).map((c) => c.trim()), at });
        return;
      }
      if (/^(?:\{[0-9a-z]{6}\}\+| *↳)/u.test(line)) return;
      rows = null;
      if (anchor === null) return;
      if (rest.includes("⟦table")) tables.set(anchor, (rows = []));
      else lines.set(anchor, { text: rest, at });
    });
  }
  return { lines, tables, all };
}

/** What a table's changed cells swapped, and a row added at its end or its top, for the one that was there. */
function swapsInTable(was: readonly Row[], now: readonly Row[], written: (at: string) => boolean): Swap[] {
  const heads = was[0]?.cells ?? [];
  const label = (c: number): string[] => wordsOf(heads[c] ?? "").map((w) => w.text);
  const cells = now.flatMap((r) => {
    const old = was.find((o) => o.anchor !== null && o.anchor === r.anchor);
    if (old === undefined || old.cells.length !== r.cells.length || !written(r.at)) return [];
    return r.cells.flatMap((text, c) => {
      const left = wordsOf(r.cells[c - 1] ?? "").map((w) => w.text);
      return swapsIn(old.cells[c] ?? "", text, old === was[0] ? left : [...label(c), ...left], r.at);
    });
  });
  const place = (r: Row | undefined): number => now.findIndex((x) => x.anchor !== null && x.anchor === r?.anchor);
  const fresh = (from: number, to: number): boolean =>
    to > from && now.slice(from, to).every((r) => r.anchor === null && written(r.at));
  const [first, last] = [place(was[1]), place(was.at(-1))];
  const pairs: [Row | undefined, Row | undefined][] = [];
  if (was.length > 1 && last >= 0 && fresh(last + 1, now.length)) pairs.push([was.at(-1), now.at(-1)]);
  if (was.length > 1 && place(was[0]) === 0 && fresh(1, first)) pairs.push([was[1], now[1]]);
  const added = pairs.flatMap(([old, put]) =>
    (old?.cells ?? []).flatMap((text, c): Swap[] => {
      const [a, b] = [wordsOf(text), wordsOf(put?.cells[c] ?? "")];
      const alone = was.filter((r) => said(wordsOf(r.cells[c] ?? "")) === said(a)).length === 1;
      if (a.length === 0 || b.length === 0 || said(a) === said(b) || !alone) return [];
      const to = between(put?.cells[c] ?? "", b) ?? said(b);
      return [{ was: a.map((w) => w.text), before: [], after: [], now: to, label: label(c), whole: true, row: true, at: put?.at ?? "" }];
    }),
  );
  return [...cells, ...added];
}

/** Whether one of these words begins with the other, as Revision does with Rev. */
function alike(a: string, b: string): boolean {
  const [short = "", long = ""] = [a.toLowerCase(), b.toLowerCase()].sort((x, y) => x.length - y.length);
  return long.startsWith(short) && (short.length > 2 || short === long);
}

/** Where a line of the header repeats what a swap took: the words said, and the stretch to write anew. */
interface Repeat {
  readonly says: string;
  readonly from: number;
  readonly to: number;
  readonly now: string;
  readonly at: string;
}

function repeats(line: string, words: readonly Word[], s: Swap, left: readonly string[]): Repeat[] {
  const n = s.was.length;
  const [value = ""] = s.was;
  return words.flatMap((w, k): Repeat[] => {
    const over = words[k - 1]?.text ?? "";
    const glued = n === 1 && w.text !== value && w.text.endsWith(value) ? w.text.slice(0, -value.length) : "";
    // "v3" and "RevB": the column's word and its cell as one.
    if (/^\p{L}+$/u.test(glued) && s.label.some((l) => l.toLowerCase().startsWith(glued.toLowerCase())))
      return [{ says: w.text, from: w.from + glued.length, to: w.to, now: s.now, at: s.at }];
    if (s.was.some((x, i) => words[k + i]?.text !== x)) return [];
    const stretch = { from: w.from, to: words[k + n - 1]?.to ?? w.to, now: s.now, at: s.at };
    if (between(line, words.slice(k, k + n)) === null) return [];
    if (s.label.some((l) => alike(l, over))) return [{ ...stretch, says: `${over} ${s.was.join(" ")}` }];
    let [a, b] = [0, 0];
    while (a < s.before.length && words[k - a - 1] !== undefined && s.before.at(-a - 1) === words[k - a - 1]?.text) a++;
    while (b < s.after.length && words[k + n + b] !== undefined && s.after[b] === words[k + n + b]?.text) b++;
    const phrase = words.slice(k - a, k + n + b);
    const says = said(phrase);
    const gap = (x: Word | undefined, y: Word | undefined): string => line.slice(x?.to ?? 0, y?.from ?? line.length);
    // A part of the line of its own, between dots, bars or tabs.
    const own =
      (k - a === 0 || /[^\s,]/u.test(gap(words[k - a - 1], phrase[0]))) &&
      (words[k + n + b] === undefined || /[^\s,]/u.test(gap(phrase.at(-1), words[k + n + b])));
    // One word of a longer name, or a short number, is not told by itself.
    const told =
      names(says) && (s.row ? DIGIT.test(says) : own || DIGIT.test(says) || (n > 1 && names(s.was.join(" "))));
    const stands = !s.row && !(s.whole && own) && left.some((l) => ` ${l} `.includes(` ${says} `));
    return told && !stands ? [{ ...stretch, says }] : [];
  });
}

const quoted = (xs: readonly string[]): string => {
  const all = [...new Set(xs)].map((x) => `"${x}"`);
  return all.length < 2 ? all.join("") : `${all.slice(0, -1).join(", ")} and ${all.at(-1) ?? ""}`;
};

/** The receipt's lines on the headers and footers that still say what this save changed in the body; none when none does. */
export function staleHeaders(
  base: Files,
  now: Files,
  report: Exclude<SaveReport, { outcome: "refused" }>,
): string[] {
  const heads = (now.get(FILE) ?? "").split("\n").map((line, k) => ({ line, at: k + 1, words: wordsOf(line) }));
  if (heads.every((h) => h.words.length === 0)) return [];
  const ats = new Set(report.lines.map((l) => `${l.at.file} line ${l.at.line}`));
  const written = (at: string): boolean => ats.has(at);
  const [was, is] = [bodyOf(base), bodyOf(now)];
  const swaps = [
    ...[...is.lines].flatMap(([anchor, l]) => {
      const old = was.lines.get(anchor);
      return old === undefined || old.text === l.text || !written(l.at) ? [] : swapsIn(old.text, l.text, [], l.at);
    }),
    ...[...is.tables].flatMap(([anchor, rows]) => swapsInTable(was.tables.get(anchor) ?? [], rows, written)),
  ];
  const stale = heads.flatMap(({ line, at, words }) => {
    if (!/^\{[0-9a-z]{6}\}/u.test(line)) return [];
    const found: Repeat[] = [];
    for (const r of swaps.flatMap((s) => repeats(line, words, s, is.all)))
      if (!found.some((f) => r.from < f.to && f.from < r.to)) found.push(r);
    if (found.length === 0) return [];
    const write = [...found].sort((a, b) => b.from - a.from).reduce((l, r) => l.slice(0, r.from) + r.now + l.slice(r.to), line);
    const places = [...new Set(found.map((r) => r.at))];
    const where = places.length === 1 ? `${places[0] ?? ""} now says` : "the body now says";
    const what = `${quoted(found.map((r) => r.says))}, where ${where} ${quoted(found.map((r) => r.now))}`;
    return [{ at, what, write }];
  });
  return [...new Set(stale.map((s) => s.what))].map((what) => {
    const [first, ...more] = stale.filter((x) => x.what === what);
    const at = first?.at ?? 0;
    const write = first?.write ?? "";
    const line = write.length > LONGEST ? "" : more.length === 0 ? `, write that line as ${write}` : `, write line ${at} as ${write}`;
    const lines = more.length === 0 ? `line ${at} still says` : `lines ${[at, ...more.map((m) => m.at)].join(", ")} still say`;
    return `${FILE} ${lines} ${what}: to change ${more.length === 0 ? "it" : "them"} too${line || ", change those words there"}`;
  });
}
