// A contents list that is no field: lines typed one under another, or links, each the words of a heading further down,
// with its number and mostly its page. No save and no update in Word brings it to the headings, so where a save that
// changes them leaves its lines as they were, the receipt says which lines to write, as what, and what has no entry.
import { TOKENS } from "@agentic-office/contracts/marks";

const LINE = /^(?:\{([0-9a-z]{6})\} )?((?:\[[^\]]*\] )?\s*(?:#{1,9} |- )?)(.*)$/u;
/** Fewer lines than this that name headings are no list. */
const LEAST = 3;
const NAMED = 5;
/** A marker that says nothing of a heading: a plain line, a bullet. */
const PLAIN = /^\s*(?:- )?$/u;

interface Line {
  /** Its place among the body's lines. */
  readonly k: number;
  readonly file: string;
  readonly n: number;
  readonly anchor: string;
  /** Its [ ], its marker and whether it is all bold: a new line with a heading's is one more of them. */
  readonly kind: string;
  /** Its words with its number, a tab a space. */
  readonly words: string;
  /** An entry's words, its page apart. */
  readonly entry: string;
}

const isBody = (path: string): boolean => path === "body.md" || path.startsWith("body/");

/** A line's words as the page shows them: a link's, a field's result, its number, with no marks. */
const shown = (text: string): string =>
  text
    .replace(/⟦field [^⟦⟧]*?: "([^⟦⟧]*)"⟧/gu, "$1")
    .replace(TOKENS, "")
    .replace(/\[([^\]]*)\]\([^)]*\)/gu, "$1")
    .replace(/⟨([^⟩]*)⟩/gu, "$1")
    .replace(/\*\*|<\/?u>/gu, "");
const spaced = (text: string): string => text.replace(/[⇥\s]+/gu, " ").trim();

function linesOf(texts: ReadonlyMap<string, string>): Line[] {
  const all = [...texts].flatMap(([file, text]) =>
    isBody(file) ? text.split("\n").map((l, k) => ({ file, n: k + 1, m: LINE.exec(l) })) : [],
  );
  return all
    .filter(({ m }) => m !== null && !/^\s*(?:↳|\|)/u.test(m[3] ?? "") && !/⟦field TOC/u.test(m[3] ?? ""))
    .map(({ file, n, m }, k) => {
      const raw = m?.[3] ?? "";
      const words = shown(raw);
      return {
        k,
        file,
        n,
        anchor: m?.[1] ?? "",
        kind: `${m?.[2] ?? ""}${/^\*\*.*\*\*$/u.test(raw) ? "**" : ""}`,
        words: spaced(words),
        entry: spaced(words.replace(/⇥[\divxlcIVXLC]+\s*$/u, "")),
      };
    });
}

/** A heading's words as an entry may write them: with its number, with no stop after it, or with no number. */
const FORMS: readonly ((words: string) => string)[] = [
  (w) => w,
  (w) => w.replace(/^(\S*[\p{L}\d])\.(?= )/u, "$1"),
  (w) => w.replace(/^(?:\d+(?:\.\d+)*[.)]?|[A-Z][.)]|\([a-z\d]+\)) /u, ""),
];

interface Entry {
  readonly line: Line;
  readonly heading: Line;
  readonly form: (words: string) => string;
}

/** Whether a line looks as the one it names and gives no page: the same text twice in a file, and no list of it. */
const isCopy = (line: Line, heading: Line): boolean => line.kind === heading.kind && line.words === line.entry;

/** The runs of lines side by side that each name a line below the run, by its words. */
function listsIn(lines: readonly Line[]): Entry[][] {
  const by = new Map<string, Line[]>();
  for (const l of lines)
    for (const w of new Set(FORMS.map((f) => f(l.words))))
      if (w !== "") by.set(w, [...(by.get(w) ?? []), l]);
  const named = (line: Line): Entry | null => {
    const heading = by.get(line.entry)?.findLast((x) => x.k > line.k && !isCopy(line, x));
    const form = FORMS.find((f) => heading !== undefined && f(heading.words) === line.entry);
    return heading === undefined || form === undefined ? null : { line, heading, form };
  };
  const out: Entry[][] = [[]];
  for (const l of lines) {
    const e = named(l);
    if (e !== null) out.at(-1)?.push(e);
    else if (out.at(-1)?.length !== 0) out.push([]);
  }
  return out.filter((run) => {
    const end = run.at(-1)?.line.k ?? 0;
    return run.length >= LEAST && run.every((e) => e.heading.k > end);
  });
}

const some = (all: readonly string[]): string =>
  all.length <= NAMED
    ? all.join("; ")
    : `${all.slice(0, NAMED).join("; ")}; and ${all.length - NAMED} more in the same way`;

/** What to write in one contents list, given the lines now: "write line 8 as …", in reading order; none when it fits. */
function mends(list: readonly Entry[], lines: readonly Line[], old: ReadonlySet<string>): string[] {
  const is = new Map(lines.flatMap((l) => (l.anchor === "" ? [] : [[l.anchor, l] as const])));
  const kept = list.flatMap((e) => {
    const line = is.get(e.line.anchor);
    return line === undefined ? [] : [{ line, heading: is.get(e.heading.anchor), form: e.form }];
  });
  const kinds = new Set(list.map((e) => e.heading.kind).filter((x) => !PLAIN.test(x)));
  const form = list[0]?.form ?? ((w: string): string => w);
  const end = kept.at(-1)?.line.k ?? 0;
  const said = new Set(lines.filter((l) => l.k <= end + 1).map((l) => l.entry));
  const out = kept.flatMap(({ line, heading, form }): [number, string][] => {
    const want = heading === undefined ? null : form(heading.words);
    if (want === null) return [[line.n, `take out line ${line.n}, "${line.entry}"`]];
    return want === line.entry ? [] : [[line.n, `write line ${line.n} as "${want}"`]];
  });
  for (const l of lines) {
    const want = form(l.words);
    if (old.has(l.anchor) || !kinds.has(l.kind) || l.k <= end || said.has(want)) continue;
    const above = kept.findLast((e) => e.heading !== undefined && e.heading.k < l.k)?.line;
    const at = above === undefined ? `before line ${kept[0]?.line.n ?? 1}` : `after line ${above.n}`;
    out.push([(above?.n ?? 0) + 0.5, `add "${want}" ${at}`]);
  }
  return out.sort((a, b) => a[0] - b[0]).map(([, words]) => words);
}

/** The receipt's line for each contents list typed by hand that this save left behind the headings. */
export function contentsByHand(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
): string[] {
  const was = linesOf(base);
  const lists = listsIn(was);
  if (lists.length === 0) return [];
  const lines = linesOf(now);
  const old = new Set(was.map((l) => l.anchor));
  return lists.flatMap((list) => {
    const first = lines.find((l) => l.anchor !== "" && list.some((e) => e.line.anchor === l.anchor));
    const all = first === undefined ? [] : mends(list, lines, old);
    return all.length === 0
      ? []
      : [
          `The contents list in ${first?.file} is typed by hand, so no save and no update in Word brings it to the headings: ${some(all)}.`,
        ];
  });
}
