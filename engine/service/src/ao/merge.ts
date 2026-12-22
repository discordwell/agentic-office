// One folder file's three-way merge by line: the agent's edits to the layout it read, laid onto a fresh layout of the
// file as it is on disk now. Lines are matched by their text without the anchor: a file saved by another program, as
// Word saves one, can give every block a new identity, and then the session's own levelling sees every block as deleted
// and added. An edit whose lines the file also changed is not kept, and is named.
const ANCHOR = /^\{[0-9a-z]{6}\} /u;
const bare = (line: string): string => line.replace(ANCHOR, "");

/** The pairs of equal lines of a and b, in order: a longest common subsequence, the lines both share at each end first. */
function common(a: readonly string[], b: readonly string[]): (readonly [number, number])[] {
  let head = 0;
  while (head < a.length && head < b.length && a[head] === b[head]) head++;
  let tail = 0;
  const most = Math.min(a.length, b.length) - head;
  while (tail < most && a.at(-1 - tail) === b.at(-1 - tail)) tail++;
  const [i, j] = [a.length - tail, b.length - tail];
  return [
    ...Array.from({ length: head }, (_, k) => [k, k] as const),
    ...between(a.slice(head, i), b.slice(head, j)).map(([x, y]) => [x + head, y + head] as const),
    ...Array.from({ length: tail }, (_, k) => [i + k, j + k] as const),
  ];
}

/** The pairs of equal lines of a and b, neither sharing its first or last line with the other. */
function between(a: readonly string[], b: readonly string[]): (readonly [number, number])[] {
  const rows = Array.from({ length: a.length + 1 }, () => new Uint32Array(b.length + 1));
  const at = (i: number, j: number): number => rows[i]?.[j] ?? 0;
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--)
      (rows[i] as Uint32Array)[j] =
        a[i] === b[j] ? at(i + 1, j + 1) + 1 : Math.max(at(i + 1, j), at(i, j + 1));
  const out: (readonly [number, number])[] = [];
  let i = 0;
  let j = 0;
  while (i < a.length && j < b.length) {
    if (a[i] === b[j]) out.push([i++, j++]);
    else if (at(i + 1, j) >= at(i, j + 1)) i++;
    else j++;
  }
  return out;
}

/** Each line of `then` by its number, from 1, at its number in `now`; none for a line `now` has not. */
export const lineNumbers = (then: string, now: string): ReadonlyMap<number, number> =>
  new Map(common(then.split("\n"), now.split("\n")).map(([i, j]) => [i + 1, j + 1]));

/** The base's lines [from, to) replaced by `lines`: one edit of the agent's. */
interface Hunk {
  readonly from: number;
  readonly to: number;
  readonly lines: readonly string[];
}

function hunksOf(base: readonly string[], agent: readonly string[]): Hunk[] {
  const out: Hunk[] = [];
  let b = 0;
  let a = 0;
  for (const [i, j] of [...common(base.map(bare), agent.map(bare)), [base.length, agent.length]]) {
    if (i > b || j > a) out.push({ from: b, to: i, lines: agent.slice(a, j) });
    b = i + 1;
    a = j + 1;
  }
  return out;
}

/** An edit of the agent's that the file's own changes overlap: what the agent wrote, and the file's lines there now. */
export interface Lost {
  readonly line: number;
  readonly yours: string;
  readonly now: string;
}

/** Where a hunk goes in the fresh lines, with its anchors made the fresh ones; null when the file changed its lines. */
function placed(
  h: Hunk,
  toFresh: ReadonlyMap<number, number>,
  baseOf: ReadonlyMap<string, number>,
  fresh: readonly string[],
): { readonly start: number; readonly lines: string[] } | null {
  const start =
    h.from === h.to ? (h.from === 0 ? 0 : toFresh.get(h.from - 1)) : toFresh.get(h.from);
  if (start === undefined) return null;
  const at = h.from === h.to ? start + (h.from === 0 ? 0 : 1) : start;
  for (let k = h.from; k < h.to; k++) if (toFresh.get(k) !== at + k - h.from) return null;
  const lines: string[] = [];
  for (const line of h.lines) {
    const anchor = ANCHOR.exec(line)?.[0];
    const i = anchor === undefined ? undefined : baseOf.get(anchor);
    if (anchor === undefined || i === undefined) {
      lines.push(line);
      continue;
    }
    const f = toFresh.get(i);
    if (f === undefined) return null;
    lines.push(`${ANCHOR.exec(fresh[f] ?? "")?.[0] ?? ""}${bare(line)}`);
  }
  return { start: at, lines };
}

/** `agent` is `base` as the agent edited it; `fresh` is the file's layout now. The merged text and the edits not kept. */
export function mergeLines(
  base: string,
  agent: string,
  fresh: string,
): { readonly text: string; readonly lost: readonly Lost[] } {
  const b = base.split("\n");
  const n = fresh.split("\n");
  const toFresh = new Map(common(b.map(bare), n.map(bare)));
  // Each anchor of the base by its line: an edited line is placed by the base line it was.
  const baseOf = new Map<string, number>();
  b.forEach((line, i) => {
    const anchor = ANCHOR.exec(line)?.[0];
    if (anchor !== undefined) baseOf.set(anchor, i);
  });
  const out = [...n];
  const lost: Lost[] = [];
  const kept: { readonly start: number; readonly count: number; readonly lines: string[] }[] = [];
  for (const h of hunksOf(b, agent.split("\n"))) {
    const p = placed(h, toFresh, baseOf, n);
    if (p !== null) kept.push({ start: p.start, count: h.to - h.from, lines: p.lines });
    else {
      const near = toFresh.get(h.from - 1);
      const line = near === undefined ? h.from + 1 : near + 2;
      const now = n.slice(line - 1, line - 1 + Math.max(1, h.to - h.from));
      lost.push({ line, yours: h.lines.map(bare).join(" "), now: now.map(bare).join(" ") });
    }
  }
  for (const k of kept.sort((x, y) => y.start - x.start)) out.splice(k.start, k.count, ...k.lines);
  return { text: out.join("\n"), lost };
}

/** Before each file's lines, where several are merged as one text: a sign no line of a folder holds, and the path. */
const FILE = "\u0000";

/** An edit not kept, with the file and line of the fresh layout it belongs at. */
export interface LostIn extends Lost {
  readonly file: string;
}

/**
 * Edits to files that hold one text between them, as the body's do, laid onto a fresh layout that can cut the text at
 * other lines: the files as laid out and as the agent left them, each set in the text's order, are merged as one.
 * The fresh files the edits are in, by path, and the edits not kept.
 */
export function mergeFiles(
  base: ReadonlyMap<string, string>,
  agent: ReadonlyMap<string, string>,
  fresh: ReadonlyMap<string, string>,
): { readonly texts: ReadonlyMap<string, string>; readonly lost: readonly LostIn[] } {
  const ended = (t: string): string => (t === "" || t.endsWith("\n") ? t : `${t}\n`);
  const one = (files: ReadonlyMap<string, string>): string => [...files.values()].map(ended).join("");
  const laid = [...fresh].map(([path, t]) => `${FILE}${path}\n${ended(t)}`).join("");
  const m = mergeLines(one(base), one(agent), laid);
  const files = new Map<string, string[]>([...fresh.keys()].map((path) => [path, []]));
  let path = [...fresh.keys()][0] ?? "";
  // A line put in before the first file's first is above that file's mark, and is the first file's.
  for (const line of m.text.replace(/\n$/u, "").split("\n"))
    if (line.startsWith(FILE)) path = line.slice(FILE.length);
    else files.get(path)?.push(line);
  const texts = new Map(
    [...files]
      .map(([p, lines]) => [p, lines.map((l) => `${l}\n`).join("")] as const)
      .filter(([p, t]) => t !== ended(fresh.get(p) ?? "")),
  );
  const marks = laid.split("\n").flatMap((l, k) => (l.startsWith(FILE) ? [[l.slice(1), k + 1] as const] : []));
  const lost = m.lost.map((x) => {
    const [file, at] = marks.findLast(([, k]) => k < x.line) ?? marks[0] ?? ["", 0];
    return { ...x, file, line: Math.max(1, x.line - at) };
  });
  return { texts, lost };
}
