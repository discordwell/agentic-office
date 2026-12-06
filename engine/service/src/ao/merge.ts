// One folder file's three-way merge by line: the agent's edits to the layout it read, laid onto a fresh layout of the
// file as it is on disk now. Lines are matched by their text without the anchor: a file saved by another program, as
// Word saves one, can give every block a new identity, and then the session's own levelling sees every block as deleted
// and added. An edit whose lines the file also changed is not kept, and is named.
const ANCHOR = /^\{[0-9a-z]{6}\} /u;
const bare = (line: string): string => line.replace(ANCHOR, "");

/** The pairs of equal lines of a and b, in order: a longest common subsequence. */
function common(a: readonly string[], b: readonly string[]): (readonly [number, number])[] {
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
