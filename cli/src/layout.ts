// The folder brought to a fresh layout of the file. A save's rewrite, and a sync's levelling, can differ from a
// fresh layout of the same version (a body file split anew, a new line's look tag), and the next command's base is
// the fresh one. After a save the body is split as an open of the saved file splits it; an open after the file
// changed on disk keeps the turn's files and merges the agent's edits onto them. A file that holds edits no save
// took keeps them: a save's refused lines stay as written, and the body keeps the turn's files where a split anew
// would move a block into or out of their files.
import { rmSync } from "node:fs";
import { join } from "node:path";
import { mergeLines, type Lost } from "@agentic-office/service/ao";
import { openTurn } from "@agentic-office/host/session";
import { readHost, writeAtomic, type Paths } from "@agentic-office/host/state";

/**
 * Every file of the folder written as a fresh layout of the file on disk, but those in `keep`; a file of the layout
 * `before` that the fresh one has not is removed, a kept one too, since no save reads it any more. `saved`: after a
 * save, whose refused lines `keep` holds, the body is split anew. The paths written, in order; the kept files removed;
 * the fresh layout by path.
 */
export async function laidOutAgain(
  p: Paths,
  keep: ReadonlySet<string>,
  before: ReadonlySet<string>,
  saved = false,
): Promise<{
  readonly written: string[];
  readonly dropped: string[];
  readonly gone: string[];
  readonly fresh: ReadonlyMap<string, string>;
}> {
  const host = readHost(p);
  if (host === null) throw new Error(`${p.host} is gone after a save`);
  const t = await openTurn(p, host, saved ? keep : undefined);
  const now = new Map((await t.store.read(t.file)).map((f) => [f.path, f.text] as const));
  const changed = new Map(
    [...t.base].filter(([path, text]) => !keep.has(path) && now.get(path) !== text),
  );
  const stale = [...before].filter((path) => now.has(path) && !t.base.has(path));
  t.store.rewrite(changed);
  for (const path of stale) rmSync(join(p.folder, path));
  await t.close();
  const dropped = stale.filter((path) => keep.has(path));
  // A file the new layout lacks is gone, not laid out anew.
  const gone = stale.filter((path) => !keep.has(path)).sort();
  return { written: [...changed.keys()].sort(), dropped, gone, fresh: t.base };
}

/** One file's edits not kept, with the file they were in. */
export interface LostIn extends Lost {
  readonly file: string;
}

/**
 * The agent's edits, `base` to `agent` by path, laid onto the folder's `fresh` layout and written; the edits whose
 * lines the file also changed, each named.
 */
export function mergeEdits(
  p: Paths,
  edits: readonly string[],
  texts: {
    readonly base: ReadonlyMap<string, string>;
    readonly agent: ReadonlyMap<string, string>;
    readonly fresh: ReadonlyMap<string, string>;
  },
): LostIn[] {
  return edits.flatMap((file) => {
    const fresh = texts.fresh.get(file);
    if (fresh === undefined)
      return [
        { file, line: 1, yours: "every edit in this file", now: "no such file in its layout now" },
      ];
    const m = mergeLines(texts.base.get(file) ?? "", texts.agent.get(file) ?? "", fresh);
    writeAtomic(join(p.folder, file), m.text);
    return m.lost.map((x) => ({ ...x, file }));
  });
}

const QUOTE = 72;
const quoted = (t: string): string =>
  `"${t.length <= QUOTE ? t : `${t.slice(0, QUOTE - 1).trimEnd()}…`}"`;

/** The words where two texts differ, the words both share at each end left out. */
function differing(a: string, b: string): readonly [string, string] {
  const x = a.trim().split(/\s+/u);
  const y = b.trim().split(/\s+/u);
  let head = 0;
  while (head < x.length && head < y.length && x[head] === y[head]) head++;
  let tail = 0;
  while (tail < x.length - head && tail < y.length - head && x.at(-1 - tail) === y.at(-1 - tail))
    tail++;
  const part = (w: readonly string[]): string =>
    `${head > 0 ? "…" : ""}${w.slice(head, w.length - tail).join(" ")}${tail > 0 ? "…" : ""}`;
  return [part(x), part(y)];
}

/** The agent's edits the file's changes overlapped, one line each; none when no edit collided. */
export function lostLines(lost: readonly LostIn[]): string[] {
  if (lost.length === 0) return [];
  return [
    "These edits of yours overlap the file's own changes and were not kept:",
    ...lost.map((x) => {
      const [yours, now] = differing(x.yours, x.now);
      return `- ${x.file} line ${x.line}: you wrote ${quoted(yours)}, the file now has ${quoted(now)}`;
    }),
  ];
}
