// master.md after a save: each line it sent against the masters the file read back holds, and the agent's lines a save
// did not write laid back onto the file as it is now laid out.
import type { InchBox } from "@agentic-office/service/ao/deck";
import { q, type Change } from "./change.ts";
import type { Layout } from "./folder.ts";
import type { MasterFacts, OwnPiece } from "./master-facts.ts";
import { headLabel, isPieceLine, pieceSaid } from "./master-text.ts";
import { boxSaid } from "./say-inches.ts";

/** Every piece master.md names. */
export const masterOwn = (f: MasterFacts): OwnPiece[] => [
  ...f.shared,
  ...f.used.flatMap((b) => b.pieces),
];

/** What deck.picture's `masters` op asked, as diff-master.ts writes it. */
interface Asked {
  readonly image?: string;
  readonly on?: readonly string[];
  readonly pieces?: readonly string[];
  readonly at?: InchBox;
  readonly alt?: string;
  readonly remove?: true;
  readonly was?: string;
  readonly words?: string;
  /** A picture the layouts draw, by its anchor. */
  readonly drawn?: string;
}

/** Inches a box read back may differ from the line's, which has hundredths. */
const NEAR = 0.011;
const within = (a: InchBox, b: InchBox): boolean =>
  a.x >= b.x - NEAR &&
  a.y >= b.y - NEAR &&
  a.x + a.w <= b.x + b.w + NEAR &&
  a.y + a.h <= b.y + b.h + NEAR;

const sameNear = (a: InchBox, b: InchBox): boolean => within(a, b) && within(b, a);

const lineOf = (p: OwnPiece): string =>
  `{${p.anchor}} ${pieceSaid(p)}${p.box === null ? "" : ` · ${boxSaid(p.box)}`}`;

/** The new picture a written add made: one the masters did not hold before, in the box it asked, on each it named. */
export function pictureMade(c: Change, before: ReadonlySet<string>, now: Layout): OwnPiece | null {
  const op = c.op.masters as Asked;
  const on = op.on ?? now.masters.labels;
  const made = masterOwn(now.masters).find(
    (p) =>
      p.kind === "picture" &&
      !before.has(p.anchor) &&
      p.alt === op.alt &&
      p.box !== null &&
      op.at !== undefined &&
      within(p.box, op.at) &&
      // A master no slide uses is named in no part of master.md: its picture is another's only where all hold it.
      on.every((l) => p.masters.includes(l) || now.masters.idle.includes(l)),
  );
  return made ?? null;
}

/** Null where the masters hold what the change asked; else what they hold in its place. */
export function masterUnheld(c: Change, before: ReadonlySet<string>, now: Layout): string | null {
  const op = c.op.masters as Asked;
  if (op.was !== undefined)
    return op.was !== op.words && now.masters.words.some((w) => w.words === op.was) ? `the words ${q(op.was)} still` : null;
  if (op.drawn !== undefined) {
    const p = now.masters.pictures.find((x) => x.anchor === op.drawn);
    if (op.image === undefined && op.alt === undefined) return p === undefined ? null : `${p.said} on ${p.on}`;
    return p !== undefined && (op.alt === undefined || op.alt === p.alt) ? null : "no such picture on the layouts";
  }
  const own = masterOwn(now.masters);
  if (op.image !== undefined)
    return pictureMade(c, before, now) === null ? "no such picture on the masters it names" : null;
  const p = own.find((x) => x.targets.some((t) => op.pieces?.includes(t) === true));
  if (op.remove === true) return p === undefined ? null : lineOf(p);
  if (p === undefined) return "no such piece";
  const placed = op.at === undefined || (p.box !== null && sameNear(p.box, op.at));
  return placed && (op.alt === undefined || op.alt === p.alt) ? null : `${lineOf(p)} · alt: ${p.alt}`;
}

const anchorAt = (l: string): string | null => /^\s*\{([a-z0-9]+)\}/u.exec(l)?.[1] ?? null;

/** The end of the block line `k` starts: the lines under it are indented. */
function endOf(lines: readonly string[], k: number): number {
  let end = k + 1;
  while (/^\s+\S/u.test(lines[end] ?? "")) end++;
  return end;
}

/** Where a run of the agent's lines goes: under the `##` line of the master it stood under, or above the first. */
function placeOf(out: readonly string[], agent: readonly string[], first: number): number {
  const above = agent
    .slice(0, first - 1)
    .flatMap((l) => headLabel(l) ?? [])
    .at(-1);
  if (above !== undefined) {
    const k = out.findIndex((l) => headLabel(l) === above);
    return k < 0 ? out.length : k + 1;
  }
  const head = out.findIndex((l) => headLabel(l) !== null);
  return head < 0 ? out.length : head;
}

/** master.md laid out fresh with the agent's lines a save did not write: a piece's in place of its own, others in theirs. */
export function withMasterLines(fresh: string, mine: string, lines: readonly number[]): string {
  const out = fresh.replace(/\n$/u, "").split("\n");
  const agent = mine.split("\n");
  const kept = [...new Set(lines)]
    .sort((a, b) => a - b)
    .filter((n) => {
      const l = agent[n - 1] ?? "";
      return isPieceLine(l) || headLabel(l) !== null || /^(?:\s+\S|alt:)/u.test(l);
    });
  const runs: { first: number; lines: string[] }[] = [];
  for (const n of kept) {
    const l = agent[n - 1] ?? "";
    const last = runs.at(-1);
    if (last !== undefined && last.first + last.lines.length === n && !isPieceLine(l)) last.lines.push(l);
    else runs.push({ first: n, lines: [l] });
  }
  for (const r of runs) {
    const a = anchorAt(r.lines[0] ?? "");
    const own = a === null ? -1 : out.findIndex((l) => anchorAt(l) === a);
    if (own >= 0) out.splice(own, endOf(out, own) - own, ...r.lines);
    else out.splice(placeOf(out, agent, r.first), 0, ...r.lines, ...(a === null && r.lines.length > 0 ? [""] : []));
  }
  return `${out.join("\n")}\n`;
}
