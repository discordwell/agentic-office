// The lines of a table of contents that a save writes from the headings (ao/contents.ts). Whatever is typed over them
// asks for what the save does anyway, so they are read with the words the file has, never as a change to refuse, and a
// note says so. A line of other words typed among them is read after them. A list with lines taken out and none typed
// is left to be deleted: whole, or not at all (deletions.ts).
import type { FolderBase, FolderLine, FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import { blockContent } from "./line.ts";

/** A line with the ↳ lines under it. */
type Held = readonly [FolderLine, ...FolderLine[]];

function heldLines(lines: readonly FolderLine[]): Held[] {
  const out: [FolderLine, ...FolderLine[]][] = [];
  for (const l of lines) {
    const last = out.at(-1);
    if (l.kind === "attach" && last !== undefined) last.push(l);
    else out.push([l]);
  }
  return out;
}

const FIELD = "⟦field TOC";
const anchorOf = ([l]: Held): string => (l.kind === "attach" ? "" : l.anchor);
const wordsOf = ([l]: Held): string => (l.kind === "block" ? blockContent({ ...l, meta: [] }) : "");
const styleOf = ([l]: Held): string => (l.kind === "block" ? (l.meta[0] ?? "") : "");
/** Words that end as an entry does, in a tab and a page number. */
const PAGED = /⇥\s*(?:\d+|[ivxlcdm]+)$/iu;

interface Read {
  readonly lines: readonly FolderLine[];
  /** The lines typed over the list's, or where one was taken out. */
  readonly typed: readonly LineAt[];
}

/** Word's own styles of a list's entries, which no other line is set in. */
const ENTRY_STYLE = /^toc \d$/iu;

/**
 * Whether a line is typed as an entry of the list `base`: it shows the field, or stands in its entries' style, ending
 * in a page number where that style is one the text may have too.
 */
function entryOf(base: readonly Held[]): (h: Held | undefined) => boolean {
  const styles = new Set(base.map(styleOf).filter((s) => s !== ""));
  const styled = (h: Held): boolean =>
    styles.has(styleOf(h)) && (ENTRY_STYLE.test(styleOf(h)) || PAGED.test(wordsOf(h)));
  return (h) => h !== undefined && anchorOf(h) === "new" && (wordsOf(h).includes(FIELD) || styled(h));
}

/** The lines `from` to `to` of `now` that stand where the list `base` stood, null for a list taken out whole. */
function region(base: readonly Held[], now: readonly Held[]): readonly [number, number] | null {
  const own = new Set(base.map(anchorOf));
  const typed = entryOf(base);
  const at = now.findIndex((h) => own.has(anchorOf(h)));
  let from = at < 0 ? now.findIndex(typed) : at;
  let to = Math.max(from, now.findLastIndex((h) => own.has(anchorOf(h))));
  while (typed(now[from - 1])) from--;
  while (typed(now[to + 1])) to++;
  const shown = now.slice(Math.max(from, 0), to + 1).some((h) => wordsOf(h).includes(`${FIELD}:`));
  return shown ? [from, to] : null;
}

/** `now` with the list `base` as the file has it, each of its lines whose words stay as the agent's has it. */
function listRead(base: readonly Held[], now: readonly Held[]): Read | null {
  const found = base.length === 0 ? null : region(base, now);
  if (found === null) return null;
  const [from, to] = found;
  const was = new Map(base.map((h) => [anchorOf(h), h] as const));
  const entry = entryOf(base);
  const kept = new Map<string, Held>();
  const typed: LineAt[] = [];
  const others: Held[] = [];
  for (const h of now.slice(from, to + 1)) {
    const [line, ...under] = h;
    const old = kept.has(anchorOf(h)) ? undefined : was.get(anchorOf(h));
    const same = old !== undefined && wordsOf(old) === wordsOf(h);
    if (old !== undefined) kept.set(anchorOf(h), same ? h : [{ ...old[0], at: line.at }, ...under]);
    if (old !== undefined || was.has(anchorOf(h)) || entry(h) || (anchorOf(h) === "new" && PAGED.test(wordsOf(h)))) {
      if (!same) typed.push(line.at);
    } else others.push(h);
  }
  const first = now[from]?.[0].at;
  const order = [...kept.keys()].join() === [...was.keys()].filter((a) => kept.has(a)).join();
  if (first === undefined || (order && typed.length === 0 && others.length === 0)) return null;
  const list = base.flatMap((h) => kept.get(anchorOf(h)) ?? h.map((l) => ({ ...l, at: first })));
  return {
    lines: [...now.slice(0, from).flat(), ...list, ...others.flat(), ...now.slice(to + 1).flat()],
    typed: order || typed.length > 0 ? typed : [first],
  };
}

/**
 * A body file's `lines` with each table of contents a save rebuilds as `was`, the file's own lines, have it; and the
 * problems with the rest.
 */
export function pastContents(
  spans: FolderBase["spans"],
  was: () => readonly FolderLine[],
  lines: readonly FolderLine[],
  problems: readonly FolderProblem[],
): Read & { readonly problems: readonly FolderProblem[] } {
  const lists = (spans ?? []).filter((s) => s.rebuilt === true);
  if (lists.length === 0) return { lines, problems, typed: [] };
  const base = heldLines(was());
  let out = lines;
  const typed: LineAt[] = [];
  const read: string[] = [];
  for (const { anchors } of lists) {
    const own = new Set<string>(anchors);
    const r = listRead(base.filter((h) => own.has(anchorOf(h))), heldLines(out));
    if (r === null) continue;
    out = r.lines;
    typed.push(...r.typed);
    read.push(...anchors.map((a) => `{${a}}`));
  }
  const about = (p: FolderProblem): boolean =>
    read.length > 0 && p.wrote !== null && [FIELD, ...read].some((x) => p.wrote?.includes(x));
  return { lines: out, problems: problems.filter((p) => !about(p)), typed };
}
