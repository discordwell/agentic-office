// How many lines have each style, by the marker they show: counted in each stretch of the blocks by itself, so that a
// change counts its own stretch again and adds the counts up.
import type { ProjectedBlock } from "@agentic-office/contracts";
import { keptWith } from "../../../core/kept.ts";
import { isNameStyle, isPlaceStyle } from "../../../core/styles/place-styles.ts";
import { markerKey } from "./lines.ts";

/** The body's texts of one marker key and one style, those in cells apart from the others. */
export interface Count {
  readonly key: string;
  readonly style: string;
  readonly inCell: boolean;
  readonly n: number;
  /** How many of them a hand numbered between a list's items, "47A.⇥Words" (diff/lettered.ts). */
  readonly lettered: number;
  /** Where the first of them stands among the blocks, and the first that no hand numbered. */
  readonly first: number;
  readonly plain: number;
  /** The first number or bullet one of them shows, and where. */
  readonly label: string | null;
  readonly labelled: number;
}
/** The counts of some blocks, and the styles of the list items among them, the headers' and notes' too. */
export interface Census {
  readonly counts: readonly Count[];
  readonly listed: ReadonlySet<string>;
}

/** The words of a line numbered by hand between a list's items, "47A.⇥Words" (diff/lettered.ts). */
const LETTERED = /^\(?\S*[0-9][A-Za-z]{1,2}[.)]{0,2}⇥/u;
const NOWHERE = Number.POSITIVE_INFINITY;

const countedBy = keptWith<Census & { readonly size: number }>();

function added(into: Map<string, Count>, c: Count, from: number): void {
  const id = `${c.inCell} ${c.key} ${c.style}`;
  const had = into.get(id);
  const now = { ...c, first: c.first + from, plain: c.plain + from, labelled: c.labelled + from };
  if (had === undefined) into.set(id, now);
  else
    into.set(id, {
      ...had,
      n: had.n + now.n,
      lettered: had.lettered + now.lettered,
      plain: Math.min(had.plain, now.plain),
      ...(had.label === null ? { label: now.label, labelled: now.labelled } : {}),
    });
}

function counted(blocks: readonly ProjectedBlock[]): Census & { readonly size: number } {
  const counts = new Map<string, Count>();
  const listed = new Set<string>();
  blocks.forEach((b, k) => {
    if (b.kind === "list_item") listed.add(b.style);
    if (!("text" in b) || b.scope !== "body") return;
    const key = markerKey(b);
    const lettered = key === "" && LETTERED.test(b.text);
    const label = (b.list?.label ?? "") === "" ? null : (b.list?.label ?? null);
    added(counts, { key, style: b.style, inCell: b.inCell !== null, n: 1, lettered: lettered ? 1 : 0, first: 0, plain: lettered ? NOWHERE : 0, label, labelled: label === null ? NOWHERE : 0 }, k);
  });
  return { counts: [...counts.values()], listed, size: blocks.length };
}

/** The census of blocks in stretches, each list of blocks an object of its own in every draft that has it. */
export function censusOf(stretches: readonly (readonly ProjectedBlock[])[]): Census {
  const counts = new Map<string, Count>();
  const listed = new Set<string>();
  let from = 0;
  for (const blocks of stretches) {
    const own = countedBy(blocks, [], () => counted(blocks));
    for (const c of own.counts) added(counts, c, from);
    for (const s of own.listed) listed.add(s);
    from += own.size;
  }
  return { counts: [...counts.values()], listed };
}

/**
 * The style most body lines of each marker key have: it needs no tag. A line numbered by hand in its list's style is left
 * out, so a plain line written after a few of them takes no list's style and indent; the style of a title, a contents
 * list, a caption, a header or a note is no plain line's (place-styles.ts), however few lines of another stand beside
 * it. `cells`: of a table's cells' paragraphs instead, of which only a title's is none, as forms set theirs in any.
 */
export function markerDefaults({ counts, listed }: Census, cells = false): Map<string, string> {
  const apart = cells ? isNameStyle : isPlaceStyle;
  const own = counts
    .filter((c) => c.inCell === cells)
    .map((c) => (listed.has(c.style) ? { ...c, n: c.n - c.lettered, first: c.plain } : c))
    .filter((c) => c.n > 0)
    .sort((a, b) => a.first - b.first);
  const out = new Map<string, string>();
  for (const [key, all] of Map.groupBy(own, (c) => c.key)) {
    let best: Count | null = null;
    // A tie goes to Normal, Word's own paragraph style (a new file's few lines, ao new).
    for (const c of all)
      if ((key !== "" || !apart(c.style)) && (best === null || c.n > best.n || (c.n === best.n && c.style === "Normal")))
        best = c;
    // A plain line's style is the default only when two lines share it, so a new file's one title line does not make
    // every line written after it a title.
    if (key === "" && (best === null || best.n < 2)) out.set(key, "Normal");
    else if (best !== null) out.set(key, best.style);
  }
  return out;
}
