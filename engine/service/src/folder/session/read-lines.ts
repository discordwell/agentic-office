// Pieces of the read-back's compares (readback.ts), apart for the file's size: a tag that reads otherwise once saved,
// named with both readings; the style a new line's [like {anchor}] gives it; a ⟦table⟧ line against the rendering's;
// where a fault is told and which anchor each line must have; the look words a new line took and did not write; a
// number typed on a line that its saved line shows all the same.
import type { FolderBase, FolderLine, FolderNote, LineAt } from "@agentic-office/contracts/folder";
import { shownWord } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { counted, FACTS, LIKE, readLook, tagOf } from "../docx/diff/index.ts";
import { HEADER_FOOTER_FILE } from "../docx/parse/file.ts";
import { SECTION_LINE } from "../docx/parse/line.ts";

type Fixed = Extract<FolderLine, { kind: "fixed" }>;
type Shown = Exclude<FolderLine, { kind: "attach" }>;

/** A tag's words as a line shows them, "no tag" for none. */
const tagWords = (words: readonly string[]): string =>
  words.length === 0 ? "no tag" : `[${words.join(" · ")}]`;

/** A tag that reads otherwise once saved, with both readings: refusal.ts says it. */
export const tagRead = (now: readonly string[], wrote: readonly string[]): string =>
  `the line's [tag]: ${tagWords(now)} where you wrote ${tagWords(wrote)}`;

/**
 * A table's line against the rendering's: a table style its [ ] named shows in its ⟦table⟧ line, and so does a
 * header row.
 */
export function fixedDiffers(wrote: Fixed, now: Fixed): string | null {
  // A section break reads as written when it starts its next section as its line says, if it says: its [ ] is the
  // set_section's to check, and the rendering writes every page setup word out.
  const a = SECTION_LINE.exec(wrote.raw);
  const b = SECTION_LINE.exec(now.raw);
  if (a !== null && b !== null)
    return a[1] === undefined || a[1].trim() === b[1]?.trim() ? null : "the section break";
  const look = readLook(wrote.meta ?? [], true).look;
  const named = look?.style ?? null;
  // A [header row] its [ ] asked shows in its ⟦table⟧ line once saved, and a [no header row] leaves it out.
  const headed = (raw: string): string =>
    look?.header === true || look?.unheaded === true ? raw.replace(" · header row · ", " · ") : raw;
  const plain = (raw: string): string =>
    named === null ? counted(headed(raw)) : counted(headed(raw)).replace(/ · [^·]*⟧$/u, "⟧");
  return plain(wrote.raw) === plain(now.raw) ? null : "the object line";
}

/**
 * A tag without the sections a header's or footer's line serves, which the file's section properties compute (and the
 * saved lines read as fault).
 */
export const unplaced = (meta: readonly string[]): string[] =>
  meta.filter((m) => !/^sections? \d+(?:, \d+)*$/u.test(m));

/** Where a fault is told: on the line of the change `blame` names, and an agent's new line on itself. */
export function faultAt(
  a: Shown | undefined,
  r: Shown | undefined,
  blame: ((anchor: string) => LineAt | null) | undefined,
): LineAt | null {
  if (blame === undefined || a?.anchor === "new") return a?.at ?? r?.at ?? null;
  const anchor = r?.anchor ?? a?.anchor;
  return anchor === undefined ? null : blame(anchor);
}

/** The anchor each of the agent's lines must have in the rendering: its own, or the next one the core minted. */
export function anchorsFor(
  wrote: readonly Shown[],
  drawn: ReadonlySet<string>,
  fresh: AnchorId[],
): (string | undefined)[] {
  const used = new Set<string>();
  return wrote.map((a) => {
    const own = a.anchor !== "new" && drawn.has(a.anchor) && !used.has(a.anchor);
    if (!own) return fresh.shift();
    used.add(a.anchor);
    return a.anchor;
  });
}

/**
 * The agent's lines and their anchors with header-footer.md's in the order the rendering lays its stories out, headers
 * first: a header or footer the save made goes where its part falls among the stories, wherever its line was typed.
 */
export function inStoryOrder(
  wrote: readonly Shown[],
  expected: readonly (string | undefined)[],
  drawn: readonly Shown[],
): { readonly wrote: Shown[]; readonly expected: (string | undefined)[] } {
  const slots = wrote.flatMap((l, i) => (l.at.file === HEADER_FOOTER_FILE ? [i] : []));
  const at = new Map<string, number>(drawn.map((l, k) => [l.anchor, k]));
  const place = (i: number): number => at.get(expected[i] ?? "") ?? Number.MAX_SAFE_INTEGER;
  const sorted = [...slots].sort((a, b) => place(a) - place(b) || a - b);
  const w = [...wrote];
  const e = [...expected];
  slots.forEach((slot, j) => {
    const from = sorted[j] ?? slot;
    w[slot] = wrote[from] as Shown;
    e[slot] = expected[from];
  });
  return { wrote: w, expected: e };
}

/**
 * A new line's look words that its rendering shows and its line did not write, its style tag and facts aside: a
 * look it took from the line beside it or from its style's lines, such as a cover's centring. A line written
 * [like {anchor}] asked for its look. The note goes to
 * `sink` where the caller collects them.
 */
export function noteTaken(wrote: Shown, now: Shown, sink: FolderNote[] | undefined): void {
  if (wrote.kind !== "block" || now.kind !== "block" || wrote.anchor !== "new") return;
  if (wrote.meta.some((m) => LIKE.test(m))) return;
  const tag = tagOf(now.meta);
  const said = new Set(wrote.meta.map(shownWord));
  const words = now.meta.filter((m) => m !== tag && !FACTS.has(m) && !said.has(m));
  if (words.length > 0) sink?.push({ note: "look_taken", at: now.at, words });
}

/**
 * The style of the line a new line's [like {anchor}] names, which the new line takes (diff/like.ts); null for none.
 * Without it, a new line like a line of another style than its marker's would read back as a tag it never wrote.
 */
export function likeStyle(l: FolderLine, before: FolderBase | null): string | null {
  if (l.kind !== "block" || l.anchor !== "new") return null;
  const id = l.meta.map((m) => LIKE.exec(m)?.[1]).find((x) => x !== undefined);
  const b = id === undefined ? undefined : before?.blocks.get(id as AnchorId)?.block;
  return b !== undefined && "style" in b ? b.style : null;
}

/** The label typed on each line whose words the save took it off, by "file:line", and those the saved line shows. */
export interface TypedLabels {
  readonly labels: ReadonlyMap<string, string>;
  readonly shown: Set<string>;
}

/** Adds the agent's line to `typed.shown` where its saved line shows the label typed on it, which was not dropped. */
export function labelShown(wrote: Shown, now: Shown, typed: TypedLabels | undefined): void {
  const at = `${wrote.at.file}:${wrote.at.line}`;
  if (now.kind === "block" && now.label !== null && typed?.labels.get(at) === now.label)
    typed.shown.add(at);
}
