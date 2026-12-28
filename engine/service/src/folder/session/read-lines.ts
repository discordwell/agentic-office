// Pieces of the read-back's compares (readback.ts), apart for the file's size: a tag that reads otherwise once saved,
// named with both readings; the style a new line's [like {anchor}] gives it; a ⟦table⟧ line against the rendering's;
// where a fault is told and which anchor each line must have; the look words a new line took and did not write; a
// number typed on a line that its saved line shows all the same, or shows otherwise; a turned item's own tag.
import type { InlineToken, RunLook } from "@agentic-office/contracts";
import type {
  FolderBase,
  FolderLine,
  FolderNote,
  FolderProblem,
  LineAt,
} from "@agentic-office/contracts/folder";
import { altAsked, faceWord, shownWord } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import {
  FACTS,
  headerAsked,
  keyOf,
  kindOfLabel,
  LIKE,
  lineText,
  readLook,
  tableTag,
  tagOf,
  withoutWords,
} from "../docx/diff/index.ts";
import { HEADER_FOOTER_FILE, NOTES_FILE } from "../docx/parse/file.ts";
import { SECTION_LINE } from "../docx/parse/line.ts";
import { TABLE_LOOK } from "../docx/parse/table-words.ts";
import { clauseNumber } from "../../core/styles/typed-numbers.ts";
import { problem } from "./problems.ts";

type Fixed = Extract<FolderLine, { kind: "fixed" }>;
type Shown = Exclude<FolderLine, { kind: "attach" }>;

/** A tag's words as a line shows them, "no tag" for none. */
const tagWords = (words: readonly string[]): string =>
  words.length === 0 ? "no tag" : `[${words.join(" · ")}]`;

/** A tag that reads otherwise once saved, with both readings: refusal.ts says it. */
export const tagRead = (now: readonly string[], wrote: readonly string[]): string =>
  `the line's [tag]: ${tagWords(now)} where you wrote ${tagWords(wrote)}`;

/** Whether a table's header row, which its rows decide as they come and go, is not what the agent's line asked. */
function headerMissed(wrote: Fixed, now: Fixed, was: Shown | undefined): boolean {
  const [a, b] = [tableTag(wrote.raw), tableTag(now.raw)];
  const before = was?.kind === "fixed" ? tableTag(was.raw) : null;
  if (a === null || b === null || before === null) return false;
  return headerAsked(before, a, wrote.meta ?? []) !== null && a.header !== b.header;
}

/** An object's line without its words, a list of contents' as that of the control it stands in, which stays when a decision takes the list out. */
const objectOf = (raw: string): string => withoutWords(raw).replace(/^⟦(?:table of contents|block content control(?: "[^"]*")?)/u, "⟦control");

/**
 * An object's line against the rendering's. Of a table's, whose counts, merged cells and header row its rows give, its
 * style is compared, but one its [ ] named, which shows there once saved, and a header row its tag asked. The words an
 * object holds can differ after a save that wrote none of them, as a field's stored result does. `was`: its line in
 * the base.
 */
export function fixedDiffers(wrote: Fixed, now: Fixed, was?: Shown): string | null {
  // A section break reads as written when it starts its next section as its line says, if it says: its [ ] is the
  // set_section's to check, and the rendering writes every page setup word out.
  const a = SECTION_LINE.exec(wrote.raw);
  const b = SECTION_LINE.exec(now.raw);
  if (a !== null && b !== null)
    return a[1] === undefined || a[1].trim() === b[1]?.trim() ? null : "the section break";
  const [tag, shown] = [tableTag(wrote.raw), tableTag(now.raw)];
  if (tag === null || shown === null)
    return objectOf(wrote.raw) === objectOf(now.raw) || altAsked(now.raw, wrote.raw) === null
      ? null
      : "the object line";
  const named = readLook(wrote.meta ?? [], true).look?.style ?? null;
  const same = named !== null || tag.rest.join(" · ") === shown.rest.join(" · ");
  return same && !headerMissed(wrote, now, was) ? null : "the object line";
}

/** Notes a table whose header row went with the save's rows, which its line still shows as the agent left it. */
export function noteHeaderGone(wrote: Shown, now: Shown, sink: FolderNote[] | undefined): void {
  if (wrote.kind !== "fixed" || now.kind !== "fixed") return;
  const [a, b] = [tableTag(wrote.raw), tableTag(now.raw)];
  if (a?.header !== true || b?.header !== false) return;
  if ((wrote.meta ?? []).includes(TABLE_LOOK.noHeader)) return;
  sink?.push({ note: "header_row_gone", at: now.at });
}

/**
 * A tag without the sections and the pages a header's or footer's line serves, which the file's section properties
 * compute (and the saved lines read as fault): a decision on a section's page takes it off its first pages.
 */
export const unplaced = (meta: readonly string[]): string[] =>
  meta.filter((m) => !/^(?:sections? \d+(?:, \d+)*|(?:first-page |even-page )?(?:header|footer)(?:, (?:first-page |even-page )?(?:header|footer))*)$/u.test(m));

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
 * first: a header or footer the save made goes where its part falls among the stories, wherever its line was typed. So
 * do notes.md's: a note stands there as its mark stands among the document's, wherever a table that moved took it.
 */
export function inStoryOrder(
  wrote: readonly Shown[],
  expected: readonly (string | undefined)[],
  drawn: readonly Shown[],
): { readonly wrote: Shown[]; readonly expected: (string | undefined)[] } {
  const at = new Map<string, number>(drawn.map((l, k) => [l.anchor, k]));
  const place = (i: number): number => at.get(expected[i] ?? "") ?? Number.MAX_SAFE_INTEGER;
  const w = [...wrote];
  const e = [...expected];
  for (const file of [HEADER_FOOTER_FILE, NOTES_FILE]) {
    const slots = wrote.flatMap((l, i) => (l.at.file === file ? [i] : []));
    const sorted = [...slots].sort((a, b) => place(a) - place(b) || a - b);
    slots.forEach((slot, j) => {
      const from = sorted[j] ?? slot;
      w[slot] = wrote[from] as Shown;
      e[slot] = expected[from];
    });
  }
  return { wrote: w, expected: e };
}

/**
 * The agent's lines and their anchors with each floating object's line right under its paragraph's (`standsOn`), as
 * the rendering has it: a new line typed between the two is written after the paragraph, which holds the object.
 */
export function withObjects(
  read: { readonly wrote: readonly Shown[]; readonly expected: readonly (string | undefined)[] },
  standsOn: ReadonlyMap<string, string> = new Map(),
): { readonly wrote: Shown[]; readonly expected: (string | undefined)[] } {
  const shown = new Set(read.expected);
  const holder = (a: string | undefined): string | undefined => {
    const on = a === undefined ? undefined : standsOn.get(a);
    return shown.has(on) ? on : undefined;
  };
  const under = new Map<string, number[]>();
  read.expected.forEach((a, i) => {
    const on = holder(a);
    if (on !== undefined) under.set(on, [...(under.get(on) ?? []), i]);
  });
  const order = read.expected.flatMap((a, i) =>
    holder(a) === undefined ? [i, ...(under.get(a ?? "") ?? [])] : [],
  );
  return {
    wrote: order.map((i) => read.wrote[i] as Shown),
    expected: order.map((i) => read.expected[i]),
  };
}

/** The faces a line's own spans write, [words]{Calibri 8 pt · colour 7F7F7F}. */
const spanFaces = (tokens: readonly InlineToken[]): RunLook[] =>
  tokens.flatMap((t) =>
    t.t === "link"
      ? spanFaces(t.children)
      : t.t === "text" || t.t === "tab" || t.t === "atom"
        ? (t.look ?? [])
        : [],
  );

/** Whether a word of a saved line's [ ] is a face a span of its line wrote, which the save shows for the line. */
function inSpan(word: string, spans: readonly RunLook[]): boolean {
  const face: { -readonly [K in keyof RunLook]: RunLook[K] } = {};
  if (!faceWord(word, face)) return false;
  return (Object.keys(face) as (keyof RunLook)[]).some((k) => spans.some((s) => s[k] === face[k]));
}

/** The nearest line the document had, above line `at` of `lines` else below, whose [ ] shows all of `words`. */
function lineLike(
  words: readonly string[],
  had: { readonly lines: readonly Shown[]; readonly at: number; readonly was: ReadonlyMap<string, Shown> },
): LineAt | null {
  const shows = (l: Shown): boolean =>
    l.kind === "block" && had.was.has(l.anchor) && words.every((w) => l.meta.includes(w));
  const near = had.lines.slice(0, had.at).findLast(shows) ?? had.lines.slice(had.at + 1).find(shows);
  return near?.at ?? null;
}

/**
 * A new line's look words that its rendering shows and its line did not write, its style tag and facts aside: a
 * look it took from the line beside it or from its style's lines, such as a cover's centring. A line written
 * [like {anchor}] asked for its look. The note goes to
 * `sink` where the caller collects them.
 */
export function noteTaken(
  wrote: Shown,
  now: Shown,
  sink: FolderNote[] | undefined,
  had: { readonly lines: readonly Shown[]; readonly at: number; readonly was: ReadonlyMap<string, Shown> },
): void {
  if (wrote.kind !== "block" || now.kind !== "block" || wrote.anchor !== "new") return;
  if (wrote.meta.some((m) => LIKE.test(m))) return;
  const tag = tagOf(now.meta);
  const said = new Set(wrote.meta.map(shownWord));
  const spans = spanFaces(wrote.text);
  const words = now.meta.filter(
    (m) => m !== tag && !FACTS.has(m) && !said.has(m) && !inSpan(m, spans),
  );
  if (words.length === 0) return;
  const like = lineLike(words, had);
  sink?.push({
    note: "look_taken",
    at: now.at,
    words,
    wrote: wrote.at,
    ...(like === null ? {} : { like }),
  });
}

/**
 * The style a line with no tag takes: that of the line its [like {anchor}] names (diff/like.ts), else the one its
 * marker gave a line in the folder the agent wrote in, by `plain`; null for none. The save's own lines can give the
 * marker another style, or be like a line of one, and the line would read back as a tag it never wrote.
 */
export function untagged(
  l: FolderLine,
  before: FolderBase | null,
  plain: ReadonlyMap<string, string>,
): string | null {
  if (l.kind !== "block") return null;
  const id = l.meta.map((m) => LIKE.exec(m)?.[1]).find((x) => x !== undefined);
  if (l.anchor !== "new" || id === undefined) return plain.get(keyOf(l)) ?? null;
  const b = before?.blocks.get(id as AnchorId)?.block;
  return b !== undefined && "style" in b ? b.style : null;
}

/** The label typed on each line whose words the save took it off, by "file:line", and the one its saved line shows. */
export interface TypedLabels {
  readonly labels: ReadonlyMap<string, string>;
  readonly now: Map<string, string | null>;
}

/** Sets the label the saved line of the agent's line shows, null for none, where the agent typed one. */
export function labelShown(wrote: Shown, now: Shown, typed: TypedLabels | undefined): void {
  const at = `${wrote.at.file}:${wrote.at.line}`;
  if (now.kind === "block" && typed?.labels.has(at) === true) typed.now.set(at, now.label);
}

/**
 * What a line's [ ] says, without a tag the agent left as the file had it where the save turned the line's item to a
 * list of the other kind and gave it that list's style: List Number for List Bullet (core/ops/item-style.ts).
 */
export function turnedFree(
  wrote: Extract<Shown, { kind: "block" }>,
  now: Extract<Shown, { kind: "block" }>,
  was: Shown | undefined,
): readonly string[] {
  if (was?.kind !== "block") return wrote.meta;
  const [before, after] = [kindOfLabel(was.label), kindOfLabel(now.label)];
  const tag = tagOf(wrote.meta);
  const turned = before !== null && after !== null && before !== after;
  return turned && tag === tagOf(was.meta) ? wrote.meta.filter((m) => m !== tag) : wrote.meta;
}

/**
 * A clause number typed on a line an outline numbered that the saved file numbers otherwise, as a list's level whose
 * form the document keeps, or a new heading's number the save gives: the line, with the number to write.
 */
export function numberDiffers(
  a: Shown,
  r: Shown,
  numbers: ReadonlyMap<string, string> | undefined,
): FolderProblem | null {
  const typed = numbers?.get(`${a.at.file}:${a.at.line}`);
  if (typed === undefined || r.kind !== "block" || r.label === null) return null;
  const [t, s] = [clauseNumber(typed), clauseNumber(r.label)];
  if (t !== null && s !== null && t.prefix === s.prefix && t.parts.join() === s.parts.join())
    return null;
  return problem(
    "not_expressible",
    a.at,
    `${typed} would read ⟨${r.label}⟩ once saved, as the list it joins numbers it there: write ${r.label} in its place.`,
    { wrote: lineText(a) },
  );
}
