// Every pending change on the line it stands under. The projection lists the insertions, deletions and moves of the
// text it shows; the format changes, and what is pending inside a text box, go here on the block they change: a
// paragraph, a table or its row, a section break's line, an object's. The last section's stand at the body's end.
import type { PendingChange, ProjectedBlock } from "@agentic-office/contracts";
import type { AnchorId, PartName, RevisionKey } from "@agentic-office/types";
import {
  child,
  formatChanges,
  formatKeys,
  moveParts,
  revisionsIn,
  revisionText,
  wVal,
  type FormatChange,
  type Named,
  type ViewBlock,
  type ViewSource,
  type WDoc,
} from "../../../core/index.ts";
import { joined, keptByRun } from "../../../core/kept.ts";
import { changedWords, type Changed } from "./changed.ts";
import { sectionChanged, tableChanged } from "./change-setup.ts";
import { numberingChanged, paragraphChanged, runChanged } from "./change-words.ts";

/** A story's blocks as the folder shows them, with the element each shows. */
export interface ShownStory {
  readonly part: PartName;
  readonly named: Named;
  readonly blocks: readonly ProjectedBlock[];
  /** The core's own view of the same blocks. */
  readonly shown: readonly ViewBlock[];
}
export interface EveryChange {
  /** What each block lists beside its own, in the file's order. */
  readonly more: ReadonlyMap<AnchorId, readonly PendingChange[]>;
  /** The last section's. */
  readonly end: readonly PendingChange[];
}

/** The elements that name a block: an object's or a section's own before its paragraph's, which its text may show. */
function tokensOf(s: ViewSource): readonly number[] {
  switch (s.k) {
    case "p":
      return [s.para.at];
    case "tbl":
      return [s.table.at];
    case "row":
      return [s.row.at];
    case "sdt":
      return [s.sdt.at];
    case "object":
      return [s.piece.el];
    case "sect":
      return [s.para.sect];
  }
}

type Tokens = ReadonlyMap<number, AnchorId>;
const elementsBy = keptByRun<Tokens>();
const parasBy = keptByRun<Tokens>();

/** The block that shows element `el` of a story: the nearest around it, else the one before; null at the body's end. */
function placer({ blocks, shown, named }: ShownStory): (el: number) => AnchorId | null {
  const mapped = (by: typeof elementsBy, of: (s: ViewSource) => readonly number[]): readonly Tokens[] => [
    ...by(shown, [blocks], [], (from, to) => {
      const out = new Map<number, AnchorId>();
      blocks.slice(from, to).forEach((b, k) => {
        const source = shown[from + k]?.source;
        for (const t of source === undefined ? [] : of(source)) if (!out.has(t)) out.set(t, b.anchor);
      });
      return out;
    }),
  ];
  const own = joined(mapped(elementsBy, tokensOf));
  const around = mapped(parasBy, (s) => (s.k === "object" || s.k === "sect" ? [s.para.at] : [])).filter((m) => m.size > 0);
  const at = (el: number): AnchorId | undefined => own.get(el) ?? around.find((m) => m.has(el))?.get(el);
  let order: number[] | null = null;
  const { name, t } = named;
  return (el) => {
    for (let a = el; a >= 0; a = t.parent[a] ?? -1) {
      const hit = at(a);
      if (hit !== undefined) return hit;
      if (name[a] === "w:sectPr" && name[t.parent[a] ?? -1] === "w:body") return null;
    }
    order ??= [...own.keys(), ...around.flatMap((m) => [...m.keys()])].sort((a, b) => a - b);
    const before = order.findLast((k) => k < el) ?? order[0];
    return before === undefined ? null : (at(before) ?? null);
  };
}
const keysBy = keptByRun<readonly RevisionKey[]>();

const LONG = 60;
/** The words a change is on, a long stretch by its two ends. */
function quoted(text: string): string {
  if (text.length <= LONG) return text;
  return `${text.slice(0, LONG / 2).trim()} … ${text.slice(-LONG / 3).trim()}`;
}

function around(n: Named, el: number, name: string): number {
  let at = el;
  while (at >= 0 && n.name[at] !== name) at = n.t.parent[at] ?? -1;
  return at;
}

/** Runs' words as they read once decided: those a pending deletion takes left out, unless it takes them all. */
function wordsRead(runs: readonly { readonly text: string; readonly struck: boolean }[]): string {
  const stay = runs.filter((r) => !r.struck);
  return quoted((stay.length > 0 ? stay : runs).map((r) => r.text).join(""));
}

/** What a stretch of runs' change changes, each turn that is not all the runs' with the words it is on. */
function runsWords(wdoc: WDoc, n: Named, elements: readonly number[]): Pick<PendingChange, "text" | "what"> {
  const pStyle = child(n, child(n, around(n, elements[0] ?? -1, "w:p"), "w:pPr"), "w:pStyle");
  const style = (pStyle < 0 ? undefined : wVal(n, pStyle)) ?? wdoc.sheet.defaultParagraph;
  const runs = elements.map((el) => {
    const text = revisionText(n, n.t.parent[n.t.parent[el] ?? -1] ?? -1);
    const struck = around(n, el, "w:del") >= 0 || around(n, el, "w:moveFrom") >= 0;
    return { text, struck, changed: runChanged(wdoc.sheet, n, el, style, text) };
  });
  const mark = n.name[n.t.parent[n.t.parent[elements[0] ?? -1] ?? -1] ?? -1] === "w:pPr";
  const onPart = (of: (c: Changed) => readonly string[]): string[] =>
    [...new Set(runs.flatMap((r) => of(r.changed)))].map((t) => {
      const on = runs.filter((r) => of(r.changed).includes(t));
      return on.length === runs.length ? t : `${t} on "${wordsRead(on)}"`;
    });
  const what = changedWords({ turns: onPart((c) => c.turns), names: onPart((c) => c.names) });
  return {
    text: wordsRead(runs),
    what: mark ? `the paragraph's mark · ${what}` : what,
  };
}

/** A format change's words: those it is on, for runs and for cells, and what it changes. */
function wordsOf(wdoc: WDoc, n: Named, c: FormatChange): Pick<PendingChange, "text" | "what"> {
  const els = c.elements.map((f) => f.el);
  const first = els[0] ?? -1;
  switch (c.kind) {
    case "format":
      return runsWords(wdoc, n, els);
    case "paragraph_format":
      return {
        text: "",
        what: changedWords(
          paragraphChanged(wdoc.sheet, n, c.elements.find((f) => f.kind === c.kind)?.el ?? first),
        ),
      };
    case "numbering":
      return { text: "", what: changedWords(numberingChanged(n, first)) };
    case "section_format":
      return { text: "", what: changedWords(sectionChanged(n, first)) };
    default: {
      const cells = c.kind === "cell_format" ? els.map((el) => around(n, el, "w:tc")) : [];
      return {
        text: quoted(cells.map((tc) => revisionText(n, tc)).join(" | ")),
        what: changedWords(tableChanged(wdoc.sheet, n, els)),
      };
    }
  }
}

/** Every change the blocks of `stories` do not list themselves; `viewer`: whose changes are the reader's own. */
export function everyChange(
  stories: readonly ShownStory[],
  wdoc: WDoc,
  viewer: string,
): EveryChange {
  const more = new Map<AnchorId, PendingChange[]>();
  const end: PendingChange[] = [];
  const listed = new Set<RevisionKey>(moveParts(wdoc).keys());
  for (const { blocks } of stories)
    for (const k of [...keysBy(blocks, [], [], (from, to) => blocks.slice(from, to).flatMap(ownChanges).flatMap((p) => [p.key, ...(p.parts ?? [])]))].flat()) listed.add(k);
  const places = new Map(stories.map((s) => [s.part, placer(s)] as const));
  const put = (part: PartName, el: number, p: PendingChange): void => {
    const place = places.get(part);
    if (place === undefined) return;
    const anchor = place(el);
    if (anchor === null) end.push(p);
    else more.set(anchor, [...(more.get(anchor) ?? []), p]);
  };
  const base = (c: { readonly author: string; readonly date: string }) => ({
    author: c.author,
    date: c.date,
    yours: c.author === viewer,
  });
  const all: { readonly part: PartName; readonly el: number; readonly p: PendingChange }[] = [];
  const named = new Map(stories.map((s) => [s.part, s.named] as const));
  for (const c of formatChanges(wdoc)) {
    const [key, ...parts] = formatKeys(c);
    const n = named.get(c.part);
    if (n === undefined || key === undefined || listed.has(key)) continue;
    const change = { key, kind: c.kind, ...base(c), ...wordsOf(wdoc, n, c) };
    all.push({
      part: c.part,
      el: c.elements[0]?.el ?? -1,
      p: parts.length === 0 ? change : { ...change, parts },
    });
    for (const k of [key, ...parts]) listed.add(k);
  }
  for (const e of revisionsIn(wdoc).entries) {
    if ([e.key, ...e.also].some((k) => listed.has(k))) continue;
    const { key, kind, text } = e;
    all.push({ part: e.part, el: e.elements[0]?.el ?? -1, p: { key, kind, ...base(e), text } });
  }
  for (const { part, el, p } of all.sort((a, b) => a.el - b.el)) put(part, el, p);
  return { more, end };
}

/** The changes a block of the projection lists: a text block's, a row's with those of the rows left out after it. */
export function ownChanges(b: ProjectedBlock): readonly PendingChange[] {
  if ("text" in b) return b.pending;
  if (b.kind === "cell") return [];
  if (b.kind !== "row") return b.pending ?? [];
  const cells = b.grid.flatMap((c) => (c.pending === null ? [] : [c.pending]));
  return [...b.pending, ...(b.after ?? []), ...cells];
}
