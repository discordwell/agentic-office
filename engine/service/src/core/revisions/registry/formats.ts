// A document's tracked format changes as a reviewer reads and counts them, each with every element that records it, so
// that one decision settles it: runs one after another whose format one author changed at one time; a paragraph's
// properties with its numbering's; a table's with its rows', cells' and column widths' (ECMA-376 Part 1 17.13.5.34 to
// .38, Word writes one change so); of a table whose own properties did not change, a row's with its cells'; a
// paragraph mark's and a section's each on its own.
import type { RevisionKind } from "@agentic-office/contracts";
import type { PartName, RevisionKey, StoryScope } from "@agentic-office/types";
import { children, type Named, type WDoc } from "../../wml/index.ts";
import { TOKEN } from "../../xml/index.ts";
import { changeHead } from "../read/halves.ts";
import { revisionsIn } from "./registry.ts";
import type { Found } from "./walk.ts";

export interface FormatChange {
  readonly story: StoryScope;
  readonly part: PartName;
  readonly kind: RevisionKind;
  readonly author: string;
  readonly date: string;
  /** The elements that record it, first to last. */
  readonly elements: readonly Found[];
}

const FORMATS: ReadonlySet<RevisionKind> = new Set([
  "format",
  "paragraph_format",
  "numbering",
  "table_format",
  "row_format",
  "cell_format",
  "grid_format",
  "section_format",
]);
const RUNS: ReadonlySet<string> = new Set(["w:r", "m:r"]);
const SHOWS: ReadonlySet<string> = new Set([
  "w:t",
  "w:delText",
  "w:drawing",
  "w:pict",
  "w:object",
  "w:sym",
  "m:t",
  "mc:AlternateContent",
]);
/** Whether a run shows words, a picture, an object or a symbol: no comment's or note's reference. */
export const showsWords = (n: Named, run: number): boolean =>
  children(n, run).some((c) => SHOWS.has(n.name[c] ?? ""));

/** The nearest element named so around `el`, or -1. */
function around(n: Named, el: number, name: string): number {
  let at = n.t.parent[el] ?? -1;
  while (at >= 0 && n.name[at] !== name) at = n.t.parent[at] ?? -1;
  return at;
}

const stampOf = (f: Found): string => `${f.author}\u0000${f.date}`;

/** Each changed run's place among the stretches of runs one after another that one author changed at one time. */
function stretches(n: Named, changed: ReadonlyMap<number, Found>): Map<number, number> {
  const out = new Map<number, number>();
  if (changed.size === 0) return out;
  const last = new Map<number, { readonly stamp: string | null; readonly k: number }>();
  let k = 0;
  for (let el = 0; el < n.t.count; el++) {
    if (n.t.kind[el] !== TOKEN.start) continue;
    const name = n.name[el] ?? "";
    if (!RUNS.has(name)) {
      // An equation is read as a whole of its own, so it ends the stretch before it.
      if (name === "m:oMath") last.delete(around(n, el, "w:p"));
      continue;
    }
    const f = changed.get(el);
    if (f === undefined && !showsWords(n, el)) continue;
    const para = around(n, el, "w:p");
    const before = last.get(para);
    const stamp = f === undefined ? null : stampOf(f);
    if (stamp !== null && before?.stamp === stamp) {
      out.set(el, before.k);
      continue;
    }
    last.set(para, { stamp, k: ++k });
    if (stamp !== null) out.set(el, k);
  }
  return out;
}

/** The run whose properties a w:rPrChange is in, or -1: a paragraph mark's, or an equation's control's. */
function runOf(n: Named, f: Found): number {
  const host = n.t.parent[n.t.parent[f.el] ?? -1] ?? -1;
  return f.name === "w:rPrChange" && RUNS.has(n.name[host] ?? "") ? host : -1;
}

/** What names the change each element is part of. */
function groupKeys(n: Named, found: readonly Found[]): (f: Found) => string {
  const runs = new Map<number, Found>();
  for (const f of found) {
    const run = runOf(n, f);
    if (run >= 0) runs.set(run, f);
  }
  const stretch = stretches(n, runs);
  const keyOf = (f: Found): string => {
    const run = runOf(n, f);
    if (run >= 0) return `run ${stretch.get(run) ?? f.el}`;
    if (f.kind === "paragraph_format" || f.kind === "numbering")
      return `paragraph ${around(n, f.el, "w:pPr")} ${stampOf(f)}`;
    const head = changeHead(n, f.el);
    if (head !== f.el) return `element ${head}`;
    return f.kind === "row_format" || f.kind === "cell_format"
      ? `row ${around(n, f.el, "w:tr")} ${stampOf(f)}`
      : `element ${f.el}`;
  };
  // The grid's change names no author (CT_TblGridChange), so it goes with the first other change of its table.
  const byTable = new Map<number, string>();
  for (const f of found) {
    const tbl = around(n, f.el, "w:tbl");
    if (["table_format", "row_format", "cell_format"].includes(f.kind) && !byTable.has(tbl))
      byTable.set(tbl, keyOf(f));
  }
  return (f) =>
    f.kind === "grid_format" ? (byTable.get(around(n, f.el, "w:tbl")) ?? keyOf(f)) : keyOf(f);
}

/** Every tracked format change of the document, story by story, in order. */
export function formatChanges(wdoc: WDoc): FormatChange[] {
  const { entries, named } = revisionsIn(wdoc);
  const byPart = new Map<PartName, { readonly story: StoryScope; readonly found: Found[] }>();
  for (const e of entries) {
    const at = byPart.get(e.part) ?? { story: e.story, found: [] };
    at.found.push(...e.elements.filter((f) => FORMATS.has(f.kind) && !f.again));
    byPart.set(e.part, at);
  }
  return [...byPart].flatMap(([part, { story, found }]) => {
    const n = named.get(part);
    if (n === undefined || found.length === 0) return [];
    const keyOf = groupKeys(n, found);
    const groups = new Map<string, Found[]>();
    for (const f of found.sort((a, b) => a.el - b.el))
      groups.set(keyOf(f), [...(groups.get(keyOf(f)) ?? []), f]);
    return [...groups.values()].map((elements) => {
      // Told by the element that says most of it: not the grid's, which names no author, nor a numbering's mark.
      const f =
        elements.find((x) => x.kind !== "grid_format" && x.kind !== "numbering") ?? (elements[0] as Found);
      return { story, part, kind: f.kind, author: f.author, date: f.date, elements };
    });
  });
}

/** The keys of a change's elements, the one its line is known by first. */
export const formatKeys = (c: FormatChange): RevisionKey[] => {
  const head = c.elements.find((f) => f.kind === c.kind);
  return [...new Set([head, ...c.elements].flatMap((f) => (f === undefined ? [] : [`rev:${f.id}` as RevisionKey])))];
};
