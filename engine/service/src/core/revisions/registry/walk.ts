// One pass over a story's part for its revision elements: each with its id, kind, author, date and text, the run-level
// revision it nests in, the move range it lies in, and the shape problems found on the way. Nothing is thrown: a shape
// the core will not decide is recorded on the element.
import type { RevisionKind, RevisionShape } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { attr, placesAmong, placesOf, text, type Named } from "../../wml/names.ts";
import { TOKEN } from "../../xml/index.ts";
import { changeHead, repeats } from "../read/halves.ts";
import {
  AUTHORLESS,
  CUSTOM_XML_MOVE_RANGES,
  kindOf,
  MOVE_RANGES,
  MOVES,
  placementOf,
  REVISION_ELEMENTS,
  RUN_LEVEL,
  type Placement,
} from "./classify.ts";

/** A revision element as found in one part. */
export interface Found {
  readonly part: PartName;
  /** Token index of the element. */
  readonly el: number;
  readonly name: string;
  /** w:id as written; "" when missing. */
  readonly id: string;
  /**
   * The w:id that names its change: its own, the first half's of a revision split in two, or a row's or cell's
   * property change's table's (read/halves.ts).
   */
  readonly change: string;
  /** It repeats a change of the form that is read of what the file holds in two (read/halves.ts repeats). */
  readonly again: boolean;
  readonly kind: RevisionKind;
  readonly placement: Placement;
  readonly author: string;
  readonly date: string;
  /** Token index of the run-level revision it nests in, or -1. */
  readonly within: number;
  /** Token index of the paragraph that holds it, or -1. */
  readonly para: number;
  /** For a move half: the w:name of the range it lies in, or null when it lies in none. */
  readonly moveName: string | null;
  readonly text: string;
  shape: RevisionShape | null;
}

/** A problem found at a token, not on a revision: a custom XML move range. */
export interface PartProblem {
  readonly part: PartName;
  readonly at: number;
  readonly shape: RevisionShape;
}

/** A math run's text is m:t, deleted or not (wml/math.ts). */
const TEXT = new Set(["w:t", "w:delText", "m:t"]);
const NUMERIC = /^-?\d+$/u;

/** What a revision inserts or removes, as match text: its text, ⇥ for a tab and ↵ for a line break. */
export function revisionText(n: Named, el: number): string {
  const t = n.t;
  if (t.kind[el] !== TOKEN.start) return "";
  const out: string[] = [];
  for (let i = el + 1; i < (t.pair[el] ?? el); i++) {
    const name = n.name[i] ?? "";
    if (TEXT.has(name) && t.kind[i] === TOKEN.start) out.push(text(n, i));
    else if (name === "w:tab" && n.name[t.parent[i] ?? -1] === "w:r") out.push("⇥");
    else if (name === "w:br" && (attr(n, i, "w", "type") ?? "textWrapping") === "textWrapping")
      out.push("↵");
  }
  return out.join("");
}

/** By token, the field in whose result each text of a paragraph stands: its begin mark, or its w:fldSimple. */
function shownBy(n: Named, para: number): Map<number, number> {
  const out = new Map<number, number>();
  const open: { readonly at: number; shows: boolean }[] = [];
  for (let i = para + 1; i < (n.t.pair[para] ?? para); i++) {
    if (n.name[i] === "w:fldChar") {
      const type = attr(n, i, "w", "fldCharType");
      const last = open.at(-1);
      if (type === "begin") open.push({ at: i, shows: false });
      else if (type === "end") open.pop();
      else if (last !== undefined) last.shows = true;
    }
    if (!TEXT.has(n.name[i] ?? "") || n.t.kind[i] !== TOKEN.start) continue;
    let simple = n.t.parent[i] ?? -1;
    while (simple > para && n.name[simple] !== "w:fldSimple") simple = n.t.parent[simple] ?? -1;
    const field = open.find((f) => f.shows)?.at ?? (simple > para ? simple : undefined);
    if (field !== undefined) out.set(i, field);
  }
  return out;
}

/** The text of a revision as typed: a mark stands for what a field in it shows, which is worked out and may change. */
export function typedText(n: Named, { el, para }: Pick<Found, "el" | "para">): string {
  const shown = shownBy(n, para);
  const out: string[] = [];
  let last: number | undefined;
  for (let i = el + 1; i < (n.t.pair[el] ?? el); i++) {
    if (!TEXT.has(n.name[i] ?? "") || n.t.kind[i] !== TOKEN.start) continue;
    const field = shown.get(i);
    if (field === undefined) out.push(text(n, i));
    else if (field !== last) out.push("⟦field⟧");
    last = field;
  }
  return out.join("");
}

function enclosing(n: Named, el: number): number[] {
  const out: number[] = [];
  for (let a = n.t.parent[el] ?? -1; a !== -1; a = n.t.parent[a] ?? -1)
    if (RUN_LEVEL.has(n.name[a] ?? "") && placementOf(n, a).k === "run") out.push(a);
  return out;
}

/** The nesting rule: at most two deep, and the one nesting is a deletion inside an insertion or a move's new place. */
function nestingShape(
  n: Named,
  el: number,
  name: string,
  outer: readonly number[],
): RevisionShape | null {
  if (outer.length === 0) return null;
  if (outer.length >= 2) return "nested_too_deep";
  const up = n.name[outer[0] ?? -1];
  return (up === "w:ins" || up === "w:moveTo") && name === "w:del" ? null : "malformed_markup";
}

function ownShape(
  n: Named,
  el: number,
  name: string,
  p: Placement,
  outer: readonly number[],
): RevisionShape | null {
  const id = (attr(n, el, "w", "id") ?? "").trim();
  if (!NUMERIC.test(id)) return "malformed_markup";
  if (p.k === "misplaced") return "misplaced_revision";
  const author = attr(n, el, "w", "author");
  if (!AUTHORLESS.has(name) && (author === undefined || author.trim() === ""))
    return "revision_without_author";
  return p.k === "run" ? nestingShape(n, el, name, outer) : null;
}

/** A w:t inside a removal, or deleted text outside one, makes the innermost revision around it malformed. */
function textShapes(n: Named, found: ReadonlyMap<number, Found>): void {
  // Moved-from text stays w:t (ECMA-376 17.13.5.22); only a deletion holds w:delText.
  const removed = (i: number): boolean => enclosing(n, i).some((a) => n.name[a] === "w:del");
  const wrong = [
    ...placesAmong(n, ["w:delText", "w:delInstrText"]).filter((i) => !removed(i)),
    ...placesOf(n, "w:del").flatMap((el) => {
      const within: number[] = [];
      for (let i = el + 1; i < (n.t.pair[el] ?? el); i++) if ((n.name[i] === "w:t" || n.name[i] === "w:instrText") && removed(i)) within.push(i);
      return within;
    }),
  ];
  for (const i of wrong) {
    const inner = found.get(enclosing(n, i)[0] ?? -1);
    if (inner !== undefined && inner.shape === null) inner.shape = "malformed_markup";
  }
}

function paragraphOf(n: Named, el: number): number {
  for (let a = n.t.parent[el] ?? -1; a !== -1; a = n.t.parent[a] ?? -1)
    if (n.name[a] === "w:p") return a;
  return -1;
}

interface OpenRange {
  readonly side: "from" | "to";
  readonly id: string;
  readonly name: string;
}

/** The last move range of a side to start or end, and where. */
type LastRange = Map<OpenRange["side"], { readonly at: number; readonly name: string }>;

/** A move range's start opens it and its end closes it; true when the element is one. */
function trackRange(
  n: Named,
  el: number,
  name: string,
  open: OpenRange[],
  last: LastRange,
): boolean {
  const range = MOVE_RANGES.get(name);
  if (range === undefined) return false;
  const id = attr(n, el, "w", "id") ?? "";
  if (range[1] === "start") {
    open.push({ side: range[0], id, name: attr(n, el, "w", "name") ?? "" });
    last.set(range[0], { at: el, name: attr(n, el, "w", "name") ?? "" });
  } else {
    const k = open.findLastIndex((r) => r.side === range[0] && r.id === id);
    if (k >= 0) last.set(range[0], { at: el, name: open[k]?.name ?? "" });
    if (k >= 0) open.splice(k, 1);
  }
  return true;
}

const READ = [...new Set([...MOVE_RANGES.keys(), ...CUSTOM_XML_MOVE_RANGES, ...REVISION_ELEMENTS])];

/** Every revision element of a part, in document order, and the problems found between them. */
export function walkPart(n: Named, part: PartName): { found: Found[]; problems: PartProblem[] } {
  const found = new Map<number, Found>();
  const problems: PartProblem[] = [];
  const open: OpenRange[] = [];
  // A moved paragraph mark stands at its paragraph's end, so it takes the range open there: Word writes the range's
  // start after the w:pPr that holds the mark, and its end after the paragraph. LibreOffice ends the range inside the
  // paragraph, after its words: then the mark takes the range that ended there.
  const marks = new Map<number, number[]>();
  const last: LastRange = new Map();
  /** The end of a property change, which holds the properties as they were: a mark among those is none of the file's now. */
  let former = -1;
  /** Names the marks whose paragraph ends before token `at`. */
  const settle = (at: number): void => {
    for (const end of [...marks.keys()].filter((e) => e < at).sort((a, b) => a - b)) {
      for (const m of marks.get(end) ?? []) {
        const f = found.get(m) as Found;
        const side = f.name === "w:moveFrom" ? "from" : "to";
        const ended = last.get(side);
        const name =
          open.findLast((r) => r.side === side)?.name ??
          (ended !== undefined && ended.at > f.para ? ended.name : null);
        found.set(m, { ...f, moveName: name });
      }
      marks.delete(end);
    }
  };
  for (const el of placesAmong(n, READ)) {
    if (marks.size > 0) settle(el);
    const name = n.name[el] ?? "";
    if (trackRange(n, el, name, open, last)) continue;
    if (CUSTOM_XML_MOVE_RANGES.has(name)) {
      problems.push({ part, at: el, shape: "custom_xml_move_range" });
      continue;
    }
    if (!REVISION_ELEMENTS.has(name) || el < former) continue;
    if (name.endsWith("PrChange")) former = n.t.pair[el] ?? el;
    const placement = placementOf(n, el);
    const outer = enclosing(n, el);
    const side = name === "w:moveFrom" ? "from" : "to";
    const moveName = MOVES.has(name) ? (open.findLast((r) => r.side === side)?.name ?? null) : null;
    const para = paragraphOf(n, el);
    if (MOVES.has(name) && placement.k === "mark" && para >= 0) {
      const end = n.t.pair[para] ?? para;
      marks.set(end, [...(marks.get(end) ?? []), el]);
    }
    found.set(el, {
      part,
      el,
      name,
      id: (attr(n, el, "w", "id") ?? "").trim(),
      change: (attr(n, changeHead(n, el), "w", "id") ?? "").trim(),
      again: repeats(n, el) >= 0,
      kind: kindOf(n, el, placement),
      placement,
      author: attr(n, el, "w", "author") ?? "",
      date: attr(n, el, "w", "date") ?? "",
      within: outer[0] ?? -1,
      para,
      moveName,
      text: placement.k === "run" ? revisionText(n, el) : "",
      shape: ownShape(n, el, name, placement, outer),
    });
  }
  settle(n.t.count);
  textShapes(n, found);
  return { found: [...found.values()], problems };
}
