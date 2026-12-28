// What of a file leads to a bookmark: the codes of its fields, its links to a place in it and its simple fields, each
// with the names in it. A tracked move leaves its paragraph's bookmarks in the old place, which goes as the move is
// accepted, so a REF or PAGEREF field that leads there is written anew, to a copy in the new place (moved-marks.ts). A
// table of contents is built again whole. Nothing else can be led elsewhere as a tracked change: such a paragraph stays.
import { keptWith } from "../kept.ts";
import { attr, fieldName, placesAmong, type Named, type WDoc } from "../wml/index.ts";
import { textContent, TOKEN } from "../xml/index.ts";
import { paraOf } from "../contents/fields.ts";

export interface Pointer {
  /** The run of its field's begin mark, or the element that names the bookmark itself. */
  readonly at: number;
  /** The words of its code, one of which may name a bookmark. */
  readonly names: readonly string[];
  /** A reference a save writes anew, a part of a table of contents, or one that stays as it is. */
  readonly k: "reference" | "contents" | "fixed";
}

const REFERENCES = new Set(["REF", "PAGEREF"]);
/** The elements a reference may stand in up to its paragraph for a save to write it anew. */
const AROUND = new Set(["w:ins", "w:moveTo", "w:hyperlink", "w:smartTag"]);

const wordsOf = (code: string): string[] =>
  code
    .trim()
    .split(/\s+/u)
    .map((w) => w.replace(/^"|"$/gu, ""));

/** Whether element `i` stands in what a pending change takes away. */
export function goes(n: Named, i: number): boolean {
  for (let a = n.t.parent[i] ?? -1; a >= 0; a = n.t.parent[a] ?? -1)
    if (n.name[a] === "w:del" || n.name[a] === "w:moveFrom") return true;
  return false;
}

/** Whether element `el` holds a run no pending change takes away: a link all of whose words are struck leads nowhere. */
function live(n: Named, el: number): boolean {
  for (let i = el + 1; i < (n.t.pair[el] ?? el); i++)
    if (n.name[i] === "w:r" && n.t.kind[i] === TOKEN.start && !goes(n, i)) return true;
  return false;
}

/** Whether the run `r` stands among its paragraph's words, not in a box on the page. */
function inLine(n: Named, r: number): boolean {
  let a = n.t.parent[r] ?? -1;
  while (a >= 0 && AROUND.has(n.name[a] ?? "")) a = n.t.parent[a] ?? -1;
  if (n.name[a] !== "w:p") return false;
  for (; a >= 0; a = n.t.parent[a] ?? -1) if (n.name[a] === "w:txbxContent") return false;
  return true;
}

interface Open {
  readonly at: number;
  code: string;
  shown: boolean;
  /** It holds a field in its code or its result. */
  nests: boolean;
}

/** Everything of a part that may lead to a bookmark, outside what a pending change takes away. */
export function pointersIn(n: Named): Pointer[] {
  const out: Pointer[] = [];
  const open: Open[] = [];
  const closed = (f: Open, end: number): void => {
    const within = open.some((o) => fieldName(o.code) === "TOC");
    const alone = open.length === 0 && !f.nests && REFERENCES.has(fieldName(f.code));
    const plain = alone && inLine(n, f.at) && inLine(n, end) && paraOf(n, f.at) === paraOf(n, end);
    out.push({ at: f.at, names: wordsOf(f.code), k: within ? "contents" : plain ? "reference" : "fixed" });
  };
  for (const i of placesAmong(n, ["w:instrText", "w:hyperlink", "w:fldSimple", "w:fldChar"])) {
    const name = n.name[i];
    const top = open.at(-1);
    if (name === "w:instrText" && top?.shown === false) top.code += textContent(n.t, i);
    const own = name === "w:hyperlink" ? "anchor" : name === "w:fldSimple" ? "instr" : null;
    if (own !== null && live(n, i)) {
      const k = open.some((o) => fieldName(o.code) === "TOC") ? "contents" : "fixed";
      out.push({ at: i, names: wordsOf(attr(n, i, "w", own) ?? ""), k });
    }
    if (name !== "w:fldChar" || goes(n, i)) continue;
    const type = attr(n, i, "w", "fldCharType");
    if (type === "begin") {
      if (top !== undefined) top.nests = true;
      open.push({ at: n.t.parent[i] ?? i, code: "", shown: false, nests: false });
    } else if (type === "separate" && top !== undefined) top.shown = true;
    else if (type === "end" && top !== undefined) {
      open.pop();
      closed(top, n.t.parent[i] ?? i);
    }
  }
  return out;
}

/** Each part of the document once, its stories' names read. */
const partsOf = (wdoc: WDoc): Named[] => [...new Set(wdoc.stories.map((s) => s.named))];

/** The names something of the document leads to, by whether a save can lead it elsewhere. */
export function namesLedTo(wdoc: WDoc): { readonly all: Set<string>; readonly fixed: Set<string> } {
  const pointers = partsOf(wdoc).flatMap(pointersIn);
  const names = (of: readonly Pointer[]): Set<string> => new Set(of.flatMap((p) => p.names));
  return { all: names(pointers), fixed: names(pointers.filter((p) => p.k === "fixed")) };
}

/**
 * The body's paragraphs a tracked move would take a place from that the document leads to: something that no save leads
 * elsewhere leads there, or the bookmark reaches past the paragraph.
 */
export const heldPlaces = (wdoc: WDoc): ReadonlySet<number> => heldBy(wdoc, [], () => heldIn(wdoc));
const heldBy = keptWith<ReadonlySet<number>>();

function heldIn(wdoc: WDoc): ReadonlySet<number> {
  const out = new Set<number>();
  const n = wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return out;
  const led = namesLedTo(wdoc);
  const starts = new Map<string, { readonly para: number; readonly name: string }>();
  for (const i of placesAmong(n, ["w:bookmarkStart", "w:bookmarkEnd"])) {
    const end = n.name[i] === "w:bookmarkEnd";
    const id = attr(n, i, "w", "id") ?? "";
    const para = paraOf(n, i);
    if (!end) {
      const name = attr(n, i, "w", "name") ?? "";
      starts.set(id, { para, name });
      if (led.fixed.has(name)) out.add(para);
      continue;
    }
    const from = starts.get(id);
    if (from !== undefined && from.para !== para && led.all.has(from.name))
      out.add(from.para).add(para);
  }
  return out;
}
