// What one piece of a cut opens and another part of the file closes, or the other way round: a bookmark, a comment's
// words, a moved passage, a field over several paragraphs. The units stay as they are; the missing half goes beside them,
// a mark between two blocks, a field's in a paragraph of its own, so that every program reads the small file whole.
import { markupAt } from "../constructs/xml.ts";
import { attr, type Named } from "../wml/index.ts";
import { elementRange, escapeText, textContent } from "../xml/index.ts";
import { oncePerPart } from "./units.ts";

/** What goes before and after a block of the cut: marks, and the insides of paragraphs of their own. */
export interface Beside {
  readonly marks: string[];
  readonly paragraphs: string[];
}
export interface Around {
  readonly before: Beside;
  readonly after: Beside;
}

const RANGE = /^w:(bookmark|commentRange|moveFromRange|moveToRange|perm|customXml\w+Range)(Start|End)$/u;

/** Each half of a range in the story by its kind and id: where it starts and ends; the first of each. */
const rangesOf = oncePerPart((n): ReadonlyMap<string, { readonly start?: number; readonly end?: number }> => {
  const out = new Map<string, { start?: number; end?: number }>();
  for (let i = 0; i < n.t.count; i++) {
    const m = RANGE.exec(n.name[i] ?? "");
    if (m === null) continue;
    const key = `${m[1]} ${attr(n, i, "w", "id") ?? ""}`;
    const had = out.get(key) ?? {};
    if (m[2] === "Start") had.start ??= i;
    else had.end ??= i;
    out.set(key, had);
  }
  return out;
});

interface Field {
  /** It ends among the paragraphs it begins in, and so runs over those between. */
  runs: boolean;
  readonly begin: number;
  separate: number;
  end: number;
}
/**
 * The fields of the story's own paragraphs, not those of its text boxes, which each hold their own whole. Some programs
 * leave the halves of one in two cells.
 */
const fieldsOf = oncePerPart((n): readonly Readonly<Field>[] => {
  const out: Field[] = [];
  const among = (i: number): number => {
    let at = i;
    while (at >= 0 && n.name[at] !== "w:p") at = n.t.parent[at] ?? -1;
    return n.t.parent[at] ?? -1;
  };
  const open: Field[] = [];
  for (let i = 0; i < n.t.count; i++) {
    if (n.name[i] === "w:txbxContent") i = n.t.pair[i] ?? i;
    if (n.name[i] !== "w:fldChar") continue;
    const type = attr(n, i, "w", "fldCharType");
    if (type === "begin") open.push({ runs: false, begin: i, separate: -1, end: -1 });
    const last = open.at(-1);
    if (last === undefined) continue;
    if (type === "separate" && last.separate < 0) last.separate = i;
    if (type === "end") {
      last.end = i;
      last.runs = among(last.begin) === among(i);
      out.push(last);
      open.pop();
    }
  }
  return out;
});

/**
 * What the blocks of a cut need beside them. `blocks`: their elements in the story, in order; `holds`: whether the cut
 * has a token of the story.
 */
export function looseEnds(n: Named, blocks: readonly number[], holds: (token: number) => boolean): ReadonlyMap<number, Around> {
  const out = new Map<number, Around>();
  const at = (block: number): Around => {
    const had = out.get(block) ?? { before: { marks: [], paragraphs: [] }, after: { marks: [], paragraphs: [] } };
    out.set(block, had);
    return had;
  };
  const end = (el: number): number => n.t.pair[el] ?? el;
  /** The last block that starts before a token, and the first that ends after it. */
  const before = (token: number): number | undefined => blocks.findLast((b) => b < token);
  const after = (token: number): number | undefined => blocks.find((b) => end(b) > token);
  const markup = (i: number): string => {
    const { from, to } = elementRange(n.t, i);
    return n.t.source.slice(from, to);
  };
  for (const { start, end: stop } of rangesOf(n).values()) {
    if (start === undefined || stop === undefined || holds(start) === holds(stop)) continue;
    const beside = holds(start) ? before(stop) : after(start);
    if (beside === undefined) continue;
    if (holds(start)) at(beside).after.marks.push(markup(stop));
    else at(beside).before.marks.push(markup(start));
  }
  for (const f of fieldsOf(n)) {
    if (holds(f.begin) ? holds(f.end) : !f.runs) continue;
    // A field runs on through blocks that hold neither end of it, as a table of contents does through its entries.
    const opens = holds(f.begin) ? undefined : blocks.find((b) => b > f.begin);
    const closes = holds(f.end) ? undefined : (blocks.findLast((b) => end(b) < f.end) ?? (holds(f.begin) ? before(f.begin) : undefined));
    if (!holds(f.begin) && !holds(f.end) && (opens === undefined || closes === undefined || opens > closes)) continue;
    const m = markupAt(n, f.begin);
    const run = (inner: string): string => `<${m.w.el("r")}>${inner}</${m.w.el("r")}>`;
    const char = (type: string): string => run(m.tag("fldChar", [["w:fldCharType", type]], true));
    const shows = f.separate >= 0 && !holds(f.separate);
    if (closes !== undefined) at(closes).after.paragraphs.push(`${holds(f.begin) && shows ? char("separate") : ""}${char("end")}`);
    if (opens === undefined) continue;
    const code: string[] = [];
    for (let i = f.begin; i < (f.separate < 0 ? f.end : f.separate); i++) if (n.name[i] === "w:instrText") code.push(textContent(n.t, i));
    const instr = run(`<${m.w.el("instrText")} xml:space="preserve">${escapeText(code.join(""))}</${m.w.el("instrText")}>`);
    at(opens).before.paragraphs.push(`${char("begin")}${instr}${shows ? char("separate") : ""}`);
  }
  return out;
}
