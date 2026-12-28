// One revision written as several elements, as Word writes it, each with its own w:id (ECMA-376 Part 1 17.13.5.18),
// the first naming the change. A revision split in two: sibling w:ins or w:del elements of one author and date, with
// only comment markers between them, or, for an insertion, only insertions dated after it, since words can be typed
// inside an insertion only once it exists. Halves with nothing between them, or with a deletion or older words
// between, stay apart. A change of a table's own properties: its w:tblPrChange, and a w:trPrChange in each row and a
// w:tcPrChange in each cell of that table of one author and date, which Word counts and decides as one, with a
// w:tblPrExChange of a row's table property exceptions of that author and date. A change in a text box that the file
// holds in two forms, DrawingML and VML (mc:AlternateContent), stands in both. And the marks of a field, a list of
// contents over several paragraphs too: the insertions, or the deletions, of one author and date that hold its begin,
// its code and its end, since some of them alone would leave half a field; those that hold only what it shows stay apart.
import { attr, child, children, otherForm, placesAmong, placesWithin, type Named } from "../../wml/names.ts";
import { TOKEN } from "../../xml/index.ts";

const HALVES = new Set(["w:ins", "w:del"]);
const INSERTIONS = new Set(["w:ins", "w:moveTo"]);
const MARKERS = new Set(["w:commentRangeStart", "w:commentRangeEnd"]);
/** A row's or a cell's property changes, which a change of its table's own properties of one stamp takes in. */
const TABLE_PARTS = new Set(["w:trPrChange", "w:tblPrExChange", "w:tcPrChange"]);

const stampOf = (n: Named, el: number): string =>
  `${attr(n, el, "w", "author") ?? ""}\u0000${attr(n, el, "w", "date") ?? ""}`;

/** A run that holds a comment's reference and nothing else but its properties. */
export function referenceRun(n: Named, el: number): boolean {
  if (n.name[el] !== "w:r") return false;
  const kids = children(n, el).map((c) => n.name[c]);
  return (
    kids.includes("w:commentReference") &&
    kids.every((k) => k === "w:rPr" || k === "w:commentReference")
  );
}

/** True when element `s` may sit between two halves of insertion or deletion `at`. */
function between(n: Named, s: number, at: number): boolean {
  if (MARKERS.has(n.name[s] ?? "") || referenceRun(n, s)) return true;
  if (n.name[at] !== "w:ins" || !INSERTIONS.has(n.name[s] ?? "")) return false;
  const inner = Date.parse(attr(n, s, "w", "date") ?? "");
  const outer = Date.parse(attr(n, at, "w", "date") ?? "");
  return Number.isFinite(inner) && Number.isFinite(outer) && inner > outer;
}

/** The w:tblPrChange of the nearest table around a row's or cell's property change, of its author and date, or -1. */
function tableChange(n: Named, at: number): number {
  let tbl = n.t.parent[at] ?? -1;
  while (tbl >= 0 && n.name[tbl] !== "w:tbl") tbl = n.t.parent[tbl] ?? -1;
  // A table's properties come before its grid and rows (CT_Tbl), so the look ends at its grid, not at its last row.
  for (let c = tbl + 1; tbl >= 0 && c < (n.t.pair[tbl] ?? tbl); c++) {
    const kind = n.t.kind[c];
    if (kind !== TOKEN.start && kind !== TOKEN.empty) continue;
    if (n.name[c] === "w:tblPr") {
      const change = child(n, c, "w:tblPrChange");
      return change >= 0 && stampOf(n, change) === stampOf(n, at) ? change : -1;
    }
    if (n.name[c] === "w:tblGrid" || n.name[c] === "w:tr") return -1;
    if (kind === TOKEN.start) c = n.t.pair[c] ?? c;
  }
  return -1;
}

/** The elements inside `root` that have the name of `at`, in order. */
function alike(n: Named, root: number, at: number): number[] {
  const out: number[] = [];
  for (let el = root + 1; el < (n.t.pair[root] ?? root); el++)
    if (n.name[el] === n.name[at] && n.t.kind[el] !== TOKEN.end) out.push(el);
  return out;
}

/**
 * The revision element that `at`, in a form of an mc:AlternateContent that is passed over, repeats: the one at its
 * place among those of its name in the form that is read, where both forms hold as many and the two are of one author
 * and date. -1 for none.
 */
export function repeats(n: Named, at: number): number {
  for (let form = at; form >= 0; form = n.t.parent[form] ?? -1) {
    if (!otherForm(n, form)) continue;
    const [here, read] = [form, child(n, n.t.parent[form] ?? -1, "mc:Choice")].map((f) => alike(n, f, at));
    const first = here?.length === read?.length ? (read?.[here?.indexOf(at) ?? -1] ?? -1) : -1;
    if (first < 0 || stampOf(n, first) !== stampOf(n, at)) return -1;
    const outer = repeats(n, first);
    return outer < 0 ? first : outer;
  }
  return -1;
}

const heads = new WeakMap<Named, ReadonlyMap<number, number>>();
const FIELD_MARKS = ["w:fldChar", "w:instrText", "w:delInstrText"];
const NONE: ReadonlyMap<number, number> = new Map();

/** By insertion or deletion that holds a mark or the code of a field, the first of those that hold the same field's. */
function fieldHeads(n: Named): ReadonlyMap<number, number> {
  const hit = heads.get(n);
  if (hit !== undefined) return hit;
  const holdsField = placesAmong(n, [...HALVES]).some((el) => FIELD_MARKS.some((name) => placesWithin(n, name, el, n.t.pair[el] ?? el).length > 0));
  if (!holdsField) {
    heads.set(n, NONE);
    return NONE;
  }
  const up = new Map<number, number>();
  const root = (el: number): number => {
    const to = up.get(el) ?? el;
    return to === el ? el : root(to);
  };
  const open: Set<number>[] = [];
  for (const i of placesAmong(n, FIELD_MARKS)) {
    const type = n.name[i] === "w:fldChar" ? attr(n, i, "w", "fldCharType") : null;
    if (type === "begin") open.push(new Set());
    const held = open.at(-1);
    for (let a = n.t.parent[i] ?? -1; a >= 0 && n.name[a] !== "w:p"; a = n.t.parent[a] ?? -1) if (HALVES.has(n.name[a] ?? "")) held?.add(firstHalf(n, a));
    if (type !== "end" || open.pop() === undefined) continue;
    for (const all of Map.groupBy(held ?? [], (el) => `${n.name[el]} ${stampOf(n, el)}`).values()) {
      const first = Math.min(...all.map(root));
      for (const el of all) up.set(root(el), first);
    }
  }
  const out = new Map([...up.keys()].map((el) => [el, root(el)] as const));
  heads.set(n, out);
  return out;
}

/**
 * The element whose w:id names the change revision element `at` is part of: that of the one it repeats, the first
 * half it continues, the first that holds a mark of its field, the table's change a row's or cell's property change is
 * part of, or itself.
 */
export function changeHead(n: Named, at: number): number {
  const repeated = repeats(n, at);
  if (repeated >= 0) return changeHead(n, repeated);
  if (TABLE_PARTS.has(n.name[at] ?? "")) {
    const table = tableChange(n, at);
    return table < 0 ? at : table;
  }
  const first = firstHalf(n, at);
  return fieldHeads(n).get(first) ?? first;
}

/** The first half of the insertion or deletion that `at` continues, or itself. */
export function firstHalf(n: Named, at: number): number {
  const name = n.name[at] ?? "";
  const parent = n.t.parent[at] ?? -1;
  if (!HALVES.has(name) || parent < 0) return at;
  const stamp = stampOf(n, at);
  const siblings = children(n, parent);
  let head = at;
  let gap = false;
  for (let k = siblings.indexOf(at) - 1; k >= 0; k--) {
    const s = siblings[k] ?? -1;
    if (n.name[s] === name && stampOf(n, s) === stamp) {
      if (!gap) break;
      head = s;
      gap = false;
    } else if (between(n, s, at)) gap = true;
    else break;
  }
  return head;
}
