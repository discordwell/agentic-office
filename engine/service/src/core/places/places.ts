// The places of a template's part that a value goes into: content controls and older form fields by the title, tag or
// name their maker gave them, merge fields, and marks typed as words. A place inside another one is that one's words.
import { mergeFieldName } from "../constructs/slots.ts";
import { attr, child, controlProps, fieldName, wVal, type ControlProps, type Named } from "../wml/index.ts";
import { formData, type FormField } from "../wml/form-field.ts";
import { marksIn } from "./marks.ts";
import { around, atomsIn, GAP, paragraphsOf, past, type Atom } from "./words.ts";

interface PlaceBase {
  /** The names it goes by, the one a person sees first. */
  readonly names: readonly string[];
  /** As it stands: "[Client]"; a field's hint, or "" for one that shows none. */
  readonly mark: string;
  /** The element it begins at. */
  readonly at: number;
  /** The w:tr and the w:p it stands in, the innermost; -1 for none. */
  readonly row: number;
  readonly para: number;
  /** It stands in the copy of a text box that only old programs read. */
  readonly twin: boolean;
}

export type Place =
  | (PlaceBase & { readonly k: "typed"; readonly atoms: readonly Atom[]; readonly from: number; readonly to: number; readonly nameAt: number })
  /** `atoms`: its own, from the begin marker to the end; `simple`: the w:fldSimple, or -1; `inCode`: in another field's code;
   *  `into`: where its words go, the first that it showed, else its begin marker. */
  | (PlaceBase & { readonly k: "merge"; readonly atoms: readonly Atom[]; readonly simple: number; readonly code: string; readonly inCode: boolean; readonly into: Atom | undefined })
  /**
   * A field that is worked out from merge fields, which `names` are; `worked` null where it needs more than their values,
   * or goes on past its paragraph.
   */
  | (PlaceBase & { readonly k: "worked"; readonly atoms: readonly Atom[]; readonly worked: Worked | null; readonly into: Atom })
  | (PlaceBase & { readonly k: "control"; readonly props: ControlProps; readonly section: boolean })
  | (PlaceBase & { readonly k: "older"; readonly atoms: readonly Atom[]; readonly form: FormField | null; readonly box: number });

/** The code of a field that Word works out, an IF or a formula: its words, merge fields by name, and such fields in it. */
export interface Worked {
  readonly parts: readonly ({ readonly text: string } | { readonly name: string; readonly code: string } | Worked)[];
}

const FALLBACK = new Set(["mc:Fallback"]);
const ROW = new Set(["w:tr"]);
const PARA = new Set(["w:p"]);
const BOX = new Set(["w:txbxContent"]);
const CONTROL = new Set(["w:sdt"]);

/** A paragraph's atoms by the fields they are in: one that begins and ends in it, with its code and what it shows. */
type Node = Atom | Field;
interface Field {
  readonly atoms: readonly Atom[];
  readonly code: readonly Node[];
  readonly result: readonly Node[];
}
const isField = (x: Node): x is Field => "atoms" in x;

/** The code of a field by itself, without what the fields in it say. */
const codeOf = (f: Field): string => f.code.flatMap((x) => (isField(x) ? [] : [x.text])).join("");

/** `cut`: the fields in the code of an IF that ends in a later paragraph. */
function nodesOf(atoms: readonly Atom[]): { readonly nodes: Node[]; readonly cut: Field[] } {
  interface Open {
    readonly from: number;
    readonly code: Node[];
    readonly result: Node[];
    shows: boolean;
  }
  const out: Node[] = [];
  const open: Open[] = [];
  const into = (): Node[] => {
    const last = open.at(-1);
    return last === undefined ? out : last.shows ? last.result : last.code;
  };
  atoms.forEach((a, k) => {
    const last = open.at(-1);
    if (a.kind === "begin") open.push({ from: k, code: [], result: [], shows: false });
    else if (last === undefined) out.push(a);
    else if (a.kind === "separate") last.shows = true;
    else if (a.kind === "end") {
      open.pop();
      into().push({ atoms: atoms.slice(last.from, k + 1), code: last.code, result: last.result });
    } else into().push(a);
  });
  // One that ends in a later paragraph, as a list of contents does, is what stands in it here.
  const cut: Field[] = [];
  for (const o of open) {
    const asks = fieldName(o.code.flatMap((x) => (isField(x) ? [] : [x.text])).join("")) === "IF";
    (asks ? cut : out).push(...o.code.filter(isField));
    out.push(...o.result);
  }
  return { nodes: out, cut };
}

const OLDER = new Set(["FORMTEXT", "FORMDROPDOWN", "FORMCHECKBOX"]);

/** What an older form field's begin marker says of it: its name, what it takes, and its w:checkBox or -1. */
function olderAt(n: Named, begin: number): { readonly name: string; readonly form: FormField | null; readonly box: number } {
  const data = child(n, begin, "w:ffData");
  const name = data < 0 ? -1 : child(n, data, "w:name");
  return {
    name: name < 0 ? "" : (wVal(n, name) ?? ""),
    form: formData(n, begin).form ?? null,
    box: data < 0 ? -1 : child(n, data, "w:checkBox"),
  };
}

const wordsOf = (atoms: readonly Atom[]): string => atoms.flatMap((a) => (a.kind === "text" ? [a.text] : [])).join("");
/** The names of the controls that Google Docs puts round what somebody suggested or marked, which is no place. */
const GOOGLES = /^goog_rdk_\d+$/u;
const known = (names: readonly (string | null)[]): string[] => [...new Set(names.flatMap((x) => (x === null || x.trim() === "" || GOOGLES.test(x) ? [] : [x.trim()])))];

/** The hint of a control by itself, "[Client]", names it where its maker did not. */
const hinted = (hint: string): string | null => {
  const [mark] = marksIn(hint);
  return mark?.mark === hint.trim() ? mark.name : null;
};

export function placesToFill(n: Named): Place[] {
  const out: Place[] = [];
  const base = (at: number, para: number) => ({ at, para, row: around(n, at, ROW, BOX), twin: around(n, at, FALLBACK) >= 0 });
  /** The ends of the controls found, whose words are no places of their own. */
  let inside = -1;
  for (let i = 0; i < n.t.count; i++) {
    if (n.name[i] === "w:sdt" && i >= inside) {
      const props = controlProps(n, i);
      const section = props.pr >= 0 && child(n, props.pr, "w15:repeatingSection") >= 0;
      const words = props.content < 0 ? "" : wordsOf(atomsIn(n, props.content));
      const hint = props.placeholder ? words : "";
      const names = known([props.title, props.tag, hinted(hint)]);
      if (names.length === 0 || props.kind === "other" || props.kind === "picture") continue;
      out.push({ k: "control", names, mark: hint, props, section, ...base(i, around(n, i, PARA, BOX)) });
      // A control that shows its hint holds nothing else; one that holds words may hold places among them.
      if (props.placeholder) inside = past(n, i);
    } else if (n.name[i] === "w:fldSimple" && i >= inside) {
      const code = attr(n, i, "w", "instr") ?? "";
      const name = mergeFieldName(code);
      if (name === null) continue;
      const atoms = atomsIn(n, i);
      out.push({ k: "merge", names: [name], mark: wordsOf(atoms), atoms, simple: i, code, inCode: false, into: undefined, ...base(i, around(n, i, PARA, BOX)) });
      inside = past(n, i);
    }
  }
  const taken = out.filter((p) => p.k === "merge" || (p.k === "control" && p.props.placeholder)).map((p) => [p.at, past(n, p.at)] as const);
  const going = goingOn(n);
  for (const p of paragraphsOf(n)) out.push(...inParagraph(n, p, taken, going, base));
  return out.sort((a, b) => a.at - b.at);
}

/** The begin markers in the code of an IF that goes on past its paragraph: nothing there can be filled by itself. */
function goingOn(n: Named): ReadonlySet<number> {
  const out = new Set<number>();
  const open: { readonly para: number; code: string; shows: boolean }[] = [];
  for (const para of paragraphsOf(n))
    for (const a of atomsIn(n, para)) {
      const last = open.at(-1);
      if (a.kind === "begin") {
        if (open.some((f) => f.para !== para && !f.shows && fieldName(f.code) === "IF")) out.add(a.el);
        open.push({ para, code: "", shows: false });
      } else if (last === undefined) continue;
      else if (a.kind === "code" && !last.shows) last.code += a.text;
      else if (a.kind === "separate") last.shows = true;
      else if (a.kind === "end") open.pop();
    }
  return out;
}

const GAP_ATOM: Atom = { kind: "gap", el: -1, run: -1, text: GAP };

type Base = (at: number) => Omit<PlaceBase, "names" | "mark">;

function inParagraph(n: Named, para: number, taken: readonly (readonly [number, number])[], going: ReadonlySet<number>, baseOf: (at: number, para: number) => ReturnType<Base>): Place[] {
  const atoms = atomsIn(n, para).filter((a) => !taken.some(([from, to]) => a.el > from && a.el < to));
  if (atoms.length === 0) return [];
  const base: Base = (at) => baseOf(at, para);
  const out: Place[] = [];
  /** What the paragraph shows, an object in the place of all that is no word. */
  const shown: Atom[] = [];
  let last = -1;
  const walk = (nodes: readonly Node[], inCode: boolean): void => {
    for (const x of nodes) {
      if (!isField(x)) {
        // A place of its own stood between the two: no mark goes on over it.
        if (!inCode && taken.some(([from]) => from > last && from < x.el)) shown.push(GAP_ATOM);
        if (!inCode) shown.push(x);
        last = x.el;
        continue;
      }
      const begin = x.atoms[0];
      if (begin !== undefined && going.has(begin.el)) {
        for (const name of mergeNames([x])) out.push({ k: "worked", names: [name], mark: `«${name}»`, atoms: x.atoms, worked: null, into: begin, ...base(begin.el) });
        continue;
      }
      const own = fieldPlace(n, x, inCode, base);
      if (own !== null) out.push(own);
      else {
        walk(x.code, true);
        walk(x.result, inCode);
      }
      if (!inCode) shown.push(GAP_ATOM);
    }
  };
  const { nodes, cut } = nodesOf(atoms);
  walk(nodes, false);
  for (const x of cut) for (const name of mergeNames([x])) out.push({ k: "worked", names: [name], mark: `«${name}»`, atoms: x.atoms, worked: null, into: x.atoms[0] as Atom, ...base(x.atoms[0]?.el ?? -1) });
  let at = 0;
  const starts = shown.map((a) => (at += a.text.length) - a.text.length);
  const text = shown.map((a) => a.text).join("");
  for (const m of marksIn(text)) {
    const own = shown.flatMap((a, k) => ((starts[k] ?? 0) < m.to && (starts[k] ?? 0) + a.text.length > m.from ? [k] : []));
    const letters = own.flatMap((k) => shown[k] ?? []);
    const [first] = own;
    // Brackets round a control are words: what is between them is the control's.
    if (first === undefined || new Set(letters.map((a) => around(n, a.el, CONTROL, PARA))).size > 1) continue;
    const zero = starts[first] ?? 0;
    out.push({ k: "typed", names: [m.name], mark: m.mark, atoms: letters, from: m.from - zero, to: m.to - zero, nameAt: m.nameAt - zero, ...base(letters[0]?.el ?? -1) });
  }
  return out;
}

const textsOf = (nodes: readonly Node[]): Atom[] => nodes.flatMap((x) => (isField(x) ? textsOf(x.result) : x.kind === "text" ? [x] : []));
const isMerge = (f: Field): boolean => mergeFieldName(codeOf(f)) !== null;
const isWorked = (f: Field): boolean => fieldName(codeOf(f)) === "IF" || /^\s*=/u.test(codeOf(f));
/** Whether a merge field stands in this code, at any depth; and whether nothing else does that only Word works out. */
const holdsMerge = (nodes: readonly Node[]): boolean => nodes.some((x) => isField(x) && (isMerge(x) || holdsMerge(x.code)));
const isKnown = (nodes: readonly Node[]): boolean => nodes.every((x) => !isField(x) || isMerge(x) || (isWorked(x) && isKnown(x.code)));

function workedOf(f: Field): Worked {
  return { parts: f.code.map((x) => (!isField(x) ? { text: x.text } : isMerge(x) ? { name: mergeFieldName(codeOf(x)) ?? "", code: codeOf(x) } : workedOf(x))) };
}

function fieldPlace(n: Named, f: Field, inCode: boolean, base: Base): Place | null {
  const [begin] = f.atoms;
  const code = codeOf(f);
  if (begin === undefined) return null;
  const merge = mergeFieldName(code);
  const into = textsOf(f.result)[0] ?? begin;
  if (merge !== null) return { k: "merge", names: [merge], mark: wordsOf(f.atoms), atoms: f.atoms, simple: -1, code, inCode, into, ...base(begin.el) };
  if (isWorked(f) && holdsMerge(f.code)) {
    const names = known(mergeNames(f.code));
    return { k: "worked", names, mark: wordsOf(f.atoms), atoms: f.atoms, worked: isKnown(f.code) && !inCode ? workedOf(f) : null, into, ...base(begin.el) };
  }
  if (!OLDER.has(fieldName(code))) return null;
  const { name, form, box } = olderAt(n, begin.el);
  return name === "" ? null : { k: "older", names: [name], mark: wordsOf(f.atoms), atoms: f.atoms, form, box, ...base(begin.el) };
}

const mergeNames = (nodes: readonly Node[]): string[] =>
  nodes.flatMap((x) => {
    if (!isField(x)) return [];
    const name = mergeFieldName(codeOf(x));
    return name === null ? mergeNames(x.code) : [name];
  });
