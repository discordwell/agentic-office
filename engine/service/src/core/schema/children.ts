// Elements where their schema does not take them: behind one that comes after them, one more than there may be, one that
// has no place there, or none where one must stand. Excel and PowerPoint read a sheet, a slide, a layout, a master and a
// theme by the schemas and stop at these, or offer a repair that takes things out; LibreOffice passes over them. Charts
// and a deck's presentation.xml are not looked at, as libraries in wide use write both out of order and the programs open
// them. What another namespace or an extension holds is its own; of a choice between versions the last, which every
// program reads, counts.
import { attribute, attributesOf, isElement, localName, namespaceOf, prefixOf, tagName } from "../xml/access.ts";
import { TOKEN, type XmlTokens } from "../xml/tokenize.ts";
import { BOOK_MODELS } from "./book-models.ts";
import { DRAWN_MODELS } from "./drawn-models.ts";

/** One place in the order of an element's children. */
interface Place {
  readonly names: readonly string[];
  readonly must: boolean;
  readonly many: boolean;
}
interface Model {
  readonly places: readonly Place[];
  /** Each child's place and its type, null where nothing is told of what it holds. */
  readonly at: ReadonlyMap<string, { readonly place: number; readonly type: string | null }>;
}

const SPACES: Readonly<Record<string, string>> = {
  "http://schemas.openxmlformats.org/presentationml/2006/main": "p",
  "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
  "http://schemas.openxmlformats.org/drawingml/2006/chart": "c",
  "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing": "xdr",
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main": "s",
  "http://schemas.openxmlformats.org/markup-compatibility/2006": "mc",
};

/** The type of each element that is a part's root, or stands where any may. */
const ROOTS: Readonly<Record<string, string>> = {
  "p:sld": "p:Slide",
  "p:sldLayout": "p:SlideLayout",
  "p:sldMaster": "p:SlideMaster",
  "p:notes": "p:NotesSlide",
  "p:notesMaster": "p:NotesMaster",
  "a:theme": "a:OfficeStyleSheet",
  "a:tbl": "a:Table",
  "xdr:wsDr": "xdr:Drawing",
  "s:workbook": "s:Workbook",
  "s:worksheet": "s:Worksheet",
  "s:chartsheet": "s:Chartsheet",
  "s:styleSheet": "s:Stylesheet",
  "s:table": "s:Table",
  "s:comments": "s:Comments",
};

/** What a place that takes any element is called in a model. */
const ANY = "*";
/** The prefix this file gives an element's namespace; null for one the schemas are not of. */
export const spaceOf = (t: XmlTokens, i: number): string | null => SPACES[namespaceOf(t, i)] ?? null;

/** The name of a part's root under the prefix this file gives its namespace, "p:sld"; null for one of another. */
export function rootOf(t: XmlTokens): string | null {
  const space = spaceOf(t, t.root);
  return space === null ? null : `${space}:${localName(tagName(t, t.root))}`;
}

const under = (space: string, name: string): string => (name === "any" ? ANY : name.includes(":") ? name : `${space}:${name}`);

function modelOf(space: string, places: readonly string[]): Model {
  const at = new Map<string, { readonly place: number; readonly type: string | null }>();
  const read = places.map((text, place): Place => {
    const [, names = "", must, many] = /^(.*?)(!?)(\*?)$/u.exec(text) ?? [];
    for (const some of names.split("|")) {
      const [list = "", type] = some.split("=");
      for (const name of list.split(",")) at.set(under(space, name), { place, type: type === undefined ? null : under(space, type) });
    }
    return { names: [...at].flatMap(([name, x]) => (x.place === place ? [name] : [])), must: must !== "", many: many !== "" };
  });
  return { places: read, at };
}

let read: ReadonlyMap<string, Model> | null = null;
/** The models by type, read from their lines the first time a part is looked at. */
const models = (): ReadonlyMap<string, Model> =>
  (read ??= new Map(
    `${DRAWN_MODELS}${BOOK_MODELS}`.split("\n").flatMap((line) => {
      const [, space = "", types = "", places = ""] = /^(\w+):(\S+) (.*)$/u.exec(line) ?? [];
      const model = types === "" ? null : modelOf(space, places.split(" "));
      return model === null ? [] : types.split(",").map((t) => [`${space}:${t}`, model] as const);
    }),
  ));

export interface Misplaced {
  /** "<a:solidFill> stands after <a:latin> in <a:rPr>, and belongs before it". */
  readonly detail: string;
  /** Whether something is wrong in the element itself, which stands where it should. */
  readonly inside: boolean;
  /** The token of the element it is of: the one out of place, or the one that lacks a child. */
  readonly at: number;
}

/** An element open as the part is read. */
interface Frame {
  readonly model: Model | null;
  readonly name: string;
  readonly at: number;
  readonly end: number;
  readonly spaces: ReadonlyMap<string, string>;
  /** Children of a choice between versions, whose own places are not looked at. */
  readonly versions: boolean;
  readonly seen: Set<string>;
  last: number;
  lastName: string;
  /** It holds a choice between versions, which may hold what must stand there. */
  chosen: boolean;
}

/** `last`: where the part declares its last namespace; past it none need be looked for. */
function spacesAt(t: XmlTokens, i: number, round: ReadonlyMap<string, string>, last: number): ReadonlyMap<string, string> {
  if ((t.start[i] ?? 0) > last || !t.source.slice(t.nameEnd[i], t.start[i + 1]).includes("xmlns")) return round;
  const own = new Map(round);
  for (const a of attributesOf(t, i)) {
    if (a.name === "xmlns") own.set("", SPACES[a.raw] ?? "");
    else if (a.name.startsWith("xmlns:")) own.set(a.name.slice(6), SPACES[a.raw] ?? "");
  }
  return own;
}

/** Out of place in files of PptxGenJS that PowerPoint opens: a paragraph's settings before each of its runs, and a run's glow after its highlight. */
const PASSED: ReadonlySet<string> = new Set(["a:pPr in a:p", "a:effectLst in a:rPr"]);
/** A child under the part's own prefix where the drawing's belongs, as openpyxl saves the `avLst` of each picture of a workbook. */
const slipped = (key: string, round: string): boolean => /^(?:xdr|c):/u.test(key) && round.startsWith("a:");

const tag = (key: string): string => `<${key.replace(/^s:/u, "")}>`;

/** What is wrong with a child's place, and its type; the frame it stands in takes note of it. */
function placed(f: Frame, key: string): { readonly type: string | null; readonly why: string | null } {
  const { model } = f;
  if (model === null) return { type: null, why: null };
  const found = model.at.get(key);
  if (found === undefined) {
    if (model.at.has(ANY)) return { type: ROOTS[key] ?? null, why: null };
    if (slipped(key, f.name)) return { type: null, why: null };
    return { type: null, why: `${tag(key)} has no place in ${tag(f.name)}` };
  }
  const { place, type } = found;
  if (f.versions || PASSED.has(`${key} in ${f.name}`)) return { type, why: null };
  const twice = f.seen.has(key);
  const [before, was] = [f.last, f.lastName];
  f.seen.add(key);
  if (place < before) return { type, why: model.places[place]?.many !== true && twice ? `${tag(f.name)} holds ${tag(key)} twice` : `${tag(key)} stands after ${tag(was)} in ${tag(f.name)}, and belongs before it` };
  [f.last, f.lastName] = [place, key];
  if (place > before || model.places[place]?.many === true) return { type, why: null };
  return { type, why: twice ? `${tag(f.name)} holds ${tag(key)} twice` : `${tag(f.name)} holds ${tag(was)} and ${tag(key)}, and takes one of them` };
}

/** What a frame lacks once all of it is read. */
function lacking(f: Frame): Misplaced[] {
  if (f.model === null || f.chosen || f.versions) return [];
  return f.model.places.flatMap(({ names, must }) => (must && !names.some((n) => n === ANY || f.seen.has(n)) ? [{ detail: `${tag(f.name)} holds no ${tag(names[0] ?? "")}, and must`, inside: true, at: f.at }] : []));
}

/** The frame of the element `i` in `up`, and what is wrong with its place there. */
function entered(t: XmlTokens, i: number, up: Frame | null, last: number, out: Misplaced[]): Frame {
  const spaces = spacesAt(t, i, up?.spaces ?? new Map(), last);
  const written = tagName(t, i);
  const space = spaces.get(prefixOf(written)) ?? "";
  const key = `${space}:${localName(written)}`;
  const end = t.kind[i] === TOKEN.start ? (t.pair[i] ?? i) : i;
  const frame = (model: Model | null, name: string, versions = false): Frame => ({ model, name, at: i, end, spaces, versions, seen: new Set(), last: -1, lastName: "", chosen: false });
  if (up === null) return frame(models().get(ROOTS[key] ?? "") ?? null, key);
  if (space === "mc") {
    up.chosen = true;
    return frame(up.model, up.name, true);
  }
  if (space === "") return frame(null, key);
  const { type, why } = placed(up, key);
  if (why !== null) out.push({ detail: why, inside: false, at: i });
  return frame(type === null ? null : (models().get(type) ?? null), key);
}

/** Each element of a part that stands where its schema takes none, and each that lacks one it must hold. */
export function misplacedIn(t: XmlTokens): Misplaced[] {
  const out: Misplaced[] = [];
  const open: Frame[] = [];
  const last = t.source.lastIndexOf("xmlns");
  for (let i = 0; i < t.count; i++) {
    if (!isElement(t, i)) continue;
    for (let f = open.at(-1); f !== undefined && i > f.end; f = open.at(-1)) {
      out.push(...lacking(f));
      open.pop();
    }
    const f = entered(t, i, open.at(-1) ?? null, last, out);
    // What nothing is told of is passed over whole.
    if (f.model === null) {
      if (open.length === 0) return [];
      i = f.end;
    } else open.push(f);
  }
  for (const f of open.toReversed()) out.push(...lacking(f));
  return out;
}

/** The name of the shape, the picture or the frame that the element `i` is a part of, as the program lists it; null for none. */
export function pieceRound(t: XmlTokens, i: number): string | null {
  for (let e = i; e !== -1; e = t.parent[e] ?? -1) {
    if (!/^(?:sp|pic|graphicFrame|cxnSp|grpSp)$/u.test(localName(tagName(t, e)))) continue;
    for (let j = e + 1; j < (t.pair[e] ?? e); j++) if (isElement(t, j) && localName(tagName(t, j)) === "cNvPr") return attribute(t, j, "name") ?? null;
  }
  return null;
}
