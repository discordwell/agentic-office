// A template filled: every place that a value is named for, in the body, the heads, the notes and the text boxes, and the
// rows that a list repeats. Nothing is tracked, as what comes of it is a new file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { tickedField } from "../constructs/write-check.ts";
import { BLANK } from "../constructs/write-older.ts";
import { usualDate } from "../constructs/usual-date.ts";
import { PartPlan } from "../deck-write/parts.ts";
import { fileProperties, mainDocumentPart, partXml, propertyPart, propertySplice, relationshipsOf, relationshipsPartOf, replaceParts, type PartEdit } from "../opc/index.ts";
import { wAt } from "../revisions/write/xml.ts";
import { documentLanguages, readStyles, type StyleSheet } from "../styles/index.ts";
import { child, nameElements, namedPart, related, wVal, type ControlProps, type Named } from "../wml/index.ts";
import { attribute, attributesOf, childElements, decodeAttribute, elementRange, escapeAttribute, spliceXml, textContent, tokenizeXml, type XmlSplice } from "../xml/index.ts";
import { valueProps } from "../constructs/write-fill.ts";
import { bindingKey, bindingOf, boundSplice, type Binding } from "./bound.ts";
import { controlSplices } from "./control.ts";
import { folded, isOpen, marksIn } from "./marks.ts";
import { placesToFill, type Place } from "./places.ts";
import { contentOf, Words } from "./put.ts";
import { asCopy, columnOf, emptied, repeatsIn, type ListAsked, type Unit } from "./repeats.ts";
import { isTick, shownIn, type PlaceValue, type Shown, type Usage } from "./shown.ts";
import { cutsOf, signsIn, signsOf, type Signs } from "./signs.ts";
import { storyParts, type StoryPart } from "./stories.ts";
import { sumsIn } from "./sums.ts";
import { outcomeOf, type Value } from "./worked.ts";
import { around, atomsIn, past } from "./words.ts";

const TABLE = new Set(["w:tbl"]);

export type ListRow = Readonly<Record<string, PlaceValue>>;
export type Values = Readonly<Record<string, PlaceValue | readonly ListRow[]>>;

/** A place by its name, once for all of that name. */
export interface NamedPlace {
  readonly name: string;
  readonly place: "field" | "merge" | "typed";
  readonly mark: string;
  readonly count: number;
}

export type FillOutcome =
  | {
      readonly ok: true;
      readonly doc: OpenDocument;
      readonly filled: readonly (NamedPlace & { readonly shows: string })[];
      readonly open: readonly NamedPlace[];
      readonly unused: readonly string[];
      /** Formulas of tables that a list made longer, which show what they came to in the template. */
      readonly formulas: number;
      /** Forms that merge fields ask for and that ao does not know, as words for a number: "CardText". */
      readonly unmet: readonly string[];
      /** Lists of no rows that no place says by its name or its control where they stand. */
      readonly emptyLists: readonly string[];
      /** It was the main document of a mail merge, whose link to its list went. */
      readonly merged: boolean;
      /** The highlights and colours that only its places had and that went with them. */
      readonly signs: readonly string[];
    }
  /** `value`: the place of the value that does not fit among the names given, from 0. */
  | { readonly ok: false; readonly refused: readonly { readonly value: number; readonly code: string; readonly said: string }[] };

const KIND = { control: "field", older: "field", merge: "merge", worked: "merge", typed: "typed" } as const;
type Merge = Extract<Place, { k: "merge" }>;
type WorkedPlace = Extract<Place, { k: "worked" }>;
const isList = (v: PlaceValue | readonly ListRow[]): v is readonly ListRow[] => Array.isArray(v);

/** Whether a place nobody gave a value for is still to be filled in. */
export function isBare(n: Named, p: Place): boolean {
  if (p.k === "merge" || p.k === "worked") return true;
  if (p.k === "typed") return marksIn(p.mark).some(isOpen);
  if (isTick(p)) return false;
  const words = (p.k === "control" ? atomsIn(n, p.props.content) : p.atoms).flatMap((a) => (a.kind === "text" ? [a.text] : [])).join("");
  return p.k === "control" ? !p.section && (p.props.placeholder || words.trim() === "") : p.form?.k === "text" && words.trim() === "";
}

/** Names with what stands under each, a name that differs in case or spaces found too, the one written alike first. */
class ByName<T> {
  readonly #exact = new Map<string, T>();
  readonly #folded = new Map<string, T>();
  constructor(all: readonly (readonly [string, T])[]) {
    for (const [name, x] of all) {
      this.#exact.set(name, x);
      if (!this.#folded.has(folded(name))) this.#folded.set(folded(name), x);
    }
  }
  get(names: readonly string[]): T | undefined {
    for (const map of [this.#exact, this.#folded])
      for (const name of names) {
        const hit = map.get(map === this.#exact ? name : folded(name));
        if (hit !== undefined) return hit;
      }
    return undefined;
  }
}

interface Given {
  readonly key: number;
  readonly value: PlaceValue | readonly ListRow[];
  /** What is said of a value that no place takes: "Client", or "Boats.Fee" for a column. */
  readonly said: string;
}

class Filler {
  readonly filled = new Map<string, { name: string; place: NamedPlace["place"]; mark: string; count: number; shows: string }>();
  readonly open = new Map<string, { name: string; place: NamedPlace["place"]; mark: string; count: number }>();
  readonly used = new Set<string>();
  readonly refused: { value: number; code: string; said: string }[] = [];
  /** The data that controls show, each with the value it has now. */
  readonly bound = new Map<string, { readonly binding: Binding; readonly given: Given; text: string }>();
  readonly went = new Set<string>();
  readonly unmet = new Set<string>();
  readonly #doc: OpenDocument;
  readonly #use: Usage;
  readonly #signs: Signs;
  readonly #sheet: StyleSheet;

  constructor(doc: OpenDocument, use: Usage, signs: Signs) {
    this.#doc = doc;
    this.#use = use;
    this.#signs = signs;
    this.#sheet = readStyles(namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), "styles")));
  }

  /** The splices that fill these places of a part, each with what `given` has for it; `copy`: in a row that a list repeats. */
  write(n: Named, places: readonly Place[], given: (p: Place) => Given | undefined, copy = false): XmlSplice[] {
    const words = new Words(n);
    const out: XmlSplice[] = [];
    let covered = -1;
    for (const p of places) {
      if (p.at < covered) continue;
      if (p.k === "worked") {
        this.#work(p, given, words);
        continue;
      }
      const g = given(p);
      const shown = g === undefined ? undefined : this.#shown(p, g);
      const splices = g === undefined || shown === undefined ? null : this.#put(n, p, shown, words);
      if (g === undefined || shown === undefined || splices === null) {
        if (g !== undefined && shown !== undefined) this.#refuse(g, "no_words", `"${p.names[0]}" holds a table or rows of one, and no words can stand in their place.`);
        if (g === undefined && !p.twin && isBare(n, p)) this.#count(this.open, p);
        // What a mark that stays open is told by stays too, where it shares its run with one that is filled.
        for (const c of cutsOf(p)) words.keep(c.run);
        continue;
      }
      out.push(...splices);
      if (p.k === "control") covered = past(n, p.at);
      this.used.add(g.said);
      if (!p.twin) this.#count(this.filled, p, isTick(p) ? (shown.text === "1" ? "☒" : "☐") : shown.text);
      if (shown.unmet !== undefined) this.unmet.add(shown.unmet);
      if (!copy) out.push(...this.#dataOf(n, p, g, shown));
    }
    return [...out, ...words.splices()];
  }

  /** A field that is worked out from merge fields is, once each of them has a value; else all of it stays open. */
  #work(p: WorkedPlace, given: (p: Place) => Given | undefined, words: Words): void {
    const { worked, ...place } = p;
    const asked = p.names.map((name): Merge => ({ ...place, k: "merge", names: [name], mark: `«${name}»`, simple: -1, code: `MERGEFIELD "${name}"`, inCode: true }));
    const all = asked.map((m) => {
      const g = given(m);
      return { m, g, shown: g === undefined ? undefined : this.#shown(m, g) };
    });
    const values = new Map(all.flatMap(({ m, g, shown }) => (g === undefined || shown === undefined || isList(g.value) ? [] : [[m.names[0], g.value] as const])));
    const valueOf = (name: string, code: string): Value => {
      const value = values.get(name) ?? null;
      const read = shownIn({ ...place, k: "merge", names: [name], mark: "", simple: -1, code, inCode: true }, value, this.#use);
      return { text: read.ok ? read.shown.text : "", number: typeof value === "number" ? value : null };
    };
    const outcome = worked === null || values.size < all.length ? null : outcomeOf(worked, valueOf, this.#use.lid);
    for (const { m, g, shown } of p.twin ? [] : all) {
      if (outcome === null || g === undefined || shown === undefined) this.#count(this.open, m);
      else {
        this.used.add(g.said);
        this.#count(this.filled, m, shown.text);
      }
    }
    if (outcome !== null) for (const a of p.atoms) words.set(a, a === p.into ? outcome.text : "");
  }

  #refuse(g: Given, code: string, said: string): void {
    if (!this.refused.some((r) => r.value === g.key && r.said === said)) this.refused.push({ value: g.key, code, said });
  }

  #shown(p: Place, g: Given): Shown | undefined {
    if (isList(g.value)) {
      this.#refuse(g, "wrong_kind", `"${p.names[0]}" takes one value, and a list was given for it.`);
      return undefined;
    }
    const read = shownIn(p, g.value, this.#use);
    if (read.ok) return read.shown;
    this.#refuse(g, read.code, read.said);
    return undefined;
  }

  #count<T extends { count: number }>(into: Map<string, T>, p: Place, shows?: string): void {
    const name = p.names[0] ?? p.mark;
    const had = into.get(folded(name));
    if (had !== undefined) had.count += 1;
    else into.set(folded(name), { name, place: KIND[p.k], mark: p.mark, count: 1, ...(shows === undefined ? {} : { shows }) } as unknown as T);
  }

  /** The value in the data that a control shows; where the file has no such data, the control lets go of it, or Word would show nothing there. */
  #dataOf(n: Named, p: Place, given: Given, shown: Shown): XmlSplice[] {
    const binding = p.k === "control" ? bindingOf(n, p.props) : null;
    if (binding === null || p.k !== "control" || this.bound.has(bindingKey(binding))) return [];
    const as = p.props.date === null ? -1 : child(n, p.props.date.at, "w:storeMappedDataAs");
    const stored = as < 0 ? "dateTime" : (wVal(n, as) ?? "dateTime");
    const day = shown.full === null || stored === "text" ? null : stored === "date" ? shown.full.slice(0, 10) : shown.full.slice(0, 19);
    const text = isTick(p) ? (shown.text === "1" ? "true" : "false") : (day ?? shown.text);
    if (boundSplice(this.#doc, binding, text) === null) return [{ ...elementRange(n.t, child(n, p.props.pr, "w:dataBinding")), text: "" }];
    this.bound.set(bindingKey(binding), { binding, given, text });
    return [];
  }

  #bare(n: Named, run: number, words: Words): void {
    for (const property of signsIn(n, run, this.#signs)) {
      words.bare(run, property);
      this.went.add(property);
    }
  }

  #put(n: Named, p: Exclude<Place, WorkedPlace>, shown: Shown, words: Words): XmlSplice[] | null {
    if (p.k === "control") return controlSplices(this.#sheet, n, p, shown);
    if (p.k === "older") return olderSplices(this.#sheet, n, p, shown.text, words);
    const texts = p.atoms.filter((a) => a.kind === "text");
    if (p.k === "typed" || p.simple < 0) for (const c of cutsOf(p)) this.#bare(n, c.run, words);
    if (p.k === "typed") {
      let at = 0;
      cutsOf(p).forEach((c, k) => {
        const a = texts[k];
        if (a === undefined) return;
        words.cut(a, c.from, c.to, p.nameAt >= at && p.nameAt < at + a.text.length ? shown.text : "");
        at += a.text.length;
      });
      return [];
    }
    if (p.simple >= 0) {
      const w = wAt(n.t, p.simple);
      const run = texts[0]?.run;
      const signs = run === undefined ? [] : signsIn(n, run, this.#signs);
      for (const x of signs) this.went.add(x);
      const look = signs.reduce((xml, x) => xml.replace(new RegExp(String.raw`<(?:[\w.-]+:)?${x.slice(2)}\b[^>]*/>`, "u"), ""), valueProps(this.#sheet, n, run));
      return [{ ...elementRange(n.t, p.simple), text: shown.text === "" ? "" : `<${w.el("r")}>${look}${contentOf(w, shown.text)}</${w.el("r")}>` }];
    }
    for (const a of p.atoms) words.set(a, a === p.into ? shown.text : "", p.inCode);
    return [];
  }
}

/** An older form field's words, choice or tick, which its markers and its data stay round. */
function olderSplices(sheet: StyleSheet, n: Named, p: Extract<Place, { k: "older" }>, text: string, words: Words): XmlSplice[] {
  if (p.box >= 0) return tickedField(n, p.box, text === "1");
  if (p.form?.k === "list") {
    const w = wAt(n.t, p.form.at);
    const result = `<${w.el("result")} ${w.el("val")}="${p.form.entries.indexOf(text)}"/>`;
    const had = child(n, p.form.at, "w:result");
    const at = n.t.start[p.form.at + 1] ?? 0;
    return [had >= 0 ? { ...elementRange(n.t, had), text: result } : { from: at, to: at, text: result }];
  }
  const shows = text === "" ? BLANK : text;
  const separate = p.atoms.find((a) => a.kind === "separate");
  const [first, ...rest] = p.atoms.slice(separate === undefined ? p.atoms.length : p.atoms.indexOf(separate)).filter((a) => a.kind === "text");
  if (first !== undefined) {
    words.set(first, shows);
    for (const a of rest) words.set(a, "");
    return [];
  }
  const end = p.atoms.at(-1);
  if (end === undefined) return [];
  const w = wAt(n.t, end.run);
  const at = n.t.start[end.run] ?? 0;
  const mark = separate === undefined ? `<${w.el("r")}><${w.el("fldChar")} ${w.el("fldCharType")}="separate"/></${w.el("r")}>` : "";
  return [{ from: at, to: at, text: `${mark}<${w.el("r")}>${valueProps(sheet, n, p.atoms[0]?.run)}${contentOf(w, shows)}</${w.el("r")}>` }];
}

const dataOf = (n: Named, props: ControlProps): string => {
  const b = bindingOf(n, props);
  return b === null ? "" : bindingKey(b);
};

/** The language a template's days and numbers are written in, by what it says of itself and by its words. */
function usageOf(doc: OpenDocument, parts: readonly StoryPart[]): Usage {
  const body = parts[0]?.n;
  return usualDate(documentLanguages(doc)?.val, body === undefined ? "" : textContent(body.t, body.t.root).slice(0, 20_000));
}

export function fillTemplate(doc: OpenDocument, values: Values): FillOutcome {
  const all = Object.entries(values).flatMap(([name, value], key): (readonly [string, Given])[] => (value === undefined ? [] : [[name, { key, value, said: name }]]));
  const names = new ByName(all);
  const scalars = new Set(all.flatMap(([name, g]) => (isList(g.value) ? [] : [folded(name)])));
  const lists = all.flatMap(([name, { key, value }]): (ListAsked & { readonly rows: readonly ListRow[] })[] => {
    if (!isList(value)) return [];
    const columns = new Set(value.flatMap((r) => Object.keys(r).map(folded)));
    const telling = new Set([...columns].filter((c) => !scalars.has(c)));
    return [{ key, name, rows: value, columns, telling: telling.size === 0 ? columns : telling }];
  });
  const parts = storyParts(doc).map((s) => ({ ...s, places: placesToFill(s.n) }));
  const signs = signsOf(parts);
  const use = usageOf(doc, parts);
  const filler = new Filler(doc, use, signs);
  const edits = new Map<PartName, string>();
  let formulas = 0;
  // A control that shows the same data as one that is named shows its value too, as Word would have it on opening.
  const data = new Map<Place, string>();
  const inData = new Map<string, Given>();
  for (const { n, places } of parts)
    for (const p of places) {
      if (p.k !== "control" || !p.props.bound) continue;
      const key = dataOf(n, p.props);
      const given = names.get(p.names);
      data.set(p, key);
      if (given !== undefined && !isList(given.value) && !inData.has(key)) inData.set(key, given);
    }
  const byName = (p: Place): Given | undefined => names.get(p.names) ?? inData.get(data.get(p) ?? "");
  for (const { part, n, places } of parts) {
    const units = repeatsIn(n, places, lists);
    const outside = places.filter((p) => !units.some((u) => isIn(n, p, u) || isRound(n, p, u)));
    // A section tied to a list of data would be cut to what that holds.
    const tied = places.flatMap((p) => (p.k === "control" && p.section && units.some((u) => isRound(n, p, u)) ? [child(n, p.props.pr, "w15:dataBinding")] : [])).filter((el) => el >= 0);
    const splices = [...tied.map((el) => ({ ...elementRange(n.t, el), text: "" })), ...units.map((u) => repeated(filler, n, u, lists.find((l) => l.key === u.list.key)?.rows ?? [], byName)), ...filler.write(n, outside, byName)];
    if (splices.length === 0) continue;
    const text = spliceXml(n.t.source, splices);
    const touched = [...units.map((u) => u.first), ...outside.flatMap((p) => (byName(p) === undefined ? [] : [p.at]))];
    const summed = withSums(n, new Set(touched.map((el) => around(n, el, TABLE))), text, use.lid);
    formulas += summed.left;
    edits.set(part, summed.text);
  }
  if (filler.refused.length > 0) return { ok: false, refused: filler.refused.toSorted((a, b) => a.value - b.value) };
  let made = replaced(doc, [...edits].map(([part, text]) => ({ part, text })));
  made = withData(made, filler);
  made = withLinks(withTitle(made, filler), filler);
  const settings = withoutMerge(made);
  const unused = all.flatMap(([name, g]) => {
    if (!isList(g.value)) return filler.used.has(name) ? [] : [name];
    if (!filler.used.has(`${name}[]`)) return [name];
    return [...new Set(g.value.flatMap((r) => Object.keys(r)))].map((c) => `${name}.${c}`).filter((c) => !filler.used.has(c));
  });
  return { ok: true, doc: settings.doc, filled: [...filler.filled.values()], open: [...filler.open.values()], unused, formulas, unmet: [...filler.unmet], emptyLists: lists.filter((l) => l.rows.length === 0 && !filler.used.has(`${l.name}[]`)).map((l) => l.name), merged: settings.merged, signs: [...filler.went] };
}

const isIn = (n: Named, p: Place, u: Unit): boolean => (n.t.start[p.at] ?? 0) >= u.from && (n.t.start[p.at] ?? 0) < u.to;
/** Whether a control named as a list stands round what the list repeats: it is no place of its own. */
const isRound = (n: Named, p: Place, u: Unit): boolean => {
  if (p.k !== "control" || !p.names.some((x) => folded(x) === folded(u.list.name))) return false;
  const { from, to } = elementRange(n.t, p.at);
  return from <= u.from && to >= u.to;
};

const FORMULA = /<(?:[\w.-]+:)?instrText\b[^>]*>\s*=/u;
/** A part's text with the sums of these of its tables worked out again. */
function withSums(was: Named, touched: ReadonlySet<number>, text: string, lid: string): { readonly text: string; readonly left: number } {
  const read = FORMULA.test(text) ? tokenizeXml(text) : null;
  if (read === null) return { text, left: 0 };
  if (!read.ok) throw new Error(`the filled part does not read: ${read.fault.detail}`);
  const n = nameElements(read.tokens);
  const tablesOf = (x: Named): number[] => Array.from({ length: x.t.count }, (_, i) => i).filter((i) => x.name[i] === "w:tbl");
  const [before, now] = [tablesOf(was), tablesOf(n)];
  // Tables keep their number among the part's, but where a row that holds one is repeated or goes: then all are summed.
  const { splices, left } = sumsIn(n, now.filter((_, k) => before.length !== now.length || touched.has(before[k] ?? -1)), lid);
  return { text: splices.length === 0 ? text : spliceXml(text, splices), left };
}

const replaced = (doc: OpenDocument, edits: readonly PartEdit[]): OpenDocument => {
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(`the filled parts do not read: ${r.refusal.detail}`);
  return r.doc;
};

/** The rows of a list in the place of the unit that repeats for them. */
function repeated(filler: Filler, n: Named, u: Unit, rows: readonly ListRow[], byName: (p: Place) => Given | undefined): XmlSplice {
  filler.used.add(`${u.list.name}[]`);
  if (rows.length === 0) return emptied(n, u);
  const { to } = elementRange(n.t, u.last);
  const source = n.t.source.slice(u.from, to);
  const text = rows.map((row, k) => {
    const own = new Map(Object.entries(row).map(([name, value]) => [folded(name), { value, said: `${u.list.name}.${name}` }] as const));
    const given = (p: Place): Given | undefined => {
      const column = columnOf(p, u.list);
      if (column === null) return byName(p);
      // A row that lacks a column of its list leaves the place empty: it is filled, with nothing.
      return { key: u.list.key, ...(own.get(column) ?? { value: null, said: "" }) };
    };
    const splices = filler.write(n, u.places, given, true).map((s) => ({ from: s.from - u.from, to: s.to - u.from, text: s.text }));
    return asCopy(spliceXml(source, splices), k === 0, k === rows.length - 1);
  });
  return { from: u.from, to: u.to, text: text.join("") };
}

/** The values in the data that the filled controls show, and in every other control of the same data. */
function withData(doc: OpenDocument, filler: Filler): OpenDocument {
  let out = doc;
  for (const { binding, text } of filler.bound.values()) {
    const s = boundSplice(out, binding, text);
    const read = s === null ? undefined : partXml(out, s.part);
    if (s !== null && read?.ok === true) out = replaced(out, [{ part: s.part, text: spliceXml(read.xml.text, [s.splice]) }]);
  }
  return out;
}

/** The title in the file's properties, whose typed marks show what those of the text do now. */
function withTitle(doc: OpenDocument, filler: Filler): OpenDocument {
  const title = fileProperties(doc).title ?? "";
  const cuts = marksIn(title).flatMap((m): XmlSplice[] => {
    const shows = filler.filled.get(folded(m.name))?.shows;
    return shows === undefined ? [] : [{ from: m.from, to: m.to, text: shows }];
  });
  const part = propertyPart(doc, "title");
  const read = cuts.length === 0 ? undefined : partXml(doc, part);
  if (read?.ok !== true) return doc;
  return replaced(doc, [{ part, text: spliceXml(read.xml.text, [propertySplice(read.xml.tokens, "title", spliceXml(title, cuts))]) }]);
}

/** The addresses of links that hold typed marks, "mailto:[Mail]", with what those of the text show now. */
function withLinks(doc: OpenDocument, filler: Filler): OpenDocument {
  const edits = storyParts(doc).flatMap(({ part }): PartEdit[] => {
    const rels = relationshipsPartOf(part);
    const read = partXml(doc, rels);
    if (read?.ok !== true) return [];
    const t = read.xml.tokens;
    const splices = childElements(t, t.root).flatMap((el): XmlSplice[] => {
      const a = attributesOf(t, el).find((x) => x.name === "Target");
      if (a === undefined || attribute(t, el, "TargetMode") !== "External") return [];
      const address = decoded(decodeAttribute(a.raw));
      const cuts = marksIn(address).flatMap((m): XmlSplice[] => {
        const shows = filler.filled.get(folded(m.name))?.shows;
        return shows === undefined ? [] : [{ from: m.from, to: m.to, text: shows }];
      });
      return cuts.length === 0 ? [] : [{ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(encodeURI(spliceXml(address, cuts))) }];
    });
    return splices.length === 0 ? [] : [{ part: rels, text: spliceXml(t.source, splices) }];
  });
  return replaced(doc, edits);
}
const decoded = (address: string): string => {
  try {
    return decodeURI(address);
  } catch {
    return address;
  }
};

/** A filled file is no main document of a mail merge: Word would ask for the list on opening it. */
function withoutMerge(doc: OpenDocument): { readonly doc: OpenDocument; readonly merged: boolean } {
  const part = related(relationshipsOf(doc, mainDocumentPart(doc)), "settings");
  const n = namedPart(doc, part);
  const at = n === null ? -1 : child(n, n.t.root, "w:mailMerge");
  if (n === null || part === null || at < 0) return { doc, merged: false };
  const plan = new PartPlan(doc);
  plan.splice(part, { ...elementRange(n.t, at), text: "" });
  for (const r of relationshipsOf(doc, part)) if (/\/mailMerge(?:Header)?Source$/u.test(r.type)) plan.unrelate(part, r.id);
  const made = plan.build();
  if (!made.ok) throw new Error(`the settings do not read: ${made.refusal.detail}`);
  return { doc: made.doc, merged: true };
}
