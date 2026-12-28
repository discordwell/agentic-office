// A template filled: every place that a value is named for, in the body, the heads, the notes and the text boxes, and the
// rows that a list repeats. Nothing is tracked, as what comes of it is a new file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { tickedField } from "../constructs/write-check.ts";
import { BLANK } from "../constructs/write-older.ts";
import { usualDate } from "../constructs/usual-date.ts";
import { fileProperties, mainDocumentPart, partXml, propertyPart, propertySplice, relationshipsOf, replaceParts, type PartEdit } from "../opc/index.ts";
import { wAt } from "../revisions/write/xml.ts";
import { documentLanguages } from "../styles/index.ts";
import { child, nameElements, namedPart, related, wVal, type ControlProps, type Named } from "../wml/index.ts";
import { elementRange, spliceXml, textContent, tokenizeXml, type XmlSplice } from "../xml/index.ts";
import { valueProps } from "../constructs/write-fill.ts";
import { bindingKey, bindingOf, boundSplice, type Binding } from "./bound.ts";
import { outcomeOf } from "./condition.ts";
import { controlSplices } from "./control.ts";
import { folded, isOpen, marksIn } from "./marks.ts";
import { placesOf, type Place } from "./places.ts";
import { contentOf, Words } from "./put.ts";
import { again, columnOf, emptied, repeatsIn, type ListAsked, type Unit } from "./repeats.ts";
import { isTick, shownIn, type PlaceValue, type Shown, type Usage } from "./shown.ts";
import { cutsOf, signsIn, signsOf, type Signs } from "./signs.ts";
import { storyParts, type StoryPart } from "./stories.ts";
import { sumsIn } from "./sums.ts";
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
      /** It was the main document of a mail merge, whose link to its list went. */
      readonly merged: boolean;
      /** The highlights and colours that only its places had and that went with them. */
      readonly signs: readonly string[];
    }
  /** `value`: the place of the value that does not fit among the names given, from 0. */
  | { readonly ok: false; readonly refused: readonly { readonly value: number; readonly code: string; readonly said: string }[] };

const KIND = { control: "field", older: "field", merge: "merge", if: "merge", typed: "typed" } as const;
type Merge = Extract<Place, { k: "merge" }>;
type Condition = Extract<Place, { k: "if" }>;
const isList = (v: PlaceValue | readonly ListRow[]): v is readonly ListRow[] => Array.isArray(v);

/** Whether a place nobody gave a value for is still to be filled in. */
export function isBare(n: Named, p: Place): boolean {
  if (p.k === "merge" || p.k === "if") return true;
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
  readonly #use: Usage;
  readonly #signs: Signs;

  constructor(use: Usage, signs: Signs) {
    this.#use = use;
    this.#signs = signs;
  }

  /** The splices that fill these places of a part, each with what `given` has for it. */
  write(n: Named, places: readonly Place[], given: (p: Place) => Given | undefined): XmlSplice[] {
    const words = new Words(n);
    const out: XmlSplice[] = [];
    let covered = -1;
    for (const p of places) {
      if (p.at < covered) continue;
      if (p.k === "if") {
        this.#condition(p, given, words);
        continue;
      }
      const g = given(p);
      const shown = g === undefined ? undefined : this.#shown(p, g);
      const splices = g === undefined || shown === undefined ? null : this.#put(n, p, shown, words);
      if (g === undefined || shown === undefined || splices === null) {
        if (g !== undefined && shown !== undefined) this.#refuse(g, "no_words", `"${p.names[0]}" holds a table or rows of one, and no words can stand in their place.`);
        if (g === undefined && !p.twin && isBare(n, p)) this.#count(this.open, p);
        continue;
      }
      out.push(...splices);
      if (p.k === "control") covered = past(n, p.at);
      this.used.add(g.said);
      if (!p.twin) this.#count(this.filled, p, isTick(p) ? (shown.text === "1" ? "☒" : "☐") : shown.text);
      this.#keepBound(n, p, g, shown);
    }
    return [...out, ...words.splices()];
  }

  /** A condition comes to one of its texts once each merge field it asks for has a value; else all of it stays open. */
  #condition(p: Condition, given: (p: Place) => Given | undefined, words: Words): void {
    const asked = p.names.map((name): Merge => ({ ...p, k: "merge", names: [name], mark: `«${name}»`, simple: -1, code: `MERGEFIELD "${name}"`, inCode: true }));
    const all = asked.map((m) => [m, given(m)] as const);
    const shown = all.map(([m, g]) => (g === undefined ? undefined : this.#shown(m, g)));
    const values = new Map(asked.map((m, k) => [m.names[0], given(m), shown[k]] as const).flatMap(([name, g, x]) => (g === undefined || x === undefined || isList(g.value) ? [] : [[name, g.value] as const])));
    const text =
      p.condition === null || shown.includes(undefined)
        ? null
        : outcomeOf(p.condition, (name, code) => {
            const read = shownIn({ ...p, k: "merge", names: [name], mark: "", simple: -1, code, inCode: true }, values.get(name) ?? null, this.#use);
            return read.ok ? read.shown.text : "";
          });
    all.forEach(([m, g], k) => {
      if (p.twin) return;
      if (text === null || g === undefined) this.#count(this.open, m);
      else {
        this.used.add(g.said);
        this.#count(this.filled, m, shown[k]?.text ?? "");
      }
    });
    if (text !== null) for (const a of p.atoms) words.set(a, a === p.into ? text : "");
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

  #keepBound(n: Named, p: Place, given: Given, shown: Shown): void {
    const binding = p.k === "control" ? bindingOf(n, p.props) : null;
    if (binding === null || p.k !== "control" || this.bound.has(bindingKey(binding))) return;
    const as = p.props.pr < 0 || p.props.date === null ? -1 : child(n, p.props.date.at, "w:storeMappedDataAs");
    const stored = as < 0 ? "dateTime" : (wVal(n, as) ?? "dateTime");
    const day = shown.full === null || stored === "text" ? null : stored === "date" ? shown.full.slice(0, 10) : shown.full.slice(0, 19);
    this.bound.set(bindingKey(binding), { binding, given, text: isTick(p) ? (shown.text === "1" ? "true" : "false") : (day ?? shown.text) });
  }

  #bare(n: Named, run: number, words: Words): void {
    for (const property of signsIn(n, run, this.#signs)) {
      words.bare(run, property);
      this.went.add(property);
    }
  }

  #put(n: Named, p: Exclude<Place, Condition>, shown: Shown, words: Words): XmlSplice[] | null {
    if (p.k === "control") return controlSplices(n, p, shown);
    if (p.k === "older") return olderSplices(n, p, shown.text, words);
    const texts = p.atoms.filter((a) => a.kind === "text");
    for (const c of cutsOf(p)) this.#bare(n, c.run, words);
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
      const look = valueProps(n, texts[0]?.run);
      return [{ ...elementRange(n.t, p.simple), text: shown.text === "" ? "" : `<${w.el("r")}>${look}${contentOf(w, shown.text)}</${w.el("r")}>` }];
    }
    for (const a of p.atoms) words.set(a, a === p.into ? shown.text : "", p.inCode);
    return [];
  }
}

/** An older form field's words, choice or tick, which its markers and its data stay round. */
function olderSplices(n: Named, p: Extract<Place, { k: "older" }>, text: string, words: Words): XmlSplice[] {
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
  return [{ from: at, to: at, text: `${mark}<${w.el("r")}>${valueProps(n, p.atoms[0]?.run)}${contentOf(w, shows)}</${w.el("r")}>` }];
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
  const all = Object.entries(values).map(([name, value], key): readonly [string, Given] => [name, { key, value, said: name }]);
  const names = new ByName(all);
  const scalars = new Set(all.flatMap(([name, g]) => (isList(g.value) ? [] : [folded(name)])));
  const lists = all.flatMap(([name, { key, value }]): (ListAsked & { readonly rows: readonly ListRow[] })[] =>
    isList(value) ? [{ key, name, rows: value, columns: new Set(value.flatMap((r) => Object.keys(r).map(folded)).filter((c) => !scalars.has(c))) }] : [],
  );
  const parts = storyParts(doc).map((s) => ({ ...s, places: placesOf(s.n) }));
  const signs = signsOf(parts);
  const use = usageOf(doc, parts);
  const filler = new Filler(use, signs);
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
  const write = (n: Named, places: readonly Place[], units: readonly Unit[]): XmlSplice[] => {
    const inside = new Set(units.flatMap((u) => places.filter((p) => (n.t.start[p.at] ?? 0) >= (n.t.start[u.first] ?? 0) && (n.t.start[p.at] ?? 0) < u.to)));
    const sections = new Set(places.filter((p) => p.k === "control" && p.section && units.some((u) => n.t.parent[u.first] === p.props.content)));
    const outside = places.filter((p) => !inside.has(p) && !sections.has(p));
    return [...units.map((u) => repeated(filler, n, u, lists.find((l) => l.key === u.list.key)?.rows ?? [], byName)), ...filler.write(n, outside, byName)];
  };
  for (const { part, n, places } of parts) {
    const units = repeatsIn(n, places, lists);
    const splices = write(n, places, units);
    if (splices.length === 0) continue;
    const text = spliceXml(n.t.source, splices);
    const summed = units.some((u) => n.name[u.first] === "w:tr") ? withSums(n, units, text, use.lid) : { text, left: 0 };
    formulas += summed.left;
    edits.set(part, summed.text);
  }
  if (filler.refused.length > 0) return { ok: false, refused: filler.refused.toSorted((a, b) => a.value - b.value) };
  let made = replaced(doc, [...edits].map(([part, text]) => ({ part, text })));
  made = withData(made, filler);
  made = withTitle(made, filler);
  const settings = withoutMerge(made);
  const unused = all.flatMap(([name, g]) => {
    if (!isList(g.value)) return filler.used.has(name) ? [] : [name];
    if (!filler.used.has(`${name}[]`)) return [name];
    return [...new Set(g.value.flatMap((r) => Object.keys(r)))].map((c) => `${name}.${c}`).filter((c) => !filler.used.has(c));
  });
  return { ok: true, doc: settings.doc, filled: [...filler.filled.values()], open: [...filler.open.values()], unused, formulas, merged: settings.merged, signs: [...filler.went] };
}

/** A part's text with the sums of the tables that these units stand in worked out again. */
function withSums(was: Named, units: readonly Unit[], text: string, lid: string): { readonly text: string; readonly left: number } {
  const read = tokenizeXml(text);
  if (!read.ok) throw new Error(`the filled part does not read: ${read.fault.detail}`);
  const n = nameElements(read.tokens);
  // Tables keep their number among the part's, but where a list of no rows took one out.
  const tablesOf = (x: Named): number[] => Array.from({ length: x.t.count }, (_, i) => i).filter((i) => x.name[i] === "w:tbl");
  const [before, now] = [tablesOf(was), tablesOf(n)];
  if (before.length !== now.length) return { text, left: 0 };
  const own = new Set(units.map((u) => around(was, u.first, TABLE)));
  const { splices, left } = sumsIn(n, now.filter((_, k) => own.has(before[k] ?? -1)), lid);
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
  const { from } = elementRange(n.t, u.first);
  const { to } = elementRange(n.t, u.last);
  const source = n.t.source.slice(from, to);
  const text = rows.map((row, k) => {
    const own = new Map(Object.entries(row).map(([name, value]) => [folded(name), { value, said: `${u.list.name}.${name}` }] as const));
    const given = (p: Place): Given | undefined => {
      const column = columnOf(p, u.list);
      if (column === null) return byName(p);
      // A row that lacks a column of its list leaves the place empty: it is filled, with nothing.
      return { key: u.list.key, ...(own.get(column) ?? { value: null, said: "" }) };
    };
    const splices = filler.write(n, u.places, given).map((s) => ({ from: s.from - from, to: s.to - from, text: s.text }));
    const filled = spliceXml(source, splices);
    return k === 0 ? filled : again(filled);
  });
  return { from, to: u.to, text: text.join("") };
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

/** A filled file is no main document of a mail merge: Word would ask for the list on opening it. */
function withoutMerge(doc: OpenDocument): { readonly doc: OpenDocument; readonly merged: boolean } {
  const part = related(relationshipsOf(doc, mainDocumentPart(doc)), "settings");
  const n = namedPart(doc, part);
  const at = n === null ? -1 : child(n, n.t.root, "w:mailMerge");
  if (n === null || part === null || at < 0) return { doc, merged: false };
  return { doc: replaced(doc, [{ part, text: spliceXml(n.t.source, [{ ...elementRange(n.t, at), text: "" }]) }]), merged: true };
}
