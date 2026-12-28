// A template filled: every place that a value is named for, in the body, the heads, the notes and the text boxes, and the
// rows that a list repeats. Nothing is tracked, as what comes of it is a new file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { usualDate } from "../constructs/usual-date.ts";
import { PartPlan } from "../deck-write/parts.ts";
import { fileProperties, mainDocumentPart, partXml, propertyPart, propertySplice, relationshipsOf, relationshipsPartOf, replaceParts, type PartEdit } from "../opc/index.ts";
import { maxPackageId } from "../revisions/write/ids.ts";
import { withoutLostRemarks } from "../revisions/write/notes.ts";
import { wAt } from "../revisions/write/xml.ts";
import { documentLanguages, type StyleSheet } from "../styles/index.ts";
import { child, nameElements, namedPart, readDocument, related, wVal, type Named } from "../wml/index.ts";
import { attribute, attributesOf, childElements, decodeAttribute, elementRange, escapeAttribute, spliceXml, textContent, TOKEN, tokenizeXml, type XmlSplice } from "../xml/index.ts";
import { valueProps } from "../constructs/write-fill.ts";
import { linesGone, type LinesGone } from "./lines-gone.ts";
import { Links } from "./links.ts";
import { folded, marksIn, readsAs, type Openness } from "./marks.ts";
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
/** The rows of a list with its columns, which a list of no rows says no other way. */
export interface ListOf {
  readonly columns: readonly string[];
  readonly rows: readonly ListRow[];
}
export type GivenValue = PlaceValue | readonly ListRow[] | ListOf | readonly PlaceValue[];
export type Values = Readonly<Record<string, GivenValue>>;

/** A place by its name, once for all of that name. */
export interface NamedPlace {
  readonly name: string;
  readonly place: "field" | "merge" | "typed";
  readonly mark: string;
  readonly count: number;
}
type Counted = { -readonly [K in keyof NamedPlace]: NamedPlace[K] };

export type FillOutcome =
  | {
      readonly ok: true;
      /** With its rows and its marks filled; its fields are still to take what `fields` has for them. */
      readonly doc: OpenDocument;
      readonly fields: readonly FieldGiven[];
      readonly filled: readonly (NamedPlace & { readonly shows: string })[];
      /** `sure`: false where it may as well be a quotation. */
      readonly open: readonly (NamedPlace & { readonly sure: boolean })[];
      readonly unused: readonly string[];
      /** Formulas of tables that a list made longer, which show what they came to in the template. */
      readonly formulas: number;
      /** Forms that merge fields ask for and that ao does not know, as words for a number: "CardText". */
      readonly unmet: readonly string[];
      /** Sums that stop at an empty cell with amounts behind it, as Word's do. */
      readonly sumsShort: number;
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
type FieldPlace = Extract<Place, { k: "control" | "older" }>;
const isList = (v: Held): v is readonly ListRow[] => Array.isArray(v);
const isRecord = (v: unknown): v is Readonly<Record<string, unknown>> => typeof v === "object" && v !== null && !Array.isArray(v);
const isListOf = (v: unknown): v is ListOf => isRecord(v) && "rows" in v;
/** A program may be in no typed language. */
const isWellFormed = (v: ListOf): boolean => Array.isArray(v.rows) && v.rows.every(isRecord) && (v.columns === undefined || (Array.isArray(v.columns) && v.columns.every((c) => typeof c === "string")));
/** One value for each place of a name, in the order in which they stand. */
class Each {
  readonly values: readonly PlaceValue[];
  constructor(values: readonly PlaceValue[]) {
    this.values = values;
  }
}
type Held = PlaceValue | readonly ListRow[] | Each;

/** How a place nobody gave a value for is still to be filled in; null where it is not. */
export function openAs(n: Named, p: Place): Openness | null {
  if (p.k === "typed") return marksIn(p.mark).map(readsAs)[0] ?? null;
  return p.k === "merge" || p.k === "worked" || isBare(n, p) ? "sure" : null;
}
function isBare(n: Named, p: FieldPlace): boolean {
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

/**
 * A field of a form that takes a value: the engine of the fields writes it (core/fields), once the rows are there and the
 * marks are filled. `raw`: its own name in the file, the w:id it has now or an older field's name.
 */
export interface FieldGiven {
  readonly raw: string;
  readonly older: boolean;
  /** Its value's place among those given, from 0. */
  readonly value: number;
  readonly name: string;
  /** Words, a number for a field of numbers, a day as "2027-04-03", or a box's state. */
  readonly gives: string | number | boolean;
  /** Its maker locked its content: for persons, and not for who fills the template. */
  readonly lock: string | null;
}

interface Given {
  readonly key: number;
  readonly value: Held;
  /** What is said of a value that no place takes: "Client", or "Boats.Fee" for a column. */
  readonly said: string;
}

class Filler {
  readonly filled = new Map<string, Counted & { shows: string }>();
  readonly open = new Map<string, Counted & { sure: boolean }>();
  readonly used = new Set<string>();
  readonly refused: { value: number; code: string; said: string }[] = [];
  readonly fields: FieldGiven[] = [];
  readonly went = new Set<string>();
  readonly unmet = new Set<string>();
  readonly #sheet: StyleSheet;
  readonly #from: number;
  #id: number;
  /** Whether it gave a field this id. */
  readonly gave = (id: number): boolean => id > this.#from && id <= this.#id;
  readonly #use: Usage;
  readonly #signs: Signs;

  constructor(doc: OpenDocument, use: Usage, signs: Signs) {
    this.#sheet = readDocument(doc).sheet;
    this.#from = Math.max(1_000_000, maxPackageId(doc));
    this.#id = this.#from;
    this.#use = use;
    this.#signs = signs;
  }

  /** What of these places goes with its line (lines-gone.ts). `isLeaving`: whether an element may go with a list of no rows. */
  lines = (n: Named, places: readonly Place[], given: (p: Place) => Given | undefined, isLeaving: (el: number) => boolean = () => false): LinesGone =>
    linesGone(n, places, (p) => given(p)?.value === null, isLeaving);

  /** What a mark in the address of a link comes to: the value of its place among the link's words, else that of its name. */
  #address(n: Named, places: readonly Place[], given: (p: Place) => Given | undefined, name: string, el: number): string | undefined {
    const inner = places.find((p) => p.at > el && p.at < past(n, el) && p.names.some((x) => folded(x) === folded(name)));
    const p: Place = inner ?? { k: "typed", names: [name], mark: name, at: el, row: -1, para: -1, twin: false, atoms: [], from: 0, to: 0, nameAt: 0 };
    const g = given(p);
    const shown = g === undefined ? undefined : this.#shown(p, g);
    if (g !== undefined && shown !== undefined && inner === undefined) {
      this.used.add(g.said);
      this.#count(this.filled, p, { shows: shown.text });
    }
    return shown?.text;
  }

  /** The splices that fill these places of a part, each with what `given` has for it, and give the links that are `here` their addresses. */
  write(n: Named, places: readonly Place[], given: (p: Place) => Given | undefined, lines: LinesGone, links: Links, isHere: (el: number) => boolean): XmlSplice[] {
    const words = new Words(n);
    /** The ids that the fields here have now, by those they had: a text box and its copy for old programs keep one. */
    const ids = new Map<string, number>();
    const isGone = (el: number): boolean => lines.splices.some((s) => (n.t.start[el] ?? 0) >= s.from && (n.t.start[el] ?? 0) < s.to);
    const out: XmlSplice[] = [...lines.splices, ...links.write((el) => isHere(el) && !isGone(el), (name, el) => this.#address(n, places, given, name, el))];
    for (const a of lines.breaks) words.set(a, "");
    let covered = -1;
    for (const p of places) {
      if (p.at < covered) continue;
      if (lines.places.has(p)) {
        const g = given(p);
        if (g !== undefined) this.used.add(g.said);
        // What stood in a clause that goes is neither filled nor open.
        if (g?.value === null && !p.twin) this.#count(this.filled, p, { shows: "" });
        continue;
      }
      if (p.k === "worked") {
        this.#work(p, given, words);
        continue;
      }
      const g = given(p);
      const shown = g === undefined ? undefined : this.#shown(p, g);
      if (g === undefined || shown === undefined) {
        const as = g === undefined && !p.twin ? openAs(n, p) : null;
        if (as !== null) this.#leave(p, as);
        // What a mark that stays open is told by stays too, where it shares its run with one that is filled.
        for (const c of cutsOf(p)) words.keep(c.run);
        continue;
      }
      if (p.k === "control" || p.k === "older") {
        out.push(...this.#hand(n, p, g, shown, ids));
        covered = p.k === "control" ? past(n, p.at) : covered;
      } else out.push(...this.#put(n, p, shown, words));
      this.used.add(g.said);
      if (!p.twin) this.#count(this.filled, p, { shows: isTick(p) ? (shown.text === "1" ? "☒" : "☐") : shown.text });
      if (shown.unmet !== undefined) this.unmet.add(shown.unmet);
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
    const values = new Map(all.flatMap(({ m, g, shown }) => (g === undefined || shown === undefined || isList(g.value) || g.value instanceof Each ? [] : [[m.names[0], g.value] as const])));
    const valueOf = (name: string, code: string): Value => {
      const value = values.get(name) ?? null;
      const read = shownIn({ ...place, k: "merge", names: [name], mark: "", simple: -1, code, inCode: true }, value, this.#use);
      return { text: read.ok ? read.shown.text : "", number: typeof value === "number" ? value : null };
    };
    const outcome = worked === null || values.size < all.length ? null : outcomeOf(worked, valueOf, this.#use.lid);
    for (const { m, g, shown } of p.twin ? [] : all) {
      if (outcome === null || g === undefined || shown === undefined) this.#leave(m, "sure");
      else {
        this.used.add(g.said);
        this.#count(this.filled, m, { shows: shown.text });
      }
    }
    if (outcome !== null) for (const a of p.atoms) words.set(a, a === p.into ? outcome.text : "");
  }

  #refuse(g: Given, code: string, said: string): void {
    if (!this.refused.some((r) => r.value === g.key && r.said === said)) this.refused.push({ value: g.key, code, said });
  }

  #shown(p: Place, g: Given): Shown | undefined {
    if (isList(g.value)) {
      this.#refuse(g, "value_unread", `"${p.names[0]}" takes one value, and a list was given for it.`);
      return undefined;
    }
    // Each place has had its own by now (eachIn).
    if (g.value instanceof Each) return undefined;
    const read = shownIn(p, g.value, this.#use);
    if (read.ok) return read.shown;
    this.#refuse(g, read.code, read.said);
    return undefined;
  }

  /** One place more of its name, `said` of the first of them; what is held of that name. */
  #count<T extends object>(into: Map<string, Counted & T>, p: Place, said: T): Counted & T {
    const name = p.names[0] ?? p.mark;
    const held = into.get(folded(name)) ?? { name, place: KIND[p.k], mark: p.mark, count: 0, ...said };
    held.count += 1;
    into.set(folded(name), held);
    return held;
  }

  #leave(p: Place, as: Openness): void {
    const held = this.#count(this.open, p, { sure: as === "sure" });
    // Of a name that stands in both ways, what is told is the place that is one for sure.
    if (as === "sure" && !held.sure) Object.assign(held, { sure: true, place: KIND[p.k], mark: p.mark });
  }

  /** A field's value kept for the engine of the fields, and the field given an id that nothing else has, and no lock. */
  #hand(n: Named, p: FieldPlace, g: Given, shown: Shown, ids: Map<string, number>): XmlSplice[] {
    const { value } = g;
    const isDay = (p.k === "control" && p.props.date !== null) || (p.k === "older" && p.form?.k === "text" && p.form.type === "date");
    const isNumber = p.k === "older" && p.form?.k === "text" && p.form.type === "number";
    const day = typeof value === "object" && value !== null && "date" in value ? value.date.slice(0, 10) : null;
    const gives = isTick(p) ? shown.text === "1" : isDay && day !== null ? day : isNumber && typeof value === "number" ? value : shown.text;
    const held = { value: g.key, name: p.names[0] ?? p.mark, gives };
    if (p.k === "older") {
      if (!p.twin) this.fields.push({ ...held, raw: p.names[0] ?? "", older: true, lock: null });
      return [];
    }
    const { pr } = p.props;
    const [id, lock] = [child(n, pr, "w:id"), child(n, pr, "w:lock")];
    const was = id < 0 ? `at ${p.at}` : (wVal(n, id) ?? "");
    const had = ids.get(was);
    const now = had ?? ++this.#id;
    ids.set(was, now);
    const w = wAt(n.t, p.at);
    const own = `<${w.el("id")} ${w.el("val")}="${now}"/>`;
    const shut = p.props.lock === "content" || p.props.lock === "both";
    if (had === undefined) this.fields.push({ ...held, raw: String(now), older: false, lock: shut ? (wVal(n, lock) ?? null) : null });
    if (pr < 0) {
      const at = n.t.start[p.at + 1] ?? 0;
      return [{ from: at, to: at, text: `<${w.el("sdtPr")}>${own}</${w.el("sdtPr")}>` }];
    }
    const placed = id >= 0 ? { ...elementRange(n.t, id), text: own } : n.t.kind[pr] === TOKEN.empty ? { ...elementRange(n.t, pr), text: `<${w.el("sdtPr")}>${own}</${w.el("sdtPr")}>` } : { from: afterNames(n, pr), to: afterNames(n, pr), text: own };
    return [placed, ...(shut ? [{ ...elementRange(n.t, lock), text: "" }] : [])];
  }

  #bare(n: Named, run: number, words: Words): void {
    for (const property of signsIn(n, run, this.#signs)) {
      words.bare(run, property);
      this.went.add(property);
    }
  }

  #put(n: Named, p: Exclude<Place, WorkedPlace | FieldPlace>, shown: Shown, words: Words): XmlSplice[] {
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

/** Where an id goes among a control's properties: after its look and its names (CT_SdtPr, ECMA-376 Part 1 17.5.2.38). */
function afterNames(n: Named, pr: number): number {
  const last = Math.max(...["w:rPr", "w:alias", "w:tag"].map((name) => child(n, pr, name)));
  return last < 0 ? (n.t.start[pr + 1] ?? 0) : elementRange(n.t, last).to;
}

/** The language a template's days and numbers are written in, by what it says of itself and by its words. */
export function usageOf(doc: OpenDocument, parts: readonly StoryPart[] = storyParts(doc)): Usage {
  const body = parts[0]?.n;
  return usualDate(documentLanguages(doc)?.val, body === undefined ? "" : textContent(body.t, body.t.root).slice(0, 20_000));
}

/** What was given for a name. `isPlace`: a place has that very name, so days alone are its values and no rows of a column "date". */
function heldOf(value: GivenValue, isPlace: boolean): Held {
  if (isListOf(value)) return value.rows;
  if (!Array.isArray(value) || value.length === 0) return value as Held;
  const areDays = isPlace && value.every((v) => isRecord(v) && Object.keys(v).join() === "date");
  return value.every(isRecord) && !areDays ? (value as readonly ListRow[]) : new Each(value as readonly PlaceValue[]);
}

const keyOf = (p: Place, g: Given): string => `${g.key} ${p.at} ${p.k === "typed" ? p.from : ""}`;
const EITHER = new Set(["mc:AlternateContent"]);

/** The values of names that have one for each place, by the place: those of a part follow on from the part before it (`taken`). */
function eachIn(n: Named, places: readonly Place[], given: (p: Place) => Given | undefined, taken: Map<Each, number>): ReadonlyMap<string, Given> {
  const out = new Map<string, Given>();
  /** A text box and its copy for old programs show the same: the values that each has had in it. */
  const boxes = new Map<string, { readonly had: Given[]; at: number }>();
  for (const one of places) {
    for (const p of one.k === "worked" ? one.names.map((name) => ({ ...one, names: [name] })) : [one]) {
      const g = given(p);
      if (g === undefined || !(g.value instanceof Each)) continue;
      const key = keyOf(p, g);
      if (out.has(key)) continue;
      const box = `${g.key} ${around(n, p.at, EITHER)}`;
      const had = boxes.get(box) ?? { had: [], at: 0 };
      boxes.set(box, had);
      if (p.twin) {
        const same = had.had[had.at++];
        if (same !== undefined) out.set(key, same);
        continue;
      }
      const k = taken.get(g.value) ?? 0;
      taken.set(g.value, k + 1);
      const value = g.value.values[k];
      if (value === undefined) continue;
      const its = { key: g.key, value, said: `${g.said}.${k + 1}` };
      had.had.push(its);
      out.set(key, its);
    }
  }
  return out;
}

export function fillTemplate(doc: OpenDocument, values: Values): FillOutcome {
  const parts = storyParts(doc).map((s) => ({ ...s, places: placesToFill(s.n) }));
  const own = new Set(parts.flatMap((s) => s.places.flatMap((p) => p.names.map(folded))));
  const all = Object.entries(values).flatMap(([name, value], key): (readonly [string, Given])[] => (value === undefined || (isListOf(value) && !isWellFormed(value)) ? [] : [[name, { key, value: heldOf(value, own.has(folded(name))), said: name }]]));
  const unread = Object.entries(values).flatMap(([name, value], key) => (isListOf(value) && !isWellFormed(value) ? [{ value: key, code: "value_unread", said: `"${name}" is given as a list: \`rows\` holds an object for each row, { Fee: 40 }, and \`columns\` the names of its columns, ["Fee"].` }] : []));
  if (unread.length > 0) return { ok: false, refused: unread };
  const names = new ByName(all);
  const scalars = new Set(all.flatMap(([name, g]) => (isList(g.value) ? [] : [folded(name)])));
  const lists = all.flatMap(([name, { key, value }]): (ListAsked & { readonly rows: readonly ListRow[] })[] => {
    if (!isList(value)) return [];
    const asked = values[name];
    const columns = new Set([...(asked !== undefined && isListOf(asked) ? (asked.columns ?? []) : []), ...value.flatMap((r) => Object.keys(r))].map(folded));
    const telling = new Set([...columns].filter((c) => !scalars.has(c)));
    return [{ key, name, rows: value, columns, telling: telling.size === 0 ? columns : telling }];
  });
  const signs = signsOf(parts);
  const use = usageOf(doc, parts);
  const filler = new Filler(doc, use, signs);
  const edits = new Map<PartName, string>();
  let [formulas, sumsShort] = [0, 0];
  const linked: { readonly links: Links; readonly text: string }[] = [];
  const taken = new Map<Each, number>();
  for (const { part, n, places } of parts) {
    const all = repeatsIn(n, places, lists);
    // A place in a row takes its row's value, and none of those that its name has for the others.
    const each = eachIn(n, places.filter((p) => !all.some((u) => isIn(n, p, u) && columnOf(p, u.list) !== null)), (p) => names.get(p.names), taken);
    const byName = (p: Place): Given | undefined => {
      const g = names.get(p.names);
      return g?.value instanceof Each ? each.get(keyOf(p, g)) : g;
    };
    const apart = places.filter((p) => !all.some((u) => isIn(n, p, u) || isRound(n, p, u)));
    const lines = filler.lines(n, apart, byName, (el) => all.some((u) => isAt(n, el, u)));
    // A list in a clause that goes, or that is given other words, goes with it.
    const covered = [...lines.splices, ...apart.flatMap((p) => (p.k === "control" && byName(p) !== undefined ? [elementRange(n.t, p.at)] : []))];
    const units = all.filter((u) => !covered.some((c) => c.from <= u.from && c.to >= u.to));
    for (const { list, places: held } of all.filter((u) => !units.includes(u))) {
      filler.used.add(`${list.name}[]`);
      const gone = new Set(held.map((p) => columnOf(p, list)));
      for (const c of (lists.find((l) => l.key === list.key)?.rows ?? []).flatMap((r) => Object.keys(r))) if (gone.has(folded(c))) filler.used.add(`${list.name}.${c}`);
    }
    const outside = apart.length === places.length ? places : apart;
    const links = new Links(doc, part, n);
    // A section tied to a list of data would be cut to what that holds.
    const tied = places.flatMap((p) => (p.k === "control" && p.section && units.some((u) => isRound(n, p, u)) ? [child(n, p.props.pr, "w15:dataBinding")] : [])).filter((el) => el >= 0);
    const splices = [...tied.map((el) => ({ ...elementRange(n.t, el), text: "" })), ...units.flatMap((u) => repeated(filler, n, u, lists.find((l) => l.key === u.list.key)?.rows ?? [], byName, links, (el) => all.some((o) => isAt(n, el, o)))), ...filler.write(n, outside, byName, lines, links, (el) => !all.some((u) => isAt(n, el, u)))];
    if (splices.length === 0) continue;
    const text = spliceXml(n.t.source, splices);
    const touched = [...units.map((u) => u.first), ...outside.flatMap((p) => (byName(p) === undefined ? [] : [p.at]))];
    const summed = withSums(n, new Set(touched.map((el) => around(n, el, TABLE))), text, use.lid);
    formulas += summed.left;
    sumsShort += summed.short;
    edits.set(part, summed.text);
    linked.push({ links, text: summed.text });
  }
  if (filler.refused.length > 0) return { ok: false, refused: filler.refused.toSorted((a, b) => a.value - b.value) };
  const shows = (name: string): string | undefined => filler.filled.get(folded(name))?.shows;
  const written = replaced(doc, [...[...edits].map(([part, text]) => ({ part, text })), ...linked.flatMap(({ links, text }) => links.edit(text, shows))]);
  // The notes and comments of what went go with it.
  const made = withTitle(withoutLostRemarks(doc, written), filler);
  const settings = withoutMerge(made);
  const unused = all.flatMap(([name, g]) => {
    if (g.value instanceof Each) return g.value.values.flatMap((_, k) => (filler.used.has(`${name}.${k + 1}`) ? [] : [`${name}.${k + 1}`]));
    if (!isList(g.value)) return filler.used.has(name) ? [] : [name];
    if (!filler.used.has(`${name}[]`)) return [name];
    return [...new Set(g.value.flatMap((r) => Object.keys(r)))].map((c) => `${name}.${c}`).filter((c) => !filler.used.has(c));
  });
  return { ok: true, doc: settings.doc, fields: filler.fields, filled: [...filler.filled.values()], open: [...filler.open.values()], unused, formulas, sumsShort, unmet: [...filler.unmet], emptyLists: lists.filter((l) => l.rows.length === 0 && !filler.used.has(`${l.name}[]`)).map((l) => l.name), merged: settings.merged, signs: [...filler.went] };
}

const isAt = (n: Named, el: number, u: Unit): boolean => (n.t.start[el] ?? 0) >= u.from && (n.t.start[el] ?? 0) < u.to;
const isIn = (n: Named, p: Place, u: Unit): boolean => isAt(n, p.at, u);
/** Whether a control named as a list stands round what the list repeats: it is no place of its own. */
const isRound = (n: Named, p: Place, u: Unit): boolean => {
  if (p.k !== "control" || !p.names.some((x) => folded(x) === folded(u.list.name))) return false;
  const { from, to } = elementRange(n.t, p.at);
  return from <= u.from && to >= u.to;
};

const FORMULA = /<(?:[\w.-]+:)?instrText\b[^>]*>\s*=/u;
/** A part's text with the sums of these of its tables worked out again. */
function withSums(was: Named, touched: ReadonlySet<number>, text: string, lid: string): { readonly text: string; readonly left: number; readonly short: number } {
  const read = FORMULA.test(text) ? tokenizeXml(text) : null;
  if (read === null) return { text, left: 0, short: 0 };
  if (!read.ok) throw new Error(`the filled part does not read: ${read.fault.detail}`);
  const n = nameElements(read.tokens);
  const tablesOf = (x: Named): number[] => Array.from({ length: x.t.count }, (_, i) => i).filter((i) => x.name[i] === "w:tbl");
  const [before, now] = [tablesOf(was), tablesOf(n)];
  // Tables keep their number among the part's, but where a row that holds one is repeated or goes: then all are summed.
  const { splices, left, short } = sumsIn(n, now.filter((_, k) => before.length !== now.length || touched.has(before[k] ?? -1)), lid);
  return { text: splices.length === 0 ? text : spliceXml(text, splices), left, short };
}

const replaced = (doc: OpenDocument, edits: readonly PartEdit[]): OpenDocument => {
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(`the filled parts do not read: ${r.refusal.detail}`);
  return r.doc;
};

/** The rows of a list in the place of the unit that repeats for them. */
function repeated(filler: Filler, n: Named, u: Unit, rows: readonly ListRow[], byName: (p: Place) => Given | undefined, links: Links, isListed: (el: number) => boolean): XmlSplice[] {
  filler.used.add(`${u.list.name}[]`);
  if (rows.length === 0) return emptied(n, u, isListed);
  const { to } = elementRange(n.t, u.last);
  const source = n.t.source.slice(u.from, to);
  const text = rows.map((row, k) => {
    const own = new Map(Object.entries(row).map(([name, value]) => [folded(name), { value, said: `${u.list.name}.${name}` }] as const));
    const given = (p: Place): Given | undefined => {
      const column = columnOf(p, u.list);
      if (column === null) return byName(p);
      // A row that lacks a column of its list leaves the place empty: it is filled, with nothing.
      return { key: u.list.key, ...(own.get(column) ?? { value: "", said: "" }) };
    };
    const isHere = (el: number): boolean => (n.t.start[el] ?? 0) >= u.from && (n.t.start[el] ?? 0) < to;
    const splices = filler.write(n, u.places, given, filler.lines(n, u.places, given), links, isHere).map((s) => ({ from: s.from - u.from, to: s.to - u.from, text: s.text }));
    return asCopy(spliceXml(source, splices), k === 0, k === rows.length - 1, filler.gave);
  });
  return [{ from: u.from, to: u.to, text: text.join("") }];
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
  const plan = new PartPlan(doc);
  plan.splice(part, { ...elementRange(n.t, at), text: "" });
  for (const r of relationshipsOf(doc, part)) if (/\/mailMerge(?:Header)?Source$/u.test(r.type)) plan.unrelate(part, r.id);
  const made = plan.build();
  if (!made.ok) throw new Error(`the settings do not read: ${made.refusal.detail}`);
  return { doc: made.doc, merged: true };
}
