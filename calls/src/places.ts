// The places of a Word file that are still to be filled in: a field of a form that holds nothing, a merge field, a mark
// that people type, as [Client], «Client», <<Client>>, {{Client}} or {Client}, and a row of dots or low lines as on paper.
// They are sought on the lines as `read` gives them, so that what is told is what an edit fills.
import { isForm } from "@agentic-office/contracts/marks";
import { folded, formFields, marksIn, placesToFill, readsAs, shownIn, usageOf, viewOf, type FormField, type Place, type PlaceValue } from "@agentic-office/service/core";
import { namedIn, rowsIn, type Row } from "./check/marks.ts";
import { fieldLine, FIELD, setField, SHUT, valueFor, calledOf } from "./fields.ts";
import type { Laid, Layout } from "./layout.ts";
import type { Asks, Fault } from "./things.ts";
import type { OpenPlace } from "./types.ts";
import { passagesIn, piecesOf, readOf, seenOf, type Hit, type Passage } from "./words.ts";

/** One such place on a line. */
export interface PlaceOn {
  readonly name: string;
  readonly place: OpenPlace["place"];
  readonly mark: string;
  /** It reads as a place, and not as words that stand in brackets. */
  readonly sure: boolean;
  /** An edit fills it. */
  readonly open: boolean;
  readonly line: Laid;
  /** Where its words stand; the field for one of a form; null for one that no edit fills by itself. */
  readonly is: Hit | FormField | null;
  /** A merge field's code, whose switches say how a value looks. */
  readonly code?: string;
}

const MARKED = /[[{«<]|[.…_]{2}/u;
const MERGE = /^⟦field MERGEFIELD\b/u;
/** A field whose names are told by its code. */
const ASKS = /^⟦field (?:IF|=)/u;
/** A control that Google Docs puts round words that somebody suggested or marked, which is nothing to fill in. */
const GOOGLES = /^goog_rdk_\d+$/u;
const GAP = "\uFFFC";
/** An object whose words a call keeps as they are, as a control round whole paragraphs. */
const KEPT = /· kept as is⟧$/u;

/** The merge fields of each line in the order they stand in, and those that an IF or a formula asks for. */
function mergesBy({ doc, lines }: Layout): Map<Laid, Extract<Place, { k: "merge" | "worked" }>[]> {
  const out = new Map<Laid, Extract<Place, { k: "merge" | "worked" }>[]>();
  for (const { scope, named: n } of viewOf(doc).wdoc.stories) {
    if (!n.t.source.includes("MERGEFIELD")) continue;
    const own = lines.filter((l) => l.scope === scope && l.el >= 0 && l.kind !== "table").sort((a, b) => a.el - b.el);
    for (const p of placesToFill(n)) {
      if ((p.k !== "merge" && p.k !== "worked") || p.twin) continue;
      const line = own.findLast((l) => l.el <= p.at && p.at < (n.t.pair[l.el] ?? l.el));
      if (line !== undefined) out.set(line, [...(out.get(line) ?? []), p]);
    }
  }
  return out;
}

const signed = (words: string): string => words.replaceAll("\n", "↵").replaceAll("\t", "⇥");

/** The places among the words of one paragraph; `merges`: the merge fields of its line that are not told yet. */
function placesIn(passage: Passage, merges: Extract<Place, { k: "merge" }>[]): PlaceOn[] {
  const { line } = passage;
  const out: PlaceOn[] = [];
  const isKept = line.kind === "opaque" && KEPT.test(line.text);
  /** The words, a field to fill in by those it holds, and any other object by a sign that no mark has. */
  let text = "";
  let tokens = 0;
  const forms: { readonly from: number; readonly to: number; readonly open: boolean }[] = [];
  for (const p of piecesOf(passage)) {
    const [seen, long] = [seenOf(p), seenOf(p, true).length];
    const from = text.length;
    if (p.own.t !== "atom") text += seen;
    else if (isForm(p.own.token)) {
      // One that shows its hint is told as a field.
      const own = line.fields.find((f) => typeof f.value === "string" && f.value !== "" && signed(f.value) === seen);
      const isHint = own === undefined && line.fields.some((f) => f.hint !== null && signed(f.hint) === seen);
      text += isHint ? GAP.repeat(seen.length) : seen;
      forms.push({ from, to: text.length, open: own?.open === true && own.kind === "words" });
    } else {
      text += GAP.repeat(seen.length);
      if (MERGE.test(p.own.token)) {
        const own = merges.shift();
        const name = own?.names[0] ?? /«([^»]+)»/u.exec(seen)?.[1]?.trim();
        if (name !== undefined) out.push({ name, place: "merge", mark: seen, sure: true, open: !isKept, line, is: { passage, named: true, from: tokens, to: tokens + long }, ...(own === undefined ? {} : { code: own.code }) });
      } else if (!ASKS.test(p.own.token)) out.push(...marksOf(readOf(p)).map(({ name, mark, sure }): PlaceOn => ({ name, place: "typed", mark, sure, open: false, line, is: null })));
    }
    tokens += long;
  }
  for (const { name, mark, sure, from, to, nameAt } of marksOf(text)) {
    const [form, more] = forms.filter((f) => f.from < to && from < f.to);
    // A mark that runs over the edge of a field is none.
    if (form !== undefined && (more !== undefined || form.from > from || form.to < to)) continue;
    out.push({ name, place: "typed", mark, sure, open: !isKept && form?.open !== false, line, is: { passage, named: false, from, to, nameAt } });
  }
  return out;
}
const marksOf = (text: string): (Omit<Row, "sure"> & { readonly sure: boolean; readonly nameAt: number })[] =>
  !MARKED.test(text) ? [] : [...namedIn(text).map((m) => ({ ...m, sure: readsAs(m) === "sure" })), ...rowsIn(text).map((r) => ({ ...r, nameAt: r.from }))].sort((a, b) => a.from - b.from);

const known = new WeakMap<Layout, readonly PlaceOn[]>();

/** Every place still open, in the order of the lines; those of a form first on theirs. */
export function placesOn(layout: Layout): readonly PlaceOn[] {
  const had = known.get(layout);
  if (had !== undefined) return had;
  const by = new Map<Laid, PlaceOn[]>();
  const add = (p: PlaceOn): void => void by.set(p.line, [...(by.get(p.line) ?? []), p]);
  for (const f of formFields(layout.doc)) {
    if (f.title === "" && GOOGLES.test(f.tag)) continue;
    const line = f.value === "" && f.kind !== "picture" ? fieldLine(layout, f) : undefined;
    const [hint] = marksIn(f.hint ?? "");
    if (line !== undefined) add({ name: f.title !== "" ? f.title : f.tag !== "" ? f.tag : (hint?.mark === f.hint?.trim() ? (hint?.name ?? "") : ""), place: "field", mark: f.hint ?? "", sure: true, open: f.shut === null, line, is: f });
  }
  const merges = mergesBy(layout);
  for (const [line, all] of merges)
    for (const p of all) if (p.k === "worked") for (const name of p.names) add({ name, place: "merge", mark: `«${name}»`, sure: true, open: false, line, is: null });
  const left = new Map([...merges].map(([line, all]) => [line, all.filter((p) => p.k === "merge" && !p.inCode)] as const));
  // Most lines have none, and nothing more is worked out for those.
  for (const line of layout.lines) {
    if (line.kind === "table" || line.kind === "section_mark" || !(MARKED.test(line.text) || left.has(line))) continue;
    for (const passage of passagesIn(line)) for (const p of placesIn(passage, (left.get(line) ?? []) as Extract<Place, { k: "merge" }>[])) add(p);
  }
  const out = layout.lines.flatMap((l) => by.get(l) ?? []);
  known.set(layout, out);
  return out;
}
const isField = (p: PlaceOn): p is PlaceOn & { readonly is: FormField } => p.place === "field";

/** Those places, once for all of one name and mark. */
export function openPlaces(layout: Layout): OpenPlace[] {
  return [...Map.groupBy(placesOn(layout), (p) => `${p.place} ${folded(p.name)} ${p.mark} ${String(p.open)}`).values()].flatMap((all): OpenPlace[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { name, place, mark, sure, open } = first;
    const fields = all.filter(isField).map((p) => `${FIELD}${p.is.key}`);
    return [{ name, place, mark, sure, open, count: all.length, lines: [...new Set(all.map((p) => p.line.line as string))], ...(fields.length === 0 ? {} : { fields }) }];
  });
}

/** An edit that fills places, as a caller gives it. */
export interface PlaceAsked {
  readonly place: string;
  readonly value: PlaceValue;
  readonly line?: string;
  readonly nth?: number;
}
/** The edit read; null for one that asks something else. */
export function placeAsked(e: Readonly<Record<string, unknown>>): PlaceAsked | null {
  const keys = Object.keys(e).filter((k) => e[k] !== undefined);
  const nth = e["nth"];
  if (typeof e["place"] !== "string" || !("value" in e) || !keys.every((k) => ["place", "value", "line", "nth"].includes(k))) return null;
  if (nth !== undefined && !(typeof nth === "number" && Number.isInteger(nth) && nth > 0)) return null;
  return { place: e["place"], value: e["value"] as PlaceValue, ...(typeof e["line"] === "string" ? { line: e["line"] } : {}), ...(nth === undefined ? {} : { nth }) };
}

const no = (code: string, said: string): Fault => ({ code, said });

/** The places an edit names, by the words in their brackets or by the mark as it stands; or why there are none. */
export function placesNamed(layout: Layout, { place, line, nth }: PlaceAsked): readonly PlaceOn[] | Fault {
  const all = placesOn(layout).filter((p) => line === undefined || p.line.line === line);
  // A row of dots says nothing of which one it is: the one meant is that which has no name.
  const marked = all.filter((p) => !isField(p) && p.mark === place);
  const bare = marked.filter((p) => p.name === "");
  const called = all.filter((p) => p.name !== "" && folded(p.name) === folded(place));
  const named = [bare, marked, called, all.filter((p) => place !== "" && p.mark === place)].find((some) => some.length > 0) ?? [];
  // Those that no edit fills stay, and `facts.places` has them still.
  const open = named.filter((p) => p.open);
  const one = nth === undefined ? undefined : open[nth - 1];
  if (one !== undefined) return [one];
  if (nth !== undefined && open.length > 0) return no("place_unknown", `The place "${place}" stands ${open.length === 1 ? "once" : `${open.length} times`}${line === undefined ? "" : ` on the line ${line}`}: \`nth\` counts them from 1 to ${open.length}.`);
  if (open.length > 0) return open;
  const [shut] = named;
  if (shut !== undefined) return no("place_shut", `The place "${place}" takes no value here: ${whyShut(shut)}.`);
  if (line !== undefined && !layout.lines.some((l) => l.line === line)) return no("line_unknown", `The file has no line ${line}.`);
  const names = [...new Set(all.filter((p) => p.open && (p.sure || readsAs(p) === "maybe")).map((p) => (p.name === "" ? p.mark : p.name)))].filter((x) => x !== "");
  const there = names.length === 0 ? "none is open there" : `those open are ${names.slice(0, 12).map((x) => `"${x}"`).join(", ")}${names.length > 12 ? ` and ${names.length - 12} more` : ""}`;
  return no("place_unknown", `No open place${line === undefined ? "" : ` of the line ${line}`} is called "${place}": ${there}.`);
}

/** Why no edit fills a place, and what does. */
function whyShut({ is, place, line }: PlaceOn): string {
  if (is !== null && "shut" in is && is.shut !== null) return SHUT[is.shut];
  if (place === "merge" && is === null) return `on the line ${line.line} it is asked for by a field that Word works out, an IF or a formula: \`make\` fills it in there`;
  const field = line.fields.find((f) => f.open && f.kind === "words" && typeof f.value === "string" && f.value !== "" && marksOf(signed(f.value)).length > 0);
  if (field !== undefined) return `it stands in the field ${field.id} of the line ${line.line}, whose words change together: { field: "${field.id}", value }`;
  return is === null ? `it stands in what a field of the line ${line.line} shows, and Word puts that there from elsewhere` : `it stands in an object of the line ${line.line} whose words a call keeps as they are`;
}

/** What a place in the text shows for a value, in its own way or the document's with numbers and days; or why it takes none such. */
export function wordsFor(layout: Layout, { place }: PlaceAsked, value: PlaceValue, { code }: Pick<PlaceOn, "code"> = {}): string | Fault {
  const own = { names: [place], mark: place, atoms: [], at: -1, row: -1, para: -1, twin: false };
  const read = shownIn(code === undefined ? { k: "typed", ...own, from: 0, to: 0, nameAt: 0 } : { k: "merge", ...own, simple: -1, code, inCode: false, into: undefined }, value, usageOf(layout.doc));
  return read.ok ? read.shown.text : no(read.code, read.said);
}

/** What the edit does to fields, all of them at once; null where none of the places is one. */
export function fieldsFilled(layout: Layout, asked: PlaceAsked, places: readonly PlaceOn[]): Asks | Fault | null {
  const own = places.filter(isField);
  const [first] = own;
  if (first === undefined) return null;
  const given = typeof asked.value === "object" && asked.value !== null ? asked.value.date : (asked.value ?? "");
  const all: { readonly p: PlaceOn & { readonly is: FormField }; readonly read: Exclude<ReturnType<typeof valueFor>, Fault> }[] = [];
  for (const p of own) {
    const read = valueFor(p.is, given);
    if ("code" in read) return { ...read, said: `${calledOf(p.is)} ${read.said}` };
    all.push({ p, read });
  }
  return {
    line: first.line,
    of: { thing: `the place ${folded(asked.place)}`, within: "places" },
    does: "fills",
    lines: [...new Set(own.map((p) => p.line))],
    ops: (now) => all.flatMap(({ p, read }) => (now.takenOut(p.line) || now.blockOf(p.line.line) === undefined ? [] : setField(layout.doc, p.is, read, layout.anchorAt))),
  };
}
