// The places of a Word file that are still to be filled in: a field of a form that holds nothing, a merge field, a mark
// that people type, as [Client], «Client», <<Client>>, {{Client}} or {Client}, and a row of dots or low lines as on paper.
// They are sought on the lines as `read` gives them, so that what is told is what an edit fills.
import { folded, formFields, isOpen, marksIn, shownIn, usageOf, type FormField, type PlaceValue } from "@agentic-office/service/core";
import { fieldLine, FIELD, setField, SHUT, valueFor, calledOf } from "./fields.ts";
import type { Laid, Layout } from "./layout.ts";
import type { Asks, Fault } from "./things.ts";
import type { OpenPlace } from "./types.ts";
import { passagesOf, piecesOf, seenOf, type Hit } from "./words.ts";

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
  /** Where its words stand; the field for one of a form. */
  readonly is: Hit | FormField;
}

/** A row of dots or of low lines, as on paper for a pen; not the dots that lead to a page's number. */
export const DOTS: RegExp = /(?<![.…_])(?:[.…]{4,}|…{2,}|_{4,})(?![.…_]|\s*\d+\s*$)/gu;
const MARKED = /[[{«<]|[.…_]{2}/u;
const MERGE = /^⟦field MERGEFIELD\b/u;
const GAP = "\uFFFC";
/** An object whose words a call keeps as they are, as a control round whole paragraphs. */
const KEPT = /· kept as is⟧$/u;

/** The words before a row of dots, which name it: "Date" of "Date: ……". */
export const labelOf = (text: string): string =>
  text
    .replace(/^.*(?:[.…_]{4,}|\uFFFC|[,;.?!]\s)/su, "")
    .replace(/[\s:]+$/u, "")
    .trim()
    .split(/\s+/u)
    .slice(-5)
    .join(" ");

const known = new WeakMap<Layout, readonly PlaceOn[]>();

/** Every place still open, in the order of the lines; those of a form first on theirs. */
export function placesOn(layout: Layout): readonly PlaceOn[] {
  const had = known.get(layout);
  if (had !== undefined) return had;
  const by = new Map<Laid, PlaceOn[]>();
  const add = (p: PlaceOn): void => void by.set(p.line, [...(by.get(p.line) ?? []), p]);
  for (const f of formFields(layout.doc)) {
    const line = f.value === "" && f.kind !== "picture" ? fieldLine(layout, f) : undefined;
    const [hint] = marksIn(f.hint ?? "");
    if (line !== undefined) add({ name: f.title !== "" ? f.title : f.tag !== "" ? f.tag : (hint?.mark === f.hint?.trim() ? (hint?.name ?? "") : ""), place: "field", mark: f.hint ?? "", sure: true, open: f.shut === null, line, is: f });
  }
  for (const passage of passagesOf(layout)) {
    const { line } = passage;
    if (line.kind === "table" || line.kind === "section_mark" || !MARKED.test(passage.shown)) continue;
    const open = line.kind !== "opaque" || !KEPT.test(line.text);
    const pieces = piecesOf(passage);
    // What a field shows is the field's. In a passage with a merge field all is counted with the objects' own signs.
    const named = pieces.some(({ own }) => own.t === "atom" && MERGE.test(own.token));
    let text = "";
    for (const p of pieces) {
      const seen = seenOf(p, named);
      if (p.own.t === "atom" && MERGE.test(p.own.token)) {
        const shown = seenOf(p);
        const name = /«([^»]+)»/u.exec(shown)?.[1]?.trim();
        if (name !== undefined) add({ name, place: "merge", mark: shown, sure: true, open, line, is: { passage, named, from: text.length, to: text.length + seen.length } });
      }
      text += p.own.t === "atom" ? GAP.repeat(seen.length) : seen;
    }
    const at = (from: number, to: number): Hit => ({ passage, named, from, to });
    for (const m of marksIn(text)) add({ name: m.name, place: "typed", mark: m.mark, sure: isOpen(m), open, line, is: at(m.from, m.to) });
    for (const m of text.matchAll(DOTS)) add({ name: labelOf(text.slice(0, m.index)), place: "typed", mark: m[0].slice(0, 4), sure: true, open, line, is: at(m.index, m.index + m[0].length) });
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
}
/** The edit read; null for one that asks something else. */
export function placeAsked(e: Readonly<Record<string, unknown>>): PlaceAsked | null {
  const keys = Object.keys(e).filter((k) => e[k] !== undefined);
  if (typeof e["place"] !== "string" || !("value" in e) || !keys.every((k) => ["place", "value", "line"].includes(k))) return null;
  return { place: e["place"], value: e["value"] as PlaceValue, ...(typeof e["line"] === "string" ? { line: e["line"] } : {}) };
}

const no = (code: string, said: string): Fault => ({ code, said });

/** The places an edit names, by the words in their brackets or by the mark as it stands; or why there are none. */
export function placesNamed(layout: Layout, { place, line }: PlaceAsked): readonly PlaceOn[] | Fault {
  const all = placesOn(layout).filter((p) => line === undefined || p.line.line === line);
  const exact = all.filter((p) => p.mark === place && place !== "");
  const named = exact.length > 0 ? exact : all.filter((p) => p.name !== "" && folded(p.name) === folded(place));
  // Those that no edit fills stay, and `facts.places` has them still.
  const open = named.filter((p) => p.open);
  if (open.length > 0) return open;
  const [shut] = named;
  if (shut !== undefined) {
    const why = isField(shut) && shut.is.shut !== null ? SHUT[shut.is.shut] : `it stands in an object of the line ${shut.line.line} whose words a call keeps as they are`;
    return no("place_shut", `The place "${place}" takes no value here: ${why}.`);
  }
  if (line !== undefined && !layout.lines.some((l) => l.line === line)) return no("line_unknown", `The file has no line ${line}.`);
  const names = [...new Set(all.filter((p) => p.sure && p.open).map((p) => (p.name === "" ? p.mark : p.name)))].filter((x) => x !== "");
  const there = names.length === 0 ? "none is open there" : `those open are ${names.slice(0, 12).map((x) => `"${x}"`).join(", ")}${names.length > 12 ? ` and ${names.length - 12} more` : ""}`;
  return no("place_unknown", `No open place${line === undefined ? "" : ` of the line ${line}`} is called "${place}": ${there}.`);
}

/** What a typed place shows for a value, in the document's own way with numbers and days; or why it takes none such. */
export function wordsFor(layout: Layout, { place }: PlaceAsked, value: PlaceValue): string | Fault {
  const read = shownIn({ k: "typed", names: [place], mark: place, atoms: [], from: 0, to: 0, nameAt: 0, at: -1, row: -1, para: -1, twin: false }, value, usageOf(layout.doc));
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
