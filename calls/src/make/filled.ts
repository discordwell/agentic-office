// make, a Word file from a template and values (core/places).
import type { OpenDocument } from "@agentic-office/contracts";
import {
  attr,
  authored,
  child,
  children,
  elementRange,
  fillTemplate,
  folded,
  formFields,
  placesOf,
  plainPackage,
  replaceParts,
  savePackage,
  spliceXml,
  storyParts,
  tagName,
  wVal,
  type FieldGiven,
  type FillOutcome,
} from "@agentic-office/service/core";
import { changeWord } from "../change.ts";
import { openedFile } from "../file.ts";
import type { Note, Refused } from "../types.ts";
import type { MadeFilled, WordFilled } from "./types.ts";

type Filled = Extract<FillOutcome, { ok: true }>;

const SIGNS: Readonly<Record<string, string>> = { "w:highlight": "highlight", "w:shd": "shading", "w:color": "colour" };

function notesOf({ merged, signs, formulas, sumsShort, unmet, emptyLists }: Filled): Note[] {
  const looks = signs.map((s) => SIGNS[s] ?? s);
  return [
    ...(merged ? [{ code: "merge_ended", line: null, said: "The template was the main document of a mail merge: the link to its list is not in the new file." }] : []),
    ...(formulas > 0 ? [{ code: "formula_left", line: null, said: `${formulas === 1 ? "A formula" : `${formulas} formulas`} of a table that a list made longer ${formulas === 1 ? "shows" : "show"} what ${formulas === 1 ? "it" : "they"} came to in the template: Word works ${formulas === 1 ? "it" : "them"} out again when its fields are updated.` }] : []),
    ...(sumsShort > 0 ? [{ code: "sum_short", line: null, said: `${sumsShort === 1 ? "A sum stops" : `${sumsShort} sums stop`} at an empty cell, as Word's do, with more amounts behind it: give 0 in place of nothing, and all are counted.` }] : []),
    ...unmet.map((form) => ({ code: "form_left", line: null, said: `A merge field asks for \\* ${form}, which ao does not write in this document's language: its figures stand there as they are.` })),
    ...emptyLists.map((name) => ({ code: "empty_list", line: null, said: `"${name}" has no rows, and nothing in the template says which row is its own: name a place there "${name}.…", or put a control titled "${name}" round it, and it goes.` })),
    ...(looks.length > 0 ? [{ code: "mark_look_left", line: null, said: `The ${looks.join(" and the ")} that only the places to fill in had went with their marks.` }] : []),
  ];
}

/** `unseen`: those in a head or a foot that no page of the file has, as for even pages, which stay as they are. */
type Fields = { readonly ok: true; readonly doc: OpenDocument; readonly shows: ReadonlyMap<FieldGiven, string>; readonly unseen: readonly FieldGiven[]; readonly notes: readonly Note[] } | Refused;

/** The names of a field in a sentence of `change`: a program that fills a template knows it by its name alone. */
const ID = / \(fld:[^)]*\)/gu;

/** The fields given their values as `change` gives them, by the names they have in the file. */
async function fieldsFilled(whole: OpenDocument, given: readonly FieldGiven[], author: string, now: Date): Promise<Fields> {
  const { doc, back } = opensUp(whole, new Set(given.map((g) => g.raw)));
  const file = savePackage(doc);
  const all = formFields(doc);
  const older = new Map<string, number>();
  const found = given.map((g) => {
    const nth = older.get(g.raw) ?? 0;
    if (g.older) older.set(g.raw, nth + 1);
    return { g, key: all.filter((f) => f.raw === g.raw)[g.older ? nth : 0]?.key };
  });
  const lost = found.flatMap(({ g, key }) => (key === undefined ? [{ edit: g.value, code: "field_shut", said: `"${g.name}" takes no words here: it holds other fields, or stands in a drawing. Give those in it their values.` }] : []));
  if (lost.length > 0) return { ok: false, refused: lost };
  const edits = found.map(({ g, key }) => ({ field: `fld:${key}`, value: g.gives }));
  const made = await changeWord(file, edits, { author, tracked: false, now });
  if (!made.ok) {
    // `change` has a line for each field that a page shows, and knows no other.
    const unseen = made.refused.flatMap(({ edit, code }) => (code === "field_unknown" && edit !== null ? (given[edit] ?? []) : []));
    if (unseen.length > 0) {
      const seen = given.filter((g) => !unseen.includes(g));
      const rest: Fields = seen.length === 0 ? { ok: true, doc: whole, shows: new Map(), unseen: [], notes: [] } : await fieldsFilled(whole, seen, author, now);
      return rest.ok ? { ...rest, unseen: [...rest.unseen, ...unseen] } : rest;
    }
    const refused = made.refused.map(({ edit, code, said }) => ({ edit: edit === null ? null : (given[edit]?.value ?? null), code, said: said.replace(ID, "") }));
    // Every place of a name refuses a value alike.
    return { ok: false, refused: refused.filter((r, k) => refused.findIndex((x) => x.edit === r.edit && x.said === r.said) === k) };
  }
  const opened = await openedFile(made.file);
  if (!opened.ok) throw new Error(opened.refused.said);
  const after = formFields(opened.file.doc);
  const shows = new Map(found.map(({ g, key }) => {
    const value = after.find((f) => f.key === key)?.value ?? "";
    return [g, value === true ? "☒" : value === false ? "☐" : value] as const;
  }));
  return { ok: true, doc: withoutPrompts(back(opened.file.doc), given), shows, unseen: [], notes: made.notes.filter((n) => n.code !== "nothing_to_change" && n.code !== "tied_followed").map((n) => ({ ...n, said: n.said.replace(ID, "") })) };
}

/** What holds whole blocks, rows or cells, and so may hold a control round some of them. */
const HOLDS = new Set(["w:body", "w:hdr", "w:ftr", "w:footnote", "w:endnote", "w:tc", "w:tr", "w:tbl", "w:txbxContent", "w:sdtContent"]);
const ROUND = "aoRound";

/**
 * The document with each control that stands round blocks, as a clause that somebody may choose or a section that repeats,
 * as a plain element round them, so that the fields in it are fields as any other; and what makes the controls of them
 * again. One of those given takes words itself, and stays.
 */
function opensUp(doc: OpenDocument, given: ReadonlySet<string>): { readonly doc: OpenDocument; readonly back: (filled: OpenDocument) => OpenDocument } {
  const held: { readonly open: string; readonly close: string }[] = [];
  const edits = storyParts(doc).flatMap(({ part, n }) => {
    const splices = Array.from({ length: n.t.count }, (_, i) => i).flatMap((sdt) => {
      if (n.name[sdt] !== "w:sdt" || !HOLDS.has(n.name[n.t.parent[sdt] ?? -1] ?? "")) return [];
      const content = child(n, sdt, "w:sdtContent");
      const id = child(n, child(n, sdt, "w:sdtPr"), "w:id");
      const [first] = children(n, content);
      if (first === undefined || given.has(id < 0 ? "" : (wVal(n, id) ?? ""))) return [];
      const whole = elementRange(n.t, sdt);
      const [from, to] = [n.t.start[first] ?? 0, n.t.start[n.t.pair[content] ?? content] ?? 0];
      const k = held.push({ open: n.t.source.slice(whole.from, from), close: n.t.source.slice(to, whole.to) }) - 1;
      const tag = tagName(n.t, sdt).replace(/sdt$/u, "");
      return [
        { from: whole.from, to: from, text: `<${tag}customXml ${tag}element="${ROUND}${k}">` },
        { from: to, to: whole.to, text: `</${tag}customXml>` },
      ];
    });
    return splices.length === 0 ? [] : [{ part, text: spliceXml(n.t.source, splices) }];
  });
  const back = (filled: OpenDocument): OpenDocument =>
    held.length === 0
      ? filled
      : replaced(
          filled,
          storyParts(filled).flatMap(({ part, n }) => {
            const splices = Array.from({ length: n.t.count }, (_, i) => i).flatMap((el) => {
              const name = n.name[el] === "w:customXml" ? (attr(n, el, "w", "element") ?? "") : "";
              const own = name.startsWith(ROUND) ? held[Number(name.slice(ROUND.length))] : undefined;
              const end = n.t.pair[el] ?? el;
              if (own === undefined) return [];
              return [{ from: n.t.start[el] ?? 0, to: n.t.start[el + 1] ?? 0, text: own.open }, { from: n.t.start[end] ?? 0, to: n.t.start[end + 1] ?? 0, text: own.close }];
            });
            return splices.length === 0 ? [] : [{ part, text: spliceXml(n.t.source, splices) }];
          }),
        );
  return { doc: replaced(doc, edits), back };
}

function replaced(doc: OpenDocument, edits: Parameters<typeof replaceParts>[1]): OpenDocument {
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  if (!r.ok) throw new Error(`the filled parts do not read: ${r.refusal.detail}`);
  return r.doc;
}

/**
 * The controls that were given nothing taken off what they hold, which is left without words: Word shows and prints in an
 * empty one what it asks for, "Click or tap here to enter text."
 */
function withoutPrompts(doc: OpenDocument, given: readonly FieldGiven[]): OpenDocument {
  const empty = new Set(given.flatMap((g) => (!g.older && g.gives === "" ? [g.raw] : [])));
  if (empty.size === 0) return doc;
  return replaced(
    doc,
    storyParts(doc).flatMap(({ part, n }) => {
      const splices = placesOf(n, "w:sdt").flatMap((sdt) => {
        const id = child(n, child(n, sdt, "w:sdtPr"), "w:id");
        if (id < 0 || !empty.has(wVal(n, id) ?? "")) return [];
        const whole = elementRange(n.t, sdt);
        const content = child(n, sdt, "w:sdtContent");
        const inner = children(n, content);
        const [first, last] = [inner[0], inner.at(-1)];
        if (first === undefined || last === undefined) return [{ ...whole, text: "" }];
        const [from, to] = [elementRange(n.t, first).from, elementRange(n.t, last).to];
        const runs = placesOf(n, "w:r").map((r) => elementRange(n.t, r)).filter((r) => r.from >= from && r.to <= to);
        return [{ from: whole.from, to: from, text: "" }, ...runs.filter((r) => !runs.some((o) => o !== r && o.from <= r.from && o.to >= r.to)).map((r) => ({ ...r, text: "" })), { from: to, to: whole.to, text: "" }];
      });
      return splices.length === 0 ? [] : [{ part, text: spliceXml(n.t.source, splices) }];
    }),
  );
}

/** The locks of fields put back, once they are filled. */
function relocked(doc: OpenDocument, given: readonly FieldGiven[]): OpenDocument {
  const locks = new Map(given.flatMap((g) => (g.lock === null ? [] : [[g.raw, g.lock] as const])));
  if (locks.size === 0) return doc;
  return replaced(
    doc,
    storyParts(doc).flatMap(({ part, n }) => {
      const splices = Array.from({ length: n.t.count }, (_, i) => i).flatMap((i) => {
        const lock = n.name[i] === "w:id" && n.name[n.t.parent[i] ?? -1] === "w:sdtPr" ? locks.get(wVal(n, i) ?? "") : undefined;
        const tag = tagName(n.t, i).replace(/id$/u, "");
        const { to } = elementRange(n.t, i);
        return lock === undefined ? [] : [{ from: to, to, text: `<${tag}lock ${tag}val="${lock}"/>` }];
      });
      return splices.length === 0 ? [] : [{ part, text: spliceXml(n.t.source, splices) }];
    }),
  );
}

/** Whose a file's changes would be, where no author is named: nothing is tracked. */
const NOBODY = "Author";

export async function wordFilled({ fill, values, author, now = new Date() }: WordFilled): Promise<MadeFilled | Refused> {
  const opened = await openedFile(fill);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const plain = plainPackage(opened.file.doc);
  if (!plain.ok) return { ok: false, refused: [{ edit: null, code: "file_unreadable", said: `The template does not read as a Word file: ${plain.refusal.detail}.` }] };
  // Who wrote it goes in first: a control may show that, and a value given for it stands.
  const done = fillTemplate(authored(plain.doc, author ?? null, now), values);
  if (!done.ok) return { ok: false, refused: done.refused.map(({ value, code, said }) => ({ edit: value, code, said })) };
  const { open, unused } = done;
  if (done.fields.length === 0) return { ok: true, format: "word", file: savePackage(done.doc), filled: done.filled, open, unused, notes: notesOf(done) };
  const fields = await fieldsFilled(done.doc, done.fields, author ?? NOBODY, now);
  if (!fields.ok) return fields;
  // A name's first field says what all of that name show, a date in its own pattern.
  const first = new Map([...fields.shows].toReversed().map(([g, shows]) => [folded(g.name), shows] as const));
  const unseen = Map.groupBy(fields.unseen, (g) => folded(g.name));
  const filled = done.filled.flatMap((f) => {
    if (f.place !== "field") return [f];
    const count = f.count - (unseen.get(folded(f.name))?.length ?? 0);
    return count <= 0 ? [] : [{ ...f, count, shows: first.get(folded(f.name)) ?? f.shows }];
  });
  const notes = [...unseen.values()].map(([g]) => ({ code: "field_unseen", line: null, said: `"${g?.name ?? ""}" stands in a head or a foot that no page of the file has, as one for even pages, and is there as it was.` }));
  return { ok: true, format: "word", file: savePackage(relocked(fields.doc, done.fields)), filled, open, unused, notes: [...notesOf(done), ...notes, ...fields.notes] };
}
