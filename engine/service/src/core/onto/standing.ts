// A document in which the lines that wait to go stand again: those that a tracked change strikes to their end or takes
// elsewhere, rows and tables, and the notes whose sign goes. Its paragraphs, rows, tables and notes are as many as they
// were and in the same order, so that each is found by its number.
import type { OpenDocument } from "@agentic-office/contracts";
import type { StoryScope } from "@agentic-office/types";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { deletedNotes } from "../projection/flatten.ts";
import { attr, child, children, countBelow, placesOf, placesWithin, readDocument, type Named } from "../wml/index.ts";
import { elementRange, spliceXml, TOKEN, type XmlSplice } from "../xml/index.ts";

const GOES = new Set(["w:del", "w:moveFrom"]);
/** What a line shows: words, a field's too, and objects. */
const SHOWN = new Set(["w:t", "w:fldChar", "w:sym", "w:tab", "w:ptab", "w:br", "w:footnoteReference", "w:endnoteReference", "m:t"]);
const OBJECTS = new Set(["w:drawing", "w:pict", "w:object"]);

const marksIn = (n: Named, props: number): number[] => (props < 0 ? [] : children(n, props).filter((c) => GOES.has(n.name[c] ?? "")));
/** What waits to take the end of a paragraph away, or a row. */
const endOf = (n: Named, p: number): number[] => marksIn(n, child(n, child(n, p, "w:pPr"), "w:rPr"));
const rowOf = (n: Named, row: number): number[] => marksIn(n, child(n, row, "w:trPr"));

/**
 * Whether no line says the words of a paragraph any more, as they are struck with its end, or its end shows a section's
 * alone or an object that floats.
 */
function goesWhole(n: Named, p: number): boolean {
  const isStruck = endOf(n, p).length > 0;
  let [words, objects] = [false, false];
  const end = n.t.pair[p] ?? p;
  for (let i = p + 1; i < end; i++) {
    const name = n.name[i] ?? "";
    if (GOES.has(name)) words = true;
    if (GOES.has(name) || name === "w:pPr") i = n.t.pair[i] ?? i;
    else if (OBJECTS.has(name)) objects = true;
    else if (SHOWN.has(name)) return false;
  }
  return isStruck ? !objects : words && (objects || child(n, child(n, p, "w:pPr"), "w:sectPr") >= 0);
}

/** The paragraphs, rows and tables of a part that wait to go whole, and the controls round such ones alone, by their elements. */
function goingIn(n: Named): Set<number> {
  const rows = placesOf(n, "w:tr").filter((r) => rowOf(n, r).length > 0);
  const gone = new Set(rows);
  const out = new Set([...rows, ...placesOf(n, "w:p").filter((p) => goesWhole(n, p))]);
  // A row can stand in a control, or a control hold several.
  const tableOf = (row: number): number => {
    let at = row;
    while (at >= 0 && n.name[at] !== "w:tbl") at = n.t.parent[at] ?? -1;
    return at;
  };
  if (gone.size > 0) for (const [table, own] of Map.groupBy(placesOf(n, "w:tr"), tableOf)) if (table >= 0 && own.every((r) => gone.has(r))) out.add(table);
  const inGone = (el: number): boolean => {
    for (let at = el; at >= 0; at = n.t.parent[at] ?? -1) if (out.has(at)) return true;
    return false;
  };
  const paras = placesOf(n, "w:p");
  for (const control of placesOf(n, "w:sdt")) {
    const own = paras.filter((p) => p > control && p < (n.t.pair[control] ?? control));
    if (own.length > 0 && own.every(inGone)) out.add(control);
  }
  return out;
}

const NOTE = ["w:footnote", "w:endnote"];
const SIGNS = { "w:footnoteReference": "fn", "w:endnoteReference": "en" } as const;
/** The tracked changes that hold a sign of one of these notes. */
const signsIn = (n: Named, notes: ReadonlySet<string>): number[] =>
  Object.entries(SIGNS).flatMap(([name, kind]) =>
    placesOf(n, name).flatMap((sign) => {
      const round: number[] = [];
      if (notes.has(`${kind}:${attr(n, sign, "w", "id") ?? ""}`)) for (let at = sign; at >= 0; at = n.t.parent[at] ?? -1) if (GOES.has(n.name[at] ?? "")) round.push(at);
      return round;
    }),
  );

const LIVING: Readonly<Record<string, string>> = { "w:delText": "w:t", "w:delInstrText": "w:instrText" };

/** A document in which what waits to go stands again, and by story each such element of it with the one of the file. */
export interface StruckStanding {
  readonly doc: OpenDocument;
  readonly again: ReadonlyMap<StoryScope, ReadonlyMap<number, number>>;
}

/** `doc` with those lines standing; null where it has none. */
export function withStanding(doc: OpenDocument): StruckStanding | null {
  const all = new Map<StoryScope, { readonly n: Named; readonly going: ReadonlySet<number> }>();
  const wdoc = readDocument(doc);
  const notes = deletedNotes(wdoc);
  const edits = wdoc.stories.flatMap(({ scope, part, named: n }): PartEdit[] => {
    const going = goingIn(n);
    const own = NOTE.flatMap((name) => placesOf(n, name)).filter((el) => notes.has(`${scope}:${attr(n, el, "w", "id") ?? ""}`));
    if (going.size + own.length > 0) all.set(scope, { n, going: new Set([...going, ...own]) });
    const signs = notes.size === 0 ? [] : signsIn(n, notes);
    if (going.size + signs.length === 0) return [];
    const { t } = n;
    const splices: XmlSplice[] = [];
    const taken = new Set<number>();
    const take = (el: number): void => {
      if (!taken.has(el)) splices.push({ ...elementRange(t, el), text: "" });
      taken.add(el);
    };
    // A line struck in part ends where it did as well, so that the ones behind it are lines of their own.
    for (const p of placesOf(n, "w:p")) endOf(n, p).forEach(take);
    for (const el of [...going, ...signs]) {
      if (n.name[el] === "w:tr") rowOf(n, el).forEach(take);
      for (let i = el; i < (t.pair[el] ?? el); i++) {
        const name = n.name[i] ?? "";
        const [open, close] = [i, t.pair[i] ?? i];
        const tag = (at: number): { readonly from: number; readonly to: number } => ({ from: t.start[at] ?? 0, to: t.start[at + 1] ?? t.source.length });
        const living = LIVING[name];
        if (taken.has(i)) continue;
        if (GOES.has(name) && t.kind[i] === TOKEN.start) splices.push({ ...tag(open), text: "" }, { ...tag(close), text: "" });
        else if (living !== undefined) for (const at of new Set([open, close])) splices.push({ ...tag(at), text: t.source.slice(tag(at).from, tag(at).to).replace(name, living) });
        else continue;
        taken.add(i);
      }
    }
    return [{ part, text: spliceXml(t.source, splices.sort((a, b) => a.from - b.from || a.to - b.to)) }];
  });
  if (all.size === 0) return null;
  const r = replaceParts(doc, edits);
  if (!r.ok) return null;
  const again = new Map(
    readDocument(r.doc).stories.flatMap(({ scope, named }) => {
      const was = all.get(scope);
      return was === undefined ? [] : [[scope, new Map([...was.going].map((el) => [sameOf(was.n, el, named), el] as const))] as const];
    }),
  );
  return { doc: r.doc, again };
}

const taking = new WeakMap<OpenDocument, ReadonlySet<string>>();
/** The w:id of each tracked change that takes a line away: read off the markup alone, with nothing standing again. */
export function takingLines(doc: OpenDocument): ReadonlySet<string> {
  const had = taking.get(doc);
  if (had !== undefined) return had;
  const wdoc = readDocument(doc);
  const waits = wdoc.stories.filter(({ named: n }) => [...GOES].some((name) => placesOf(n, name).length > 0));
  const notes = waits.length === 0 ? new Set<string>() : deletedNotes(wdoc);
  const ids = new Set(
    waits.flatMap(({ named: n }) => {
      const marks = [...goingIn(n)].flatMap((el) => [...GOES].flatMap((name) => placesWithin(n, name, el, n.t.pair[el] ?? el)));
      return [...marks, ...(notes.size === 0 ? [] : signsIn(n, notes))].map((i) => attr(n, i, "w", "id") ?? "");
    }),
  );
  taking.set(doc, ids);
  return ids;
}

/** The element of `there` that is as many-th of its name as `el` is in `n`: that one, where the one is the other with its lines standing. */
export function sameOf(n: Named, el: number, there: Named): number {
  const name = n.name[el] ?? "";
  return placesOf(there, name)[countBelow(placesOf(n, name), el)] ?? -1;
}
