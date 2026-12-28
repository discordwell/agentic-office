// The tracked changes of a note that is itself pending. Its mark in the text and its own words are inserted in two parts
// of the file, and Word decides them as one: a mark that goes takes its note along, and a note's words alone are none to
// decide. So each of them has the ids of all.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, placesAmong, REVISION_ELEMENTS, viewOf, type Named } from "@agentic-office/service/core";

const NOTES = { fn: ["w:footnote", "w:footnoteRef", "w:footnoteReference"], en: ["w:endnote", "w:endnoteRef", "w:endnoteReference"] } as const;

function round(n: Named, at: number, is: (name: string) => boolean): number {
  let el = n.t.parent[at] ?? -1;
  while (el >= 0 && !is(n.name[el] ?? "")) el = n.t.parent[el] ?? -1;
  return el;
}
const stampOf = (n: Named, el: number): string => `${attr(n, el, "w", "author") ?? ""} ${attr(n, el, "w", "date") ?? ""}`;

const FOUND = new WeakMap<OpenDocument, ReadonlyMap<string, readonly string[]>>();

/** By the w:id of each revision that puts in a note, its mark or its words, those that put in all of it. */
export function newNotes(doc: OpenDocument): ReadonlyMap<string, readonly string[]> {
  const had = FOUND.get(doc);
  if (had !== undefined) return had;
  const { stories } = viewOf(doc).wdoc;
  const of = new Map<string, Set<string>>();
  const join = (ids: readonly string[]): void => {
    const all = new Set(ids.flatMap((id) => [id, ...(of.get(id) ?? [])]));
    for (const id of all) of.set(id, all);
  };
  for (const scope of ["fn", "en"] as const) {
    const n = stories.find((s) => s.scope === scope)?.named;
    if (n === undefined) continue;
    const [note, own, reference] = NOTES[scope];
    /** Of each note whose own mark is put in: when and by whom, and the revisions of it that are. */
    const news = new Map<string, { readonly stamp: string; readonly ids: string[] }>();
    for (const mark of placesAmong(n, [own])) {
      const [ins, el] = [round(n, mark, (name) => name === "w:ins"), round(n, mark, (name) => name === note)];
      if (ins < 0 || el < 0) continue;
      const stamp = stampOf(n, ins);
      const ids: string[] = [];
      for (let i = el; i < (n.t.pair[el] ?? el); i++)
        if (REVISION_ELEMENTS.has(n.name[i] ?? "") && stampOf(n, i) === stamp) ids.push(attr(n, i, "w", "id") ?? "");
      news.set(attr(n, el, "w", "id") ?? "", { stamp, ids });
    }
    if (news.size === 0) continue;
    for (const { named } of stories)
      for (const mark of placesAmong(named, [reference])) {
        const [made, ins] = [news.get(attr(named, mark, "w", "id") ?? ""), round(named, mark, (name) => name === "w:ins")];
        if (made !== undefined && ins >= 0 && stampOf(named, ins) === made.stamp) join([attr(named, ins, "w", "id") ?? "", ...made.ids]);
      }
  }
  const out = new Map([...of].map(([id, all]) => [id, [...all]] as const));
  FOUND.set(doc, out);
  return out;
}
