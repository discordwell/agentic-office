// A pending move written as the two changes it is made of: the words struck where they stood and inserted where they
// went, for an edit that no move holds, such as deleting the line at its new place or moving it on.
import { attr, children, type Named } from "../../wml/index.ts";
import { elementRange, TOKEN, tokenText, type XmlSplice } from "../../xml/index.ts";

const HALVES: Readonly<Record<string, string>> = { "w:moveFrom": "del", "w:moveTo": "ins" };
/** The words of a deleted run, by the name of the element that held them. */
const STRUCK: Readonly<Record<string, string>> = { "w:t": "delText", "w:instrText": "delInstrText" };
const RANGE = /^w:move(From|To)Range(Start|End)$/u;

/** The range markers of the move `name` in a part: both halves' starts by name, and their ends by id. */
function markers(n: Named, name: string): number[] {
  const ids = new Set<string>();
  const out: number[] = [];
  for (let i = 0; i < n.t.count; i++) {
    const m = n.t.kind[i] === TOKEN.end ? null : RANGE.exec(n.name[i] ?? "");
    if (m === null) continue;
    const key = `${m[1] ?? ""}|${attr(n, i, "w", "id") ?? ""}`;
    if (m[2] === "Start" && attr(n, i, "w", "name") === name) ids.add(key);
    if (ids.has(key)) out.push(i);
  }
  return out;
}

/** The splices that give element `el` the local name `local`, its prefix and attributes as they are. */
function renamed(n: Named, el: number, local: string): XmlSplice[] {
  const t = n.t;
  const ends = t.kind[el] === TOKEN.empty ? [el] : [el, t.pair[el] ?? el];
  return ends.map((k) => {
    const from = t.start[k] ?? 0;
    const tag = tokenText(t, k);
    const text = tag.replace(/^(<\/?(?:[\w.-]+:)?)[\w.-]+/u, (_, open: string) => `${open}${local}`);
    return { from, to: from + tag.length, text };
  });
}

/**
 * The splices that write the move `name`, whose halves are the elements `halves`, as a deletion and an insertion under
 * the ids, author and date it has. What the author struck in the moved words goes: they are then the author's own
 * insertion, whose words a deletion takes out.
 */
export function moveAsCut(n: Named, name: string, halves: readonly number[]): XmlSplice[] {
  const out: XmlSplice[] = markers(n, name).map((el) => ({ ...elementRange(n.t, el), text: "" }));
  const strike = (el: number): void => {
    for (const c of children(n, el)) {
      const struck = STRUCK[n.name[c] ?? ""];
      if (struck === undefined) strike(c);
      else out.push(...renamed(n, c, struck));
    }
  };
  for (const el of halves) {
    const half = n.name[el] ?? "";
    const local = HALVES[half];
    if (local === undefined) continue;
    out.push(...renamed(n, el, local));
    if (half === "w:moveFrom") strike(el);
    else
      for (const c of children(n, el))
        if (n.name[c] === "w:del") out.push({ ...elementRange(n.t, c), text: "" });
  }
  return out;
}
