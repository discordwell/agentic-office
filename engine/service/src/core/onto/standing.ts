// A document in which the lines that wait to go stand again: those that a tracked change strikes to their end or takes
// elsewhere, and rows and tables. Its paragraphs, rows and tables are as many as they were and in the same order, so that
// each is found by its number.
import type { OpenDocument } from "@agentic-office/contracts";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { child, children, placesOf, readDocument, type Named } from "../wml/index.ts";
import { elementRange, spliceXml, TOKEN, type XmlSplice } from "../xml/index.ts";

const GOES = new Set(["w:del", "w:moveFrom"]);
/** What a line shows: words, a field's too, and objects. */
const SHOWN = new Set(["w:t", "w:fldChar", "w:drawing", "w:pict", "w:object", "w:sym", "w:tab", "w:ptab", "w:br", "w:footnoteReference", "w:endnoteReference", "m:t"]);

const marksIn = (n: Named, props: number): number[] => (props < 0 ? [] : children(n, props).filter((c) => GOES.has(n.name[c] ?? "")));
/** What waits to take the end of a paragraph away, or a row. */
const endOf = (n: Named, p: number): number[] => marksIn(n, child(n, child(n, p, "w:pPr"), "w:rPr"));
const rowOf = (n: Named, row: number): number[] => marksIn(n, child(n, row, "w:trPr"));

/** Whether a paragraph goes with all that it shows once its tracked changes are accepted. */
function goesWhole(n: Named, p: number): boolean {
  if (endOf(n, p).length === 0) return false;
  const end = n.t.pair[p] ?? p;
  for (let i = p + 1; i < end; i++) {
    if (GOES.has(n.name[i] ?? "") || n.name[i] === "w:pPr") i = n.t.pair[i] ?? i;
    else if (SHOWN.has(n.name[i] ?? "")) return false;
  }
  return true;
}

/** The paragraphs, rows and tables of a part that wait to go whole, and the controls round such ones alone, by their elements. */
export function goingIn(n: Named): Set<number> {
  const rows = placesOf(n, "w:tr").filter((r) => rowOf(n, r).length > 0);
  const gone = new Set(rows);
  const out = new Set([...rows, ...placesOf(n, "w:p").filter((p) => goesWhole(n, p))]);
  for (const table of placesOf(n, "w:tbl")) {
    const own = children(n, table).filter((c) => n.name[c] === "w:tr");
    if (own.length > 0 && own.every((r) => gone.has(r))) out.add(table);
  }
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

const LIVING: Readonly<Record<string, string>> = { "w:delText": "w:t", "w:delInstrText": "w:instrText" };

/** `doc` with those lines standing; null where it has none. */
export function withStanding(doc: OpenDocument): OpenDocument | null {
  const edits = readDocument(doc).stories.flatMap(({ part, named: n }): PartEdit[] => {
    const going = goingIn(n);
    if (going.size === 0) return [];
    const { t } = n;
    const splices: XmlSplice[] = [];
    const taken = new Set<number>();
    const take = (el: number): void => {
      if (!taken.has(el)) splices.push({ ...elementRange(t, el), text: "" });
      taken.add(el);
    };
    // A line struck in part ends where it did as well, so that the ones behind it are lines of their own.
    for (const p of placesOf(n, "w:p")) endOf(n, p).forEach(take);
    for (const el of going) {
      if (n.name[el] === "w:tr") rowOf(n, el).forEach(take);
      for (let i = el + 1; i < (t.pair[el] ?? el); i++) {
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
  if (edits.length === 0) return null;
  const r = replaceParts(doc, edits);
  return r.ok ? r.doc : null;
}
