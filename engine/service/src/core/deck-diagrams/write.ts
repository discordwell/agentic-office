// Other words in a diagram's point: in its data, which PowerPoint lays out when somebody edits it, and in the drawing it
// keeps, which every viewer shows until then. The words that stay keep their look.
import type { OpenDocument } from "@agentic-office/contracts";
import { emptyPara, paraText, readPara, writePara, type Para } from "../deck-write/para.ts";
import { rewriteRuns } from "../deck-write/words.ts";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { wordDiff } from "../ops/diff.ts";
import type { PieceModel } from "../pml/index.ts";
import { A, DIAGRAM, kid } from "../pml/xml.ts";
import { attributesOf, elementRange, tagName } from "../xml/access.ts";
import { lastChild, spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { bodyOf, diagramOf, parasIn, pointsOf, shownAt } from "./read.ts";

export type DiagramWritten =
  | { readonly ok: true; readonly doc: OpenDocument }
  | { readonly ok: false; readonly why: "unknown" | "drawn_otherwise" | "unwritten"; readonly detail: string };

/** A paragraph with other words, a ↵ a line break in them. */
function reworded(p: Para, text: string): Para {
  if (p.items.every((x) => x.kind !== "run")) return { ...p, items: rewriteRuns({ ...p, items: [{ kind: "run", rPr: p.end === null ? null : { ...p.end, qname: p.end.qname.replace(/endParaRPr$/u, "rPr") }, text: " ", raw: null, index: null }] }, [{ from: 0, to: 1, text }], () => []).items };
  return rewriteRuns(p, wordDiff(paraText(p), 0, text, true).regions, () => []);
}

/** The splices that give the `count` paragraphs of a body from its `from`-th on these lines. */
function linesPut(t: XmlTokens, body: number, from: number, count: number, lines: readonly string[]): XmlSplice[] {
  const all = parasIn(t, body);
  const own = all.slice(from, from + count);
  const last = own.at(-1) ?? all[from - 1] ?? all.at(-1);
  const like = last === undefined ? emptyPara("a:", null, null) : readPara(t, last);
  const xml = lines.map((text, k) => {
    const p = own[k];
    return writePara(reworded(p === undefined ? like : readPara(t, p), text));
  });
  const [first] = own;
  if (first === undefined || own.at(-1) === undefined) return [last === undefined ? lastChild(t, body, xml.join("")) : { from: elementRange(t, last).to, to: elementRange(t, last).to, text: xml.join("") }];
  return [{ from: elementRange(t, first).from, to: elementRange(t, own.at(-1) ?? first).to, text: xml.join("") }];
}

/** `text`: a line for each paragraph. */
export function writeDiagramPoint(doc: OpenDocument, p: PieceModel, id: string, text: string): DiagramWritten {
  const d = diagramOf(doc, p);
  const { t } = d?.data ?? {};
  const el = t === undefined ? undefined : pointsOf(t).get(id);
  if (d === null || t === undefined || el === undefined) return { ok: false, why: "unknown", detail: id };
  const shown = shownAt(d, id);
  if (shown === null) return { ok: false, why: "drawn_otherwise", detail: id };
  const lines = text.split("\n");
  const body = bodyOf(t, el);
  const count = parasIn(t, body).length;
  const set = kid(t, el, "prSet", DIAGRAM);
  // A point that shows a prompt, "[Text]", shows its words once it has any.
  const prompt = set === undefined ? undefined : attributesOf(t, set).find((a) => a.name === "phldr");
  const fresh = (): XmlSplice => {
    // Its body stands after its properties, before what extends it.
    const after = kid(t, el, "spPr", DIAGRAM) ?? set;
    const at = after === undefined ? (t.start[(t.pair[el] ?? el)] ?? 0) : elementRange(t, after).to;
    const pfx = tagName(t, el).slice(0, -"pt".length);
    const xml = lines.map((x) => writePara(reworded(emptyPara("a:", null, null), x))).join("");
    return { from: at, to: at, text: `<${pfx}t xmlns:a="${A}"><a:bodyPr/><a:lstStyle/>${xml}</${pfx}t>` };
  };
  const own: XmlSplice[] = [
    ...(body === undefined ? [fresh()] : linesPut(t, body, 0, count, lines)),
    ...(prompt === undefined || text === "" ? [] : [{ from: t.source.lastIndexOf("phldr", prompt.valueStart) - 1, to: prompt.valueEnd + 1, text: "" }]),
  ];
  const edits: PartEdit[] = [{ part: d.data.part, text: spliceXml(t.source, own) }];
  const { drawing } = d;
  if (drawing !== null && shown.length > 0) edits.push({ part: drawing.part, text: spliceXml(drawing.t.source, shown.flatMap((s) => linesPut(drawing.t, s.body, s.from, count, lines))) });
  const made = replaceParts(doc, edits);
  return made.ok ? { ok: true, doc: made.doc } : { ok: false, why: "unwritten", detail: made.refusal.detail };
}
