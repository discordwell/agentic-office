// Small files of which no line is left. A Word file has one paragraph at least, so a blank one stands there that is no
// line of the whole file; and a join of three files takes it for one. So such a cut is joined with a line below that all
// three have, and without the blank one: what was taken out is out then, and what comes back comes whole.
import type { OpenDocument } from "@agentic-office/contracts";
import { markupAt } from "../constructs/xml.ts";
import { mainDocumentPart, replaceParts, savePackage } from "../opc/index.ts";
import { children, namedPart, type Named } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { wordsOf } from "./align.ts";
import { onlyBlank } from "./paste.ts";
import { bodyOf } from "./units.ts";

/** Words that nobody writes. */
const LINE = "\u2060ao\u2060";

/** Where the last section's properties start in the text of a body, or its end. */
function endAt(n: Named): number {
  const body = bodyOf(n);
  const last = children(n, body).at(-1) ?? -1;
  return n.t.start[n.name[last] === "w:sectPr" ? last : (n.t.pair[body] ?? body)] ?? n.t.source.length;
}

/** The file with its body's text made another; null where it does not open so. */
function bodied(doc: OpenDocument, splices: (n: Named) => readonly XmlSplice[]): Uint8Array | null {
  const main = mainDocumentPart(doc);
  const n = namedPart(doc, main);
  if (n === null) return null;
  const made = replaceParts(doc, [{ part: main, text: spliceXml(n.t.source, [...splices(n)]) }]);
  return made.ok ? savePackage(made.doc) : null;
}

/** The blank paragraph that a body has alone, as its markup; null where it has a line. */
export function blankOf(doc: OpenDocument): string | null {
  const n = namedPart(doc, mainDocumentPart(doc));
  const el = n === null ? -1 : onlyBlank(n);
  if (n === null || el < 0) return null;
  const { from, to } = elementRange(n.t, el);
  return n.t.source.slice(from, to);
}

/** A small file as it is with none of its lines: its paper, its styles and its lists. */
export const withoutLines = (doc: OpenDocument): Uint8Array | null =>
  bodied(doc, (n) => {
    const [first] = children(n, bodyOf(n));
    const [from, to] = [n.t.start[first ?? -1] ?? endAt(n), endAt(n)];
    return [{ from, to, text: `<${markupAt(n, bodyOf(n)).w.el("p")}/>` }];
  });

/** The file with the line below; `blank`: its one paragraph is no line of the whole file, and goes. */
export const withLine = (doc: OpenDocument, blank: boolean): Uint8Array | null =>
  bodied(doc, (n) => {
    const { el } = markupAt(n, bodyOf(n)).w;
    const only = blank ? onlyBlank(n) : -1;
    const line = `<${el("p")}><${el("r")}><${el("t")}>${LINE}</${el("t")}></${el("r")}></${el("p")}>`;
    return [...(only < 0 ? [] : [{ ...elementRange(n.t, only), text: "" }]), { from: endAt(n), to: endAt(n), text: line }];
  });

/** The file without that line, with a blank paragraph where it has no other; null where the line is not there as it was. */
export function withoutLine(doc: OpenDocument, blank: string | null): Uint8Array | null {
  const n = namedPart(doc, mainDocumentPart(doc));
  if (n === null) return null;
  const blocks = children(n, bodyOf(n)).filter((el) => n.name[el] === "w:p" || n.name[el] === "w:tbl" || n.name[el] === "w:sdt");
  const lines = blocks.filter((el) => wordsOf(n, el) === LINE);
  const [line] = lines;
  if (line === undefined || lines.length > 1) return null;
  const text = blocks.length > 1 ? "" : (blank ?? `<${markupAt(n, line).w.el("p")}/>`);
  return bodied(doc, () => [{ ...elementRange(n.t, line), text }]);
}
