// What a deck may leave unsaid that LibreOffice then draws otherwise than PowerPoint: the width of a table's line,
// without which LibreOffice draws no line at all, and the weight of a chart's title, which PowerPoint draws plain
// (core/charts/taken-look.ts) and LibreOffice bold. The copy that is drawn says both; the file is never changed.
import type { OpenDocument } from "@agentic-office/contracts";
import { chartTextDefaults, titleTextDefaults } from "../core/charts/taken-look.ts";
import { insertFirst, insertLast, prefixed, setAttribute } from "../core/deck-refs/xml-edits.ts";
import { packageParts, partXml, type PartEdit } from "../core/opc/index.ts";
import { A, attr, CHART, descendants, kid } from "../core/pml/xml.ts";
import { childElements, elementRange, localName, tagName } from "../core/xml/access.ts";
import { spliceXml, type XmlSplice } from "../core/xml/patch.ts";
import type { XmlTokens } from "../core/xml/tokenize.ts";

/** PowerPoint's own width of a line, three quarters of a point, in EMU. */
const LINE = "9525";
/** A cell's own lines, and those of a table style, which stand in an a:left, a:insideH and so on. */
const CELL_LINES = ["lnL", "lnR", "lnT", "lnB"] as const;
const INK: ReadonlySet<string> = new Set(["solidFill", "gradFill", "pattFill"]);

function lineSplices(t: XmlTokens, names: readonly string[]): XmlSplice[] {
  return names
    .flatMap((name) => descendants(t, t.root, name, A))
    .filter((el) => attr(t, el, "w") === undefined && childElements(t, el).some((k) => INK.has(localName(tagName(t, k)))))
    .map((el) => setAttribute(t, el, "w", LINE));
}

/** A title's text properties that state it plain, in the chart's own prefix. */
const plainText = (t: XmlTokens, title: number): string => {
  const txPr = prefixed(t, title, "txPr");
  return `<${txPr} xmlns:a="${A}"><a:bodyPr/><a:p><a:pPr><a:defRPr b="0"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></${txPr}>`;
};

/** A title that takes its text from a cell or its series, stated plain: it has no run to state it on. */
function takenTitleSplices(t: XmlTokens, title: number, own: readonly number[]): XmlSplice[] {
  if (own.length > 0) return own.map((el) => setAttribute(t, el, "b", "0"));
  if (kid(t, title, "txPr", CHART) !== undefined) return [];
  const last = kid(t, title, "extLst", CHART);
  if (last === undefined) return [insertLast(t, title, plainText(t, title))];
  const at = elementRange(t, last).from;
  return [{ from: at, to: at, text: plainText(t, title) }];
}

/** The chart's title stated plain where it states no weight; nothing where the title or the chart states one. */
function titleSplices(t: XmlTokens): XmlSplice[] {
  const chart = kid(t, t.root, "chart", CHART);
  const title = chart === undefined ? undefined : kid(t, chart, "title", CHART);
  if (title === undefined) return [];
  const own = titleTextDefaults(t, title);
  if ([...own, ...chartTextDefaults(t)].some((el) => attr(t, el, "b") !== undefined)) return [];
  const runs = descendants(t, title, "r", A);
  if (runs.length === 0) return takenTitleSplices(t, title, own);
  return runs.flatMap((run) => {
    const look = kid(t, run, "rPr", A);
    if (look === undefined) return [insertFirst(t, run, `<${prefixed(t, run, "rPr")} b="0"/>`)];
    return attr(t, look, "b") === undefined ? [setAttribute(t, look, "b", "0")] : [];
  });
}

const splicesOf = (type: string, t: XmlTokens): XmlSplice[] =>
  type.endsWith("presentationml.slide+xml")
    ? lineSplices(t, CELL_LINES)
    : type.endsWith("presentationml.tableStyles+xml")
      ? lineSplices(t, ["ln"])
      : type.endsWith("drawingml.chart+xml")
        ? titleSplices(t)
        : [];

/** The parts of the deck that leave a table line's width or a chart title's weight unsaid, with it said. */
export function unstatedEdits(doc: OpenDocument): PartEdit[] {
  return packageParts(doc).flatMap(({ name, contentType }) => {
    if (contentType === null || !/slide\+xml$|tableStyles\+xml$|chart\+xml$/u.test(contentType)) return [];
    const read = partXml(doc, name);
    if (read === undefined || !read.ok) return [];
    const t = read.xml.tokens;
    const splices = splicesOf(contentType, t).sort((a, b) => a.from - b.from);
    return splices.length === 0 ? [] : [{ part: name, text: spliceXml(t.source, splices) }];
  });
}
