// The workbooks behind the charts of a Word file or a deck: whom each names, its comments, and the cells that its chart
// does not draw, which nobody sees who does not open it.
import type { OpenDocument } from "@agentic-office/contracts";
import { decodeText, packageParts, partBytes, partXml, relationshipsOf } from "@agentic-office/service/core";
import { shownText } from "@agentic-office/service/core/regions";
import { parseA1, type PartName } from "@agentic-office/types";
import { bookIn, type Book } from "../book/open.ts";
import { bookHolds } from "./book.ts";
import { short, type LineAt } from "./office.ts";
import type { Held } from "./types.ts";

const IN = "the workbook behind a chart";

/** Each chart's own workbook, by the chart's part and its own. */
export function chartBooks(doc: OpenDocument): { readonly chart: PartName; readonly part: PartName; readonly bytes: Uint8Array }[] {
  return packageParts(doc).flatMap(({ name }) =>
    /\/charts?\/[^/]*\.xml$/iu.test(name)
      ? relationshipsOf(doc, name).flatMap((r) => {
          const read = r.part !== null && r.type.endsWith("/package") ? partBytes(doc, r.part) : undefined;
          return r.part !== null && read?.ok === true ? [{ chart: name, part: r.part, bytes: read.bytes }] : [];
        })
      : [],
  );
}

/** What Excel writes under the figures of a new chart. */
const HINT = /^To (?:update|resize) (?:the )?chart/iu;

/** The words and figures in the workbook that stand beside what the chart draws, on its other sheets too. */
function undrawn({ model }: Book, chart: string): string {
  const areas = [...chart.matchAll(/<(?:\w+:)?f>([^<]*)</gu)].flatMap((m) =>
    decodeText(m[1] ?? "").replace(/^\(|\)$/gu, "").split(/,(?=(?:[^']*'[^']*')*[^']*$)/u).flatMap((ref) => {
      const [, quoted, plain, cells = ""] = /^(?:'((?:[^']|'')+)'|([^!']+))!(.+)$/u.exec(ref) ?? [];
      const range = parseA1(cells.replaceAll("$", ""));
      return !range.ok ? [] : [{ sheet: (quoted?.replaceAll("''", "'") ?? plain ?? "").toLowerCase(), range: range.range }];
    }),
  );
  return model.sheets
    .flatMap((s) => {
      const own = areas.filter((a) => a.sheet === s.name.toLowerCase());
      return s.cells.rowNumbers().flatMap((r) => s.cells.row(r).filter((c) => !own.some(({ range: a }) => r >= a.top && r <= a.bottom && c.at.col >= a.left && c.at.col <= a.right)).map((c) => shownText(c, model).shown.trim()));
    })
    .filter((t) => t !== "" && !HINT.test(t))
    .join(" | ");
}

/** The line that shows a chart, by where another part of the file names it. */
function shownAt(doc: OpenDocument, chart: PartName, lineAt: LineAt): string | null {
  for (const { name, xml } of packageParts(doc)) {
    const id = xml === null || name.endsWith(".rels") ? undefined : relationshipsOf(doc, name).find((r) => r.part === chart)?.id;
    const at = id === undefined ? -1 : (xml?.text.indexOf(`"${id}"`) ?? -1);
    const line = at < 0 ? null : lineAt(name, at);
    if (line !== null) return line;
  }
  return null;
}

export function chartBooksHeld(doc: OpenDocument, lineAt: LineAt): Held[] {
  return chartBooks(doc).flatMap(({ chart, part, bytes }): Held[] => {
    const opened = bookIn(bytes);
    if (!opened.ok) return [];
    const read = partXml(doc, chart);
    const line = shownAt(doc, chart, lineAt);
    const lines = line === null ? [] : [line];
    const left = (text: string, said: string): Held => ({ kind: "left_in_file", text, in: `${IN}, ${part.slice(1)}`, count: 1, lines, said });
    const beside = short(undrawn(opened.book, read?.ok === true ? read.xml.text : ""));
    const inside = bookHolds(opened.book).flatMap((h): Held[] => {
      if (h.kind === "name") return [{ ...h, lines, said: h.said.replace(/^The file/u, "The workbook behind a chart") }];
      if (h.kind === "comment") return [left(h.text, `The workbook behind a chart holds a comment by ${h.author === "" ? "nobody named" : h.author}: "${short(h.text)}".`)];
      if (h.kind === "path") return [{ ...h, lines, said: `The workbook behind a chart names ${h.path}.` }];
      return h.kind === "left_in_file" ? [left(h.text, h.said.replace(/^It keeps|^Its/u, (w) => (w === "Its" ? "The workbook behind a chart: its" : "The workbook behind a chart keeps")))] : [];
    });
    return [...inside, ...(beside === "" ? [] : [left(beside, `The workbook behind a chart holds cells that it does not draw: "${beside}".`)])];
  });
}
