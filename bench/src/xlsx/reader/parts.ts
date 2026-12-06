// The parts a sheet relates to that this reader reads (ECMA-376 Part 1, MS-XLSX 2.1 for threaded comments): tables
// with their columns and formulas, notes, threaded comments and pivot tables with their cache's source. Each is
// reached by relationship type from the sheet, never by its path.
import type { XElement } from "../../reference/xml.ts";
import type { NoteRead, PivotRead, TableRead } from "./model.ts";
import type { Rel, XlsxPackage } from "./package.ts";
import { richText } from "./strings.ts";
import { at, canon, kid, kids, NS, num, rid, shape, textOf } from "./xml.ts";

const rootOf = (pkg: XlsxPackage, part: string | null): XElement | undefined =>
  part === null ? undefined : pkg.xml(part)?.doc.root;

const related = (rels: readonly Rel[], type: string): Rel[] =>
  rels.filter((r) => r.type === type && r.part !== null);

export function readTables(
  pkg: XlsxPackage,
  sheetRoot: XElement,
  rels: readonly Rel[],
): TableRead[] {
  const list = kid(sheetRoot, NS.main, "tableParts");
  const ids = list === undefined ? [] : kids(list, NS.main, "tablePart").map((p) => rid(p));
  return ids.flatMap((id) => {
    const rel = rels.find((r) => r.id === id);
    const t = rootOf(pkg, rel?.part ?? null);
    if (t === undefined) return [];
    const cols = kid(t, NS.main, "tableColumns");
    const filter = kid(t, NS.main, "autoFilter");
    const style = kid(t, NS.main, "tableStyleInfo");
    return [
      {
        name: at(t, "name") ?? "",
        displayName: at(t, "displayName") ?? at(t, "name") ?? "",
        ref: at(t, "ref") ?? "",
        headerRows: num(at(t, "headerRowCount"), 1),
        totalsRows: num(at(t, "totalsRowCount"), 0),
        columns: (cols === undefined ? [] : kids(cols, NS.main, "tableColumn")).map((c) => {
          const calc = kid(c, NS.main, "calculatedColumnFormula");
          const total = kid(c, NS.main, "totalsRowFormula");
          return {
            name: at(c, "name") ?? "",
            calculated: calc === undefined ? null : textOf(calc),
            totalsFormula: total === undefined ? null : textOf(total),
            totalsFunction: at(c, "totalsRowFunction") ?? null,
          };
        }),
        autoFilter: filter === undefined ? null : canon(shape(filter)),
        style: style === undefined ? "" : canon(shape(style)),
      },
    ];
  });
}

export function readNotes(
  pkg: XlsxPackage,
  rels: readonly Rel[],
  persons: ReadonlyMap<string, string>,
): NoteRead[] {
  const out: NoteRead[] = [];
  for (const rel of related(rels, "comments")) {
    const root = rootOf(pkg, rel.part);
    if (root === undefined) continue;
    const authors = kids(kid(root, NS.main, "authors") ?? root, NS.main, "author").map(textOf);
    for (const c of kids(kid(root, NS.main, "commentList") ?? root, NS.main, "comment")) {
      const text = kid(c, NS.main, "text");
      out.push({
        ref: at(c, "ref") ?? "",
        author: authors[num(at(c, "authorId"), -1)] ?? "",
        text: text === undefined ? { text: "", runs: null, phonetic: false } : richText(text),
        threaded: false,
      });
    }
  }
  for (const rel of related(rels, "threadedComment")) {
    const root = rootOf(pkg, rel.part);
    for (const c of root === undefined ? [] : kids(root, NS.tc, "threadedComment")) {
      const text = kid(c, NS.tc, "text");
      const person = at(c, "personId") ?? "";
      out.push({
        ref: at(c, "ref") ?? "",
        author: persons.get(person) ?? person,
        text: { text: text === undefined ? "" : textOf(text), runs: null, phonetic: false },
        threaded: true,
      });
    }
  }
  return out;
}

/** The workbook's person list (MS-XLSX 2.2.5): person id to display name. */
export function readPersons(pkg: XlsxPackage, workbookRels: readonly Rel[]): Map<string, string> {
  const out = new Map<string, string>();
  for (const rel of related(workbookRels, "person")) {
    const root = rootOf(pkg, rel.part);
    for (const p of root === undefined ? [] : kids(root, NS.tc, "person"))
      out.set(at(p, "id") ?? "", at(p, "displayName") ?? "");
  }
  return out;
}

export function readPivots(pkg: XlsxPackage, rels: readonly Rel[]): PivotRead[] {
  return related(rels, "pivotTable").flatMap((rel) => {
    const root = rootOf(pkg, rel.part);
    if (root === undefined || rel.part === null) return [];
    const cache = related(pkg.rels(rel.part), "pivotCacheDefinition")[0];
    const source = kid(
      kid(rootOf(pkg, cache?.part ?? null), NS.main, "cacheSource"),
      NS.main,
      "worksheetSource",
    );
    const sheet = at(source, "sheet");
    const ref = at(source, "ref");
    return [
      {
        name: at(root, "name") ?? "",
        location: at(kid(root, NS.main, "location"), "ref") ?? "",
        source:
          at(source, "name") ??
          (ref === undefined ? "" : sheet === undefined ? ref : `${sheet}!${ref}`),
      },
    ];
  });
}
