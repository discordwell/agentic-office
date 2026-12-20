// A tracked change of a table's own properties as a saved file holds it, read for the tests: the w:tblPrChange in the
// table's w:tblPr, and, as Word writes the change it counts, a w:trPrChange last in each row's w:trPr and a
// w:tcPrChange last in each cell's w:tcPr, all of the table's author and date. A row or cell that is itself a pending
// insertion goes with its insertion and needs none. Rows and cells are the table's own, through content controls and
// custom XML, not those of a table in a cell. Also the file after its table's one change is decided, and how many
// pending changes ao bring counts in it.
import { readFileSync } from "node:fs";
import { expect } from "vitest";
import type { OpenDocument } from "@agentic-office/contracts";
import {
  attr,
  child,
  children,
  decideRevisions,
  DEFAULT_LIMITS,
  elementRange,
  mainDocumentPart,
  mintInitialAnchors,
  nameElements,
  openPackage,
  partXml,
  revisionsOf,
  tokenizeXml,
  TOKEN,
  type Named,
} from "@agentic-office/service/core";
import { runAo } from "../cli.ts";
import { copied } from "./files.ts";

export interface TableChange {
  readonly author: string;
  readonly date: string;
  readonly rows: number;
  readonly cells: number;
  /** The rows and cells without the change, as "row 2" and "row 2 cell 3", from 1. */
  readonly missing: readonly string[];
}

const WRAPPERS = new Set(["w:sdt", "w:sdtContent", "w:customXml"]);

function named(xml: string): Named {
  const read = tokenizeXml(xml);
  if (!read.ok) throw new Error(read.fault.detail);
  return nameElements(read.tokens);
}

/** Every table of the part, in document order, a table in a cell after the table that holds it. */
const tablesOf = (n: Named): number[] =>
  Array.from({ length: n.t.count }, (_, i) => i).filter(
    (i) => n.name[i] === "w:tbl" && n.t.kind[i] === TOKEN.start,
  );

/** The elements named `name` among `el`'s children, through content controls and custom XML. */
function through(n: Named, el: number, name: string): number[] {
  return children(n, el).flatMap((c) =>
    n.name[c] === name ? [c] : WRAPPERS.has(n.name[c] ?? "") ? through(n, c, name) : [],
  );
}

/** Whether properties element `props` ends with a `change` of this author and date. */
function endsWithChange(n: Named, props: number, change: string, stamp: string): boolean {
  const last = children(n, props).at(-1);
  return (
    last !== undefined &&
    n.name[last] === change &&
    `${attr(n, last, "w", "author") ?? ""}|${attr(n, last, "w", "date") ?? ""}` === stamp
  );
}

/** Each table of `xml` whose own w:tblPr holds a w:tblPrChange, in document order. */
export function tableChanges(xml: string): TableChange[] {
  const n = named(xml);
  const out: TableChange[] = [];
  for (const tbl of tablesOf(n)) {
    const change = child(n, child(n, tbl, "w:tblPr"), "w:tblPrChange");
    if (change < 0) continue;
    const author = attr(n, change, "w", "author") ?? "";
    const date = attr(n, change, "w", "date") ?? "";
    const stamp = `${author}|${date}`;
    const missing: string[] = [];
    let cells = 0;
    const rows = through(n, tbl, "w:tr");
    rows.forEach((tr, r) => {
      const trPr = child(n, tr, "w:trPr");
      const inserted = trPr >= 0 && child(n, trPr, "w:ins") >= 0;
      if (!inserted && (trPr < 0 || !endsWithChange(n, trPr, "w:trPrChange", stamp)))
        missing.push(`row ${r + 1}`);
      through(n, tr, "w:tc").forEach((tc, k) => {
        cells++;
        const tcPr = child(n, tc, "w:tcPr");
        const fresh = inserted || (tcPr >= 0 && child(n, tcPr, "w:cellIns") >= 0);
        if (!fresh && (tcPr < 0 || !endsWithChange(n, tcPr, "w:tcPrChange", stamp)))
          missing.push(`row ${r + 1} cell ${k + 1}`);
      });
    });
    out.push({ author, date, rows: rows.length, cells, missing });
  }
  return out;
}

/**
 * Each table's own properties with no change in them, as markup: its w:tblPr's, then each row's w:tblPrEx's where it
 * has one, its w:trPr's and each of its cells' w:tcPr's, "" where there is none, the rows and cells as tableChanges
 * reads them.
 */
export function tableProps(xml: string): string[][] {
  const n = named(xml);
  const own = (el: number, props: string): string => {
    const pr = child(n, el, props);
    return children(n, pr)
      .filter((c) => n.name[c] !== `${props}Change`)
      .map((c) => {
        const r = elementRange(n.t, c);
        return n.t.source.slice(r.from, r.to);
      })
      .join("");
  };
  return tablesOf(n).map((tbl) => [
    own(tbl, "w:tblPr"),
    ...through(n, tbl, "w:tr").flatMap((tr) => [
      ...(child(n, tr, "w:tblPrEx") < 0 ? [] : [own(tr, "w:tblPrEx")]),
      own(tr, "w:trPr"),
      ...through(n, tr, "w:tc").map((tc) => own(tc, "w:tcPr")),
    ]),
  ]);
}

/** The file's main part after accepting or rejecting the one pending change of its table, by its key. */
export function decided(file: string, choice: "accept" | "reject"): string {
  const r = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  let k = 0;
  const entropy = {
    bytes: (n: number) => new Uint8Array(n).map((_, i) => (i === n - 1 ? ++k : 0)),
  };
  const state = { doc: r.doc, anchors: mintInitialAnchors(r.doc, entropy) };
  const [change, ...more] = revisionsOf(r.doc).entries.filter((e) => e.kind === "table_format");
  expect(change).toBeDefined();
  expect(more).toEqual([]);
  if (change === undefined) return "";
  const d = decideRevisions(state, [change.key], choice);
  if (!d.ok) throw new Error(`${choice}: ${d.shape}`);
  const doc: OpenDocument = d.state.doc;
  const read = partXml(doc, mainDocumentPart(doc));
  return read?.ok === true ? read.xml.text : "";
}

/** How many pending changes ao bring says the file holds, and whose, bringing a copy of the file itself. */
export async function heldBy(file: string): Promise<string> {
  const said = await runAo(["bring", file, copied(file, "copy.docx")], {});
  return /now holds (.*?) and/u.exec(said.text)?.[1] ?? said.text;
}
