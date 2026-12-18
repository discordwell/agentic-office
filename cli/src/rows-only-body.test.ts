// A new file whose body is rows from its first line saves as written: one table first in the document, and after it
// the empty paragraph Word ends a document with, which the receipt names. Its cells may hold a styled line, a heading
// or a list item, as a side-by-side translation lays them out. Directly and tracked: accepting all gives the table and
// that paragraph, rejecting all the file as it was.
import { readFileSync, rmSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import type { OpenDocument } from "@agentic-office/contracts";
import {
  acceptRevisions,
  DEFAULT_LIMITS,
  mainDocumentPart,
  mintInitialAnchors,
  openPackage,
  partXml,
  rejectRevisions,
  revisionsOf,
} from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const LAST = "the save wrote an empty paragraph after this table, since a document ends with one";

/** A new Word file whose body.md holds only `rows` above its end line, saved; the save's answer. */
async function savedNew(rows: readonly string[], track: boolean) {
  const file = written("Fair guide.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...rows, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

/** The body's blocks in order: "T" and a table's rows' words, "P" and a paragraph's words. */
function blocks(xml: string): string[] {
  const body = /<w:body>([\s\S]*)<\/w:body>/u.exec(xml)?.[1] ?? "";
  const words = (x: string): string =>
    [...x.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(" ");
  return [...body.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>|<w:p(?:\/>|[ >][\s\S]*?<\/w:p>)/gu)].map((m) =>
    m[0].startsWith("<w:tbl>") ? `T ${words(m[0])}` : `P ${words(m[0])}`.trimEnd(),
  );
}

/** The file's main part as accepting all or rejecting all leaves it. */
function decided(file: string, how: "accept" | "reject"): string {
  const r = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  let k = 0;
  const entropy = {
    bytes: (n: number) => new Uint8Array(n).map((_, i) => (i === n - 1 ? ++k : 0)),
  };
  const state = { doc: r.doc, anchors: mintInitialAnchors(r.doc, entropy) };
  const keys = revisionsOf(r.doc).entries.map((e) => e.key);
  const doc: OpenDocument = (
    how === "accept" ? acceptRevisions(state, keys) : rejectRevisions(state, keys)
  ).doc;
  const read = partXml(doc, mainDocumentPart(doc));
  return read?.ok === true ? read.xml.text : "";
}

/** The folder's row lines as written: no anchors, no computed ⟨…⟩, no header row's shading, no ↳ lines. */
const rowsRead = (file: string): string[] =>
  bodyLines(file)
    .filter((l) => /^\{[0-9a-z]{6}\} \|/u.test(l))
    .map((l) =>
      l
        .replace(/\{[0-9a-z]{6}\} /gu, "")
        .replace(/⟨[^⟩]*⟩ /gu, "")
        .replaceAll("[shaded D9D9D9] ", ""),
    );

interface Case {
  readonly name: string;
  readonly rows: readonly string[];
  readonly table: string;
}
const CASES: readonly Case[] = [
  { name: "one row of one cell", rows: ["| Box 1 |"], table: "T Box 1" },
  {
    name: "cells of a styled line between plain ones",
    rows: ["| Crate ¶ # Box 1 ¶ Class nets |", "| Crate ¶ [Title] Box 2 ¶ Class rope |"],
    table: "T Crate Box 1 Class nets Crate Box 2 Class rope",
  },
  {
    name: "two languages side by side, a title and a heading first",
    rows: [
      "| [Title] Fair guide | [Title] Guía de la feria |",
      "| # Hours | # Horas |",
      "| Bring a bag. | Lleve una bolsa. |",
    ],
    table: "T Fair guide Guía de la feria Hours Horas Bring a bag. Lleve una bolsa.",
  },
  {
    name: "two languages side by side, with list items",
    rows: ["| # Hours | # Horas |", "| - A hat | - Un sombrero |", "| - A coat | - Un abrigo |"],
    table: "T Hours Horas A hat Un sombrero A coat Un abrigo",
  },
];

describe("a new file whose body is rows from its first line", () => {
  for (const track of [false, true])
    for (const c of CASES)
      it(`saves ${c.name} as written, the table first${track ? ", tracked" : ""}`, async () => {
        const { file, out } = await savedNew(c.rows, track);
        expect(out.text).not.toMatch(/Not saved|batch overlap/u);
        expect(out.exit).toBe(0);
        expect(out.text).toContain(`body.md line 1: ${LAST}`);
        expect(rowsRead(file)).toEqual(c.rows);
        if (!track) {
          expect(blocks(mainXml(file))).toEqual([c.table, "P"]);
          return;
        }
        expect(blocks(decided(file, "accept"))).toEqual([c.table, "P"]);
        expect(blocks(decided(file, "reject"))).toEqual(["P"]);
      });
});
