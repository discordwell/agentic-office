// A new section break written between paragraphs and tables a save makes saves, each section with the page setup its
// line gives, directly and tracked: accepting all gives the sections, rejecting all the file as it was. Only a break with
// nothing after it is refused, on its own line.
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
import { editBody, inserted, removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

/** A new Word file whose body.md holds `lines` above its end line, saved; the save's answer. */
async function savedNew(lines: readonly string[], track: boolean) {
  const file = written("Bins.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [...lines, ...ls.filter((l) => l.includes("⟦end of the document⟧"))]);
  const out = await runAo(["save", file, ...(track ? ["--track"] : [])], {});
  return { file, out };
}

/**
 * The body in order: "P" and a paragraph's words, "T" and a table's words, "S" and the page of a section a
 * paragraph ends, "E" and the page of the body's last section.
 */
function shape(xml: string): string[] {
  const body = /<w:body>([\s\S]*)<\/w:body>/u.exec(xml)?.[1] ?? "";
  const words = (x: string): string =>
    [...x.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(" ");
  const page = (x: string): string => (/w:orient="landscape"/u.test(x) ? "landscape" : "portrait");
  const parts =
    /<w:tbl>[\s\S]*?<\/w:tbl>|<w:p(?:\/>|[ >][\s\S]*?<\/w:p>)|<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu;
  return [...body.matchAll(parts)].map(([x]) =>
    x.startsWith("<w:tbl>")
      ? `T ${words(x)}`
      : x.startsWith("<w:sectPr")
        ? `E ${page(x)}`
        : x.includes("<w:sectPr")
          ? `S ${page(x)}`
          : `P ${words(x)}`.trimEnd(),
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

interface Case {
  readonly name: string;
  readonly lines: readonly string[];
  readonly body: readonly string[];
}
const CASES: readonly Case[] = [
  {
    name: "between two tables, the first section landscape",
    lines: [
      "Bins",
      "| Tin | Shelf |",
      "| Oil | Two |",
      "[landscape] ⟦section break · next page⟧",
      "| Rope | Shed |",
      "| Net | Loft |",
    ],
    body: [
      "P Bins",
      "T Tin Shelf Oil Two",
      "S landscape",
      "T Rope Shed Net Loft",
      "P",
      "E portrait",
    ],
  },
  {
    name: "between a paragraph and a table",
    lines: ["Bins", "⟦section break · next page⟧", "| Rope | Shed |", "| Net | Loft |", "After."],
    body: ["P Bins", "S portrait", "T Rope Shed Net Loft", "P After.", "E portrait"],
  },
  {
    name: "between two tables, the first first in the document",
    lines: ["| Tin | Shelf |", "⟦section break · next page⟧", "| Rope | Shed |"],
    body: ["T Tin Shelf", "S portrait", "T Rope Shed", "P", "E portrait"],
  },
];

describe("a new section break beside a new table", () => {
  for (const track of [false, true])
    for (const c of CASES)
      it(`saves ${c.name}${track ? ", tracked" : ""}`, async () => {
        const { file, out } = await savedNew(c.lines, track);
        expect(out.text).not.toMatch(/Not saved/u);
        expect(out.exit).toBe(0);
        expect(out.text).toContain("section break added");
        if (!track) {
          expect(shape(mainXml(file))).toEqual(c.body);
          return;
        }
        expect(shape(decided(file, "accept"))).toEqual(c.body);
        expect(shape(decided(file, "reject"))).toEqual(["P", "E portrait"]);
      });

  it("saves after the last paragraph of a file, with a new table after it", async () => {
    const p = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
    const file = wordFile("Shed.docx", `${p("One.")}${p("Two.")}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, inserted("Two.", "[landscape] ⟦section break · next page⟧", "| Rope | Shed |"));
    const out = await runAo(["save", file], {});
    expect(out.text).not.toMatch(/Not saved/u);
    expect(shape(mainXml(file))).toEqual([
      "P One.",
      "P Two.",
      "S landscape",
      "T Rope Shed",
      "P",
      "E portrait",
    ]);
  });

  it("saves two in one save, one over the table and one under it, each starting the next as it says", async () => {
    const lines = [
      "Bins",
      "Oil and tin stand left, rope and net right.",
      "[2 columns] ⟦section break · continuous⟧",
      "| Rope | Shed |",
      "⟦section break · next page⟧",
      "After.",
    ];
    const { file, out } = await savedNew(lines, false);
    expect(out.text).not.toMatch(/Not written/u);
    const sections = [...mainXml(file).matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/gu)].map(([x]) => ({
      columns: /<w:cols [^>]*w:num="(\d)"/u.exec(x)?.[1] ?? "1",
      start: /<w:type w:val="(\w+)"/u.exec(x)?.[1] ?? "nextPage",
    }));
    expect(sections).toEqual([
      { columns: "2", start: "nextPage" },
      { columns: "1", start: "continuous" },
      { columns: "1", start: "nextPage" },
    ]);
  });

  it("is refused on its own line when nothing comes after it", async () => {
    const lines = ["Bins", "| Tin | Shelf |", "⟦section break · next page⟧"];
    const { out } = await savedNew(lines, false);
    expect(out.exit).toBe(1);
    expect(out.text).toContain("body.md line 3: A section break needs lines after it");
  });
});
