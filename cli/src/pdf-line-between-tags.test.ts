// A new entry, row or point put between two on a page of a tagged PDF is tagged as they are: an entry in its list with
// its link's element, a row with its cells in its table, and what the page draws outside its tags, as an entry's dots,
// stays outside them. And a page put into a file names the contents list that has no entry for it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { arrayOf, dictOf, nameOf, numOf, refOf, type ObjectDoc, type PdfValue } from "@agentic-office/service/core/pdf/objects";
import { at, catalogOf, openPdf, resolve } from "@agentic-office/service/core/pdf/read";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { limitOf } from "./limit.ts";
import { aoPorts } from "./ports.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { linesMade } from "./testing/printed-words.ts";

afterEach(removeCopies);

const at11 = (x: number, y: number, words: string): string => `BT /F1 11 Tf ${x} ${y} Td (${words}) Tj ET`;
const said = (type: string, mcid: number, x: number, y: number, words: string): string => `/${type} << /MCID ${mcid} >> BDC ${at11(x, y, words)} EMC`;
const dots = (x: number, y: number): string => `/Artifact BMC ${at11(x, y, ".".repeat(Math.floor((530 - x) / 3.058)))} EMC`;
const element = (type: string, parent: number, kids: string): string => `<< /Type /StructElem /S /${type} /P ${parent} 0 R /Pg 3 0 R /K ${kids} >>`;
const link = (y: number, page: number, key: number): string =>
  `<< /Type /Annot /Subtype /Link /Rect [72 ${y - 3} 540 ${y + 9}] /Dest [${page} 0 R /XYZ 0 792 0] /StructParent ${key} >>`;
const blank = (words: string): string => `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${words} 0 R /Resources << /Font << /F1 5 0 R >> >> >>`;

/** A page with a contents list of two entries, a table of two rows and a list of two points, and the entries' pages. */
const tagged = (): string =>
  written(
    "Tandem yard.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 6 0 R >>",
      "<< /Type /Pages /Kids [3 0 R 7 0 R 8 0 R] /Count 3 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /StructParents 0 /Annots [11 0 R 12 0 R] /Resources << /Font << /F1 5 0 R >> >> >>",
      stream("", [
        said("Link", 0, 72, 700, "The season"), dots(130, 700), said("Link", 1, 533.9, 700, "2"),
        said("Link", 2, 72, 680, "Money"), dots(112, 680), said("Link", 3, 533.9, 680, "3"),
        said("TD", 4, 72, 600, "Low tandem"), said("TD", 5, 300, 600, "41"),
        said("TD", 6, 72, 580, "Racing pair"), said("TD", 7, 300, 580, "18"),
        said("TD", 8, 72, 560, "Trailer"), said("TD", 9, 300, 560, "162"),
        said("Lbl", 10, 72, 500, "\\225"), said("LBody", 11, 90, 500, "Four more seats"),
        said("Lbl", 12, 72, 480, "\\225"), said("LBody", 13, 90, 480, "New locks"),
      ].join("\n")),
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      "<< /Type /StructTreeRoot /K 13 0 R /ParentTree << /Nums [0 [16 0 R 16 0 R 18 0 R 18 0 R 21 0 R 22 0 R 24 0 R 25 0 R 27 0 R 28 0 R 31 0 R 32 0 R 34 0 R 35 0 R] 1 16 0 R 2 18 0 R] >> /ParentTreeNextKey 3 >>",
      blank("9"),
      blank("10"),
      stream("", at11(72, 700, "The season")),
      stream("", at11(72, 700, "Money")),
      link(700, 7, 1),
      link(680, 8, 2),
      element("Document", 6, "[14 0 R 19 0 R 29 0 R]"),
      element("TOC", 13, "[15 0 R 17 0 R]"),
      element("TOCI", 14, "[16 0 R]"),
      element("Link", 15, "[0 1 << /Type /OBJR /Obj 11 0 R >>]"),
      element("TOCI", 14, "[18 0 R]"),
      element("Link", 17, "[2 3 << /Type /OBJR /Obj 12 0 R >>]"),
      element("Table", 13, "[20 0 R 23 0 R 26 0 R]"),
      element("TR", 19, "[21 0 R 22 0 R]"),
      element("TD", 20, "4"),
      element("TD", 20, "5"),
      element("TR", 19, "[24 0 R 25 0 R]"),
      element("TD", 23, "6"),
      element("TD", 23, "7"),
      element("TR", 19, "[27 0 R 28 0 R]"),
      element("TD", 26, "8"),
      element("TD", 26, "9"),
      element("L", 13, "[30 0 R 33 0 R]"),
      element("LI", 29, "[31 0 R 32 0 R]"),
      element("Lbl", 30, "10"),
      element("LBody", 30, "11"),
      element("LI", 29, "[34 0 R 35 0 R]"),
      element("Lbl", 33, "12"),
      element("LBody", 33, "13"),
    ]),
  );

/** The tree of the first page as nested brackets, each element with its words and "link" for a link's annotation whose own number leads back to it. */
async function treeOf(file: string): Promise<string> {
  const ports = aoPorts({}, null, limitOf({}));
  try {
    const pdf = await openPdf(new Uint8Array(readFileSync(file)), ports.of("pdf").pdfium);
    if (!pdf.ok) throw new Error(`${file} does not open`);
    const { doc } = pdf;
    const words = new Map<number, string>();
    for (const c of await pdf.engine.chars(0)) if (c.mcid >= 0) words.set(c.mcid, `${words.get(c.mcid) ?? ""}${c.ch.trim() === "" ? " " : c.ch}`);
    pdf.engine.close();
    const root = at(doc, catalogOf(doc), "StructTreeRoot");
    const nums = arrayOf(at(doc, at(doc, root, "ParentTree"), "Nums")) ?? [];
    const parent = (key: number): PdfValue | undefined => nums[nums.findIndex((v, k) => k % 2 === 0 && numOf(v) === key) + 1];
    return say(doc, at(doc, root, "K"), { words, parent, ref: null });
  } finally {
    await ports.close();
  }
}
interface Saying {
  readonly words: ReadonlyMap<number, string>;
  readonly parent: (key: number) => PdfValue | undefined;
  readonly ref: string | null;
}
function say(doc: ObjectDoc, v: PdfValue | null, s: Saying): string {
  if (v === null) return "";
  if (v.t === "num") return (s.words.get(v.v) ?? "").trim();
  const d = dictOf(resolve(doc, v));
  const kids = arrayOf(resolve(doc, v)) ?? (d === null ? [] : (arrayOf(at(doc, v, "K")) ?? [d.get("K") ?? null]));
  if (d === null) return kids.map((k) => say(doc, k, s)).join(" ");
  if (nameOf(d.get("Type")) === "OBJR") return refOf(s.parent(numOf(at(doc, at(doc, v, "Obj"), "StructParent")) ?? -1)) === s.ref ? "link" : "a link astray";
  return `${nameOf(d.get("S")) ?? ""}(${kids.map((k) => say(doc, k, { ...s, ref: refOf(v) ?? s.ref })).join(" ")})`;
}

const HAD = {
  toc: "TOCI(Link(The season 2 link)) TOCI(Link(Money 3 link))",
  table: "TR(TD(Low tandem) TD(41)) TR(TD(Racing pair) TD(18)) TR(TD(Trailer) TD(162))",
  list: "LI(Lbl(•) LBody(Four more seats)) LI(Lbl(•) LBody(New locks))",
};
const tree = ({ toc, table, list }: typeof HAD): string => `Document(TOC(${toc}) Table(${table}) L(${list}))`;
const after = (line: string, fresh: string) => (lines: string[]): string[] => lines.flatMap((l) => (l.startsWith(line) ? [l, fresh] : [l]));

describe("a new line between two on a page of a tagged PDF", () => {
  it("is an entry of its contents list, with its own link's element", async () => {
    const file = tagged();
    expect(await treeOf(file)).toBe(tree(HAD));
    expect((await linesMade(file, after("The season", "Machines | 3"))).exit).toBe(0);
    expect(await treeOf(file)).toBe(tree({ ...HAD, toc: "TOCI(Link(The season 2 link)) TOCI(Link(Machines 3 link)) TOCI(Link(Money 3 link))" }));
  });

  it("is a row of its table, with its cells", async () => {
    const file = tagged();
    expect((await linesMade(file, (ls) => ls.map((l) => l.replace("41 · ", "41 · Child seat | 7 · ")))).exit).toBe(0);
    expect(await treeOf(file)).toBe(tree({ ...HAD, table: "TR(TD(Low tandem) TD(41)) TR(TD(Child seat) TD(7)) TR(TD(Racing pair) TD(18)) TR(TD(Trailer) TD(162))" }));
  });

  it("is a point of its list, with its mark", async () => {
    const file = tagged();
    expect((await linesMade(file, after("• Four", "• A lamp"))).exit).toBe(0);
    expect(await treeOf(file)).toBe(tree({ ...HAD, list: "LI(Lbl(•) LBody(Four more seats)) LI(Lbl(•) LBody(A lamp)) LI(Lbl(•) LBody(New locks))" }));
  });
});
