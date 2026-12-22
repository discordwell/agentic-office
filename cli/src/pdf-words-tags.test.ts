// A new line on a page of a tagged PDF is an element of the file's structure tree, beside that of the line it follows,
// so a screen reader says it there and the page is still read by its tags.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { openPdf, pageTree, readStructTree } from "@agentic-office/service/core/pdf/read";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { limitOf } from "./limit.ts";
import { aoPorts } from "./ports.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { linesMade } from "./testing/printed-words.ts";

afterEach(removeCopies);

const said = (mark: string, x: number, y: number, text: string, size = 11): string =>
  `${mark} BDC BT /F1 ${size} Tf ${x} ${y} Td (${text}) Tj ET EMC`;
const element = (type: string, parent: number, kids: string): string =>
  `<< /Type /StructElem /S /${type} /P ${parent} 0 R /Pg 3 0 R /K ${kids} >>`;

/** A page whose content draws its foot and its second column first, and whose tags give the order to read it in. */
const tagged = (): string =>
  written(
    "Reeds.pdf",
    pdfBytes([
      "<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 6 0 R >>",
      "<< /Type /Pages /Kids [3 0 R 14 0 R] /Count 2 >>",
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /StructParents 0 /Resources << /Font << /F1 5 0 R >> >> >>",
      stream("", [
        said("/Artifact << /Type /Pagination >>", 290, 40, "Leaf 9"),
        said("/LBody << /MCID 3 >>", 90, 610, "Bring a line and a lead"),
        said("/H2 << /MCID 0 >>", 72, 720, "Where the reeds stand", 16),
        said("/P << /MCID 1 >>", 72, 690, "They were counted in the second week."),
        said("/P << /MCID 2 >>", 72, 560, "The sluice was shut all day."),
      ].join("\n")),
      "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
      "<< /Type /StructTreeRoot /K 7 0 R /ParentTree << /Nums [0 [8 0 R 9 0 R 12 0 R 11 0 R]] >> /ParentTreeNextKey 1 >>",
      element("Document", 6, "[8 0 R 9 0 R 10 0 R 12 0 R]"),
      element("H2", 7, "0"),
      element("P", 7, "1"),
      element("L", 7, "[13 0 R]"),
      element("LBody", 13, "3"),
      element("P", 7, "[2]"),
      element("LI", 10, "11 0 R"),
      "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << >> >>",
    ]),
  );

/** The file's tagged words in the order of its tags, each as the element that holds it and its text. */
async function tagsOf(file: string): Promise<string[]> {
  const ports = aoPorts({}, null, limitOf({}));
  try {
    const pdf = await openPdf(new Uint8Array(readFileSync(file)), ports.of("pdf").pdfium);
    if (!pdf.ok) throw new Error(`${file} does not open`);
    const tree = readStructTree(pdf.doc);
    const words = new Map<number, string>();
    for (const [k, page] of pageTree(pdf.doc).entries())
      for (const c of await pdf.engine.chars(k)) {
        const at = tree?.byPage.get(page.ref)?.get(c.mcid);
        if (at !== undefined) words.set(at, `${words.get(at) ?? ""}${c.ch.trim() === "" ? " " : c.ch}`);
      }
    pdf.engine.close();
    const typeOf = (k: number): string => {
      const e = tree?.elements[k];
      return e === undefined || e.type === "Document" ? "" : `${typeOf(e.parent)}/${e.type}`;
    };
    return [...words].sort(([a], [b]) => a - b).map(([k, text]) => `${typeOf(k)} ${text.replace(/\s+/gu, " ").trim()}`);
  } finally {
    await ports.close();
  }
}

const HAD = [
  "/H2 Where the reeds stand",
  "/P They were counted in the second week.",
  "/L/LI/LBody Bring a line and a lead",
  "/P The sluice was shut all day.",
];

const after = (line: RegExp, ...fresh: string[]) => (lines: string[]): string[] => lines.flatMap((l) => (line.test(l) ? [l, ...fresh] : [l]));

describe("a new line on a page of a tagged PDF", () => {
  it("is a paragraph beside the one it follows, and two are in their order", async () => {
    const file = tagged();
    expect(await tagsOf(file)).toEqual(HAD);
    const save = await linesMade(file, after(/second week/u, "Fewer than last year.", "Two beds are gone."));
    expect(save.exit).toBe(0);
    expect(await tagsOf(file)).toEqual([HAD[0], HAD[1], "/P Fewer than last year.", "/P Two beds are gone.", HAD[2], HAD[3]]);
  });

  it("stands after a list and not in it, and a heading takes the level of the one over it", async () => {
    const file = tagged();
    const save = await linesMade(file, after(/a lead/u, "# What to bring next time"));
    expect(save.exit).toBe(0);
    expect(await tagsOf(file)).toEqual([...HAD.slice(0, 3), "/H2 What to bring next time", HAD[3]]);
  });

  it("leaves the page read by its tags, its other lines as they were", async () => {
    const file = tagged();
    const lines = async (): Promise<string[]> => {
      await runAo(["open", file], {});
      return readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8").trimEnd().split("\n");
    };
    const before = await lines();
    await linesMade(file, after(/shut all day/u, "It opens at dawn."));
    expect(await lines()).toEqual(before.flatMap((l) => (l.includes("shut all day") ? [l, "It opens at dawn."] : [l])));
  });

  it("is in the tags of a page that had none, after those of the pages before it", async () => {
    const file = tagged();
    const save = await linesMade(file, (l) => [...l, "# Notes", "Nothing else was seen."], "02");
    expect(save.exit).toBe(0);
    expect(await tagsOf(file)).toEqual([...HAD, "/H2 Notes", "/P Nothing else was seen."]);
  });

  it("is in the tags of a new page put first, before those of the page after it, whatever that page draws first", async () => {
    const file = tagged();
    await runAo(["open", file], {});
    const order = join(`${file}.ao`, "page-order.md");
    writeFileSync(order, readFileSync(order, "utf8").replace(/^\{/mu, "new page\n{"));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const save = await linesMade(file, (l) => [...l, "# Contents", "Where the reeds stand | 2"]);
    expect(save.exit).toBe(0);
    expect(await tagsOf(file)).toEqual(["/H2 Contents", expect.stringMatching(/^\/P Where the reeds stand\.+2$/u), ...HAD]);
  });
});
