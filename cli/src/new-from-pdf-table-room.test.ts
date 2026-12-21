// ao new <file.docx> --from <file.pdf>: the room the PDF leaves above and below a table stands in the Word file too, as
// the space after of the line above and the space before of the line below, since a Word table has none of its own. The
// pages are drawn here by hand in Helvetica, whose descenders reach 0.21 of its size and ascenders 0.72 to 0.93.
import { describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { mainXml } from "./testing/word.ts";

const MS = 120_000;
const TOP = 600;
const ROW = 18;
const ROWS = [
  ["Sort", "Count"],
  ["Bobbin", "12"],
  ["Thimble", "7"],
  ["Bodkin", "3"],
];

/** A Letter page: text lines at their baselines, and a ruled or open table of sewing things whose top edge is at 600 pt. */
function page(texts: readonly { y: number; size: number; text: string }[], ruled: boolean): Uint8Array {
  const ops = texts.map((t) => `BT /F ${t.size} Tf 72 ${t.y} Td (${t.text}) Tj ET`);
  ROWS.forEach((cells, r) => {
    const top = TOP - r * ROW;
    if (ruled) ops.push(`q 0.5 w 0 G 72 ${top - ROW} 200 ${ROW} re S Q`);
    ops.push(`BT /F 10 Tf 76 ${top - 13} Td (${cells[0]}) Tj ET`, `BT /F 10 Tf 230 ${top - 13} Td (${cells[1]}) Tj ET`);
  });
  if (ruled) ops.push(`q 0.5 w 0 G 200 ${TOP - ROWS.length * ROW} m 200 ${TOP} l S Q`);
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F 5 0 R >> >> >>",
    stream("", ops.join("\n")),
    "<< /Type /Font /Sub#74ype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);
}

/** The space, in points, the paragraph holding `words` has of its own on that side; null for none. */
function own(xml: string, words: string, side: "before" | "after"): number | null {
  const p = [...xml.matchAll(/<w:p\b(?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)].find((m) => m[0].includes(words))?.[0] ?? "";
  expect(p, `no paragraph holds "${words}"`).not.toBe("");
  const twips = new RegExp(`<w:spacing [^>]*w:${side}="(\\d+)"`, "u").exec(p)?.[1];
  return twips === undefined ? null : Number(twips) / 20;
}

const from =
  (low: number, high: number) =>
  (points: number | null): boolean =>
    points !== null && points >= low && points <= high;

async function made(name: string, pdf: Uint8Array): Promise<string> {
  const source = written(`${name}.pdf`, pdf);
  const docx = source.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", source], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const xml = mainXml(docx);
  expect(xml.match(/<w:tbl>/gu)).toHaveLength(1);
  return xml;
}

const TITLE = { y: 720, size: 18, text: "What the sewing box holds" };
const BOTTOM = TOP - ROWS.length * ROW;

describe.each([true, false])("a table, ruled %s, with room around it", (ruled) => {
  it("keeps the room under the paragraph above and over the paragraph below", async () => {
    const xml = await made(
      `box-${ruled ? "ruled" : "open"}`,
      page(
        [
          TITLE,
          { y: 672, size: 10, text: "All of it goes back in the box at dusk, and the" },
          { y: 660, size: 10, text: "list below is counted on the first day of each month." },
          { y: 642, size: 10, text: "What is lent out is written in the lid of the box." },
          { y: BOTTOM - 40, size: 10, text: "The lid is wiped once the thing is back, and never" },
          { y: BOTTOM - 52, size: 10, text: "before, so that nobody has to ask twice where it is." },
          { y: BOTTOM - 70, size: 10, text: "What is lost is bought new out of the tea money." },
        ],
        ruled,
      ),
    );
    // From the last line's descenders, 2 pt under 642, to the table's top at 600; from its foot to the next capitals.
    expect(own(xml, "written in the lid", "after")).toSatisfy(from(36, 42));
    expect(own(xml, "lid is wiped", "before")).toSatisfy(from(27, 33));
  }, MS);
});

describe("a table with the usual room around it", () => {
  it("gives the line above it no space of its own, and the line below the usual one", async () => {
    const xml = await made(
      "box-usual",
      page(
        [
          TITLE,
          { y: 650, size: 10, text: "All of it goes back in the box at dusk, and the" },
          { y: 638, size: 10, text: "list below is counted on the first day of each month." },
          { y: 620, size: 10, text: "What is lent out is written in the lid of the box." },
          { y: 608, size: 10, text: "The lid is stood open where all can read it." },
          { y: BOTTOM - 16, size: 10, text: "The lid is wiped once the thing is back, and never" },
          { y: BOTTOM - 28, size: 10, text: "before, so that nobody has to ask twice where it is." },
        ],
        true,
      ),
    );
    expect(own(xml, "lid is stood", "after")).toBeNull();
    expect(own(xml, "lid is wiped", "before")).toSatisfy(from(4, 8));
  }, MS);
});
