// ao new <file.docx> --from <file.pdf>: a word parted by a hyphen at a line's end is whole in the Word file where the
// PDF has it whole elsewhere, keeps its hyphen where it has it so elsewhere, and one that stands nowhere else is judged
// by its halves and named. The lines are set to one width, as a program that parts words sets them.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, mainDocumentPart, openPackage, partXml } from "@agentic-office/service/core";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, inAny, widthInAny } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterAll(removeCopies);
const MS = 120_000;
const WIDE = 260;

/** A paragraph's lines from `down` points under the page's top, each but the last spread to one width. */
const paragraph = (down: number, lines: readonly string[]): string[] =>
  lines.flatMap((line, k) => {
    const parts = line.split(" ");
    const letters = parts.reduce((w, p) => w + widthInAny(p), 0);
    const gap = k === lines.length - 1 ? 3.3 : (WIDE - letters) / (parts.length - 1);
    let x = 72;
    return parts.map((p) => {
      const at = x;
      x += widthInAny(p) + gap;
      return inAny(at, down + 14 * k, p);
    });
  });

/** The Word file's paragraphs, a hyphen that shows only at a line's end as "|". */
function paragraphs(docx: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(docx)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, mainDocumentPart(opened.doc));
  if (read?.ok !== true) throw new Error("no main part");
  return [...read.xml.text.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)]
    .map(([p]) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>|<w:softHyphen\/>/gu)].map((m) => m[1] ?? "|").join(""))
    .filter((t) => t !== "");
}

it("makes a word parted at a line's end whole, and keeps the hyphen that is the word's own", async () => {
  const pdf = written(
    "quay.pdf",
    drawnPdf([
      [
        ...paragraph(90, [
          "From the first of March the office will pro-",
          "vide a berth for each boat, and in the long-",
          "term plan the north quay is kept for lar-",
          "ger boats of ten metres, both for the short-",
          "and long-term guests, from April until mid-",
          "June. The drop-in crane is not for boats of 10-",
          "12 metres, and the gate there stays well-",
          "lit all night for those who come in late.",
        ]),
        ...paragraph(230, [
          "We provide water as well at each berth. The",
          "long-term fee is paid by the month, and a lit",
          "lamp marks the end of the quay.",
        ]),
        ...paragraph(300, [
          "The books of the first year show the day-",
          "to-day work of the office, and those of 2002\u2013",
          "2004 are still with the printer.",
        ]),
      ],
    ]),
  );
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const made = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(made.exit, made.text).toBe(0);
  expect(paragraphs(docx)).toEqual([
    "From the first of March the office will provide a berth for each boat, and in the long-term plan the north quay is kept for lar|ger boats of ten metres, both for the short- and long-term guests, from April until mid-June. The drop-in crane is not for boats of 10-12 metres, and the gate there stays well-lit all night for those who come in late.",
    "We provide water as well at each berth. The long-term fee is paid by the month, and a lit lamp marks the end of the quay.",
    "The books of the first year show the day-to-day work of the office, and those of 2002\u20132004 are still with the printer.",
  ]);
  expect(made.text).toContain('for you to check: page 1 "larger", "well-lit" and "day-to-day".');
  expect(made.text).not.toContain("Lost:");
}, MS);

it("counts no half of a word as lost where another word of the page starts as it does", async () => {
  const pdf = written(
    "charts.pdf",
    drawnPdf([
      paragraph(90, [
        "The old charts give the depth in feet, and to con-",
        "vert them the office has a table. The conver-",
        "sion is right to the inch.",
      ]),
    ]),
  );
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const made = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(made.text).not.toContain("Lost:");
  expect(made.exit).toBe(0);
  expect(paragraphs(docx)).toEqual([
    "The old charts give the depth in feet, and to con|vert them the office has a table. The conver|sion is right to the inch.",
  ]);
}, MS);

it("joins the halves of a word though a wide gap in its line stands before the first", async () => {
  const first = "The bylaws were read in May.";
  const pdf = written(
    "bylaws.pdf",
    drawnPdf([
      [
        inAny(72, 90, first),
        inAny(72 + widthInAny(first) + 20, 90, "They are kept at the har-"),
        ...paragraph(104, ["bour office, where they may be read on any day of the week but Sunday."]),
        ...paragraph(132, ["The office opens at nine and shuts at four, and at noon on Saturday."]),
      ],
    ]),
  );
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const made = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(made.exit, made.text).toBe(0);
  expect(paragraphs(docx).join(" ")).toBe(
    "The bylaws were read in May. They are kept at the har|bour office, where they may be read on any day of the week but Sunday. The office opens at nine and shuts at four, and at noon on Saturday.",
  );
}, MS);
