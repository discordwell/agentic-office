// ao new <file.docx> --from <file.pdf>: an address keeps a line a line on a page where nothing else starts at its
// margin and shows how far a line goes: the page's list does. A paragraph set as narrow is a paragraph.
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordFactsOf } from "./testing/pdf-word.ts";

afterAll(removeCopies);
const MS = 120_000;

const LIST = ["Bring the boat round to the lower landing before the tide turns, and tie it at both ends of it.", "Count the oars."];

/** The Word file's paragraphs that are no list's, from a page of a title, `lines` 13 pt apart and a list. */
async function made(name: string, lines: readonly string[]): Promise<string[]> {
  const pdf = written(name, drawnPdf([[
    words(72, 80, "In June", "B 18"),
    ...lines.map((l, k) => words(72, 120 + 13 * k, l, "F 11")),
    ...LIST.flatMap((l, k) => [words(80, 200 + 14 * k, `${k + 1}.`, "F 11"), words(98, 200 + 14 * k, l, "F 11")]),
  ]]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return wordFactsOf(docx).paragraphs.flatMap((p) => (p.level === null ? [p.text] : []));
}

it("an address's lines of about one length are a paragraph each", async () => {
  const address = ["Boats and Oars for Hire", "Lower Landing, Shed 2", "14 Cobbled Path North", "Open 9 to 5 in Summer"];
  expect(await made("landing.pdf", address)).toEqual(["In June", ...address]);
}, MS);

it("a paragraph set in less than half the page's width is one paragraph", async () => {
  const wrapped = ["The boats are kept in the long", "shed from October on, and the", "key hangs with the keeper until", "the ice is off."];
  expect(await made("shed.pdf", wrapped)).toEqual(["In June", wrapped.join(" ")]);
}, MS);
