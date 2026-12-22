// Words on a layer that a PDF opens with switched off neither show nor print: the folder's page text, the notes and a Word
// file made from the PDF go by the page as a viewer shows it, and the folder's guide names the layer with its words.
import { appendFileSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const held = (name: string, words: string, y: number): string =>
  `/OC /${name} BDC BT /F1 12 Tf 72 ${y} Td (${words}) Tj ET EMC`;

/** One page of "Ferry times" with the lines of two layers, named so, the first switched off. */
const ferries = (off: string, on: string): Uint8Array =>
  textPdf(
    [
      {
        lines: ["Ferry times"],
        draw: [held("Old", "Boats leave at nine.", 600), held("New", "Boats leave at ten.", 560)].join("\n"),
        resources: " /Properties << /Old 6 0 R /New 7 0 R >>",
      },
    ],
    " /OCProperties << /OCGs [6 0 R 7 0 R] /D << /Order [6 0 R 7 0 R] /OFF [6 0 R] >> >>",
    [`<< /Type /OCG /Name ${off} >>`, `<< /Type /OCG /Name ${on} >>`],
  );

/** The folder's guide and page 1's lines. */
async function opened(bytes: Uint8Array): Promise<{ file: string; said: string; lines: string[] }> {
  const file = besides({ "ferries.pdf": bytes })["ferries.pdf"] ?? "";
  const said = await runAo(["open", file], {});
  const page = readFileSync(join(`${file}.ao`, "pages", "01.md"), "utf8");
  return { file, said: said.text, lines: page.trim().split("\n").slice(1) };
}

const HOLDS =
  "What such a layer holds does not show or print, but it is in the file, and anyone can switch it on in a viewer's list of layers.";

it("reads a page without the words of a layer that is off, and says which layer holds them", async () => {
  // The layer's name in UTF-16, "Été 2031".
  const { file, said, lines } = await opened(ferries("<FEFF00C9007400E900200032003000330031>", "(This year)"));
  expect(lines).toEqual(["Ferry times", "Boats leave at ten."]);
  expect(said).toContain(`Switched off: the layer "Été 2031" on page 1 ("Boats leave at nine."). ${HOLDS} Its words are not in pages/.`);

  appendFileSync(join(`${file}.ao`, "notes.md"), '\non page 1 "Boats leave at nine.": Still so?\non page 1 "Boats leave at ten.": Every day?\n');
  const saved = await runAo(["save", file], {});
  expect(saved.text).toContain('a note added on page 1, on "Boats leave at ten."');
  expect(saved.text).not.toContain('a note added on page 1, on "Boats leave at nine."');
});

it("leaves those words out of a Word file made from the PDF, and says so", async () => {
  const { file } = await opened(ferries("(Last year)", "(This year)"));
  const made = join(dirname(file), "ferries.docx");
  const said = await runAo(["new", made, "--from", file], {});
  expect(said.text).toContain("Left out, as the PDF does not show it: text on a layer that is switched off on page 1 (17 characters).");
  const body = readFileSync(join(`${made}.ao`, "body.md"), "utf8");
  expect(body).toContain("Boats leave at ten.");
  expect(body).not.toContain("nine");
});

it("keeps the words of a layer whose name one that is on has too, and those it cannot tell a layer holds", async () => {
  const two = await opened(ferries("(Times)", "(Times)"));
  expect(two.lines).toEqual(["Ferry times", "Boats leave at nine.", "Boats leave at ten."]);
  expect(two.said).toContain('Switched off: the layer "Times". ');

  // Here the layer holds a drawing by the drawing's own key, not by a mark around it.
  const words = "BT /F1 12 Tf 72 500 Td (No boats on Sunday.) Tj ET";
  const form = `<< /Type /XObject /Subtype /Form /BBox [0 0 612 792] /OC 6 0 R /Resources << /Font << /F1 5 0 R >> >> /Length ${words.length} >>\nstream\n${words}\nendstream`;
  const drawn = await opened(
    textPdf(
      [{ lines: ["Ferry times"], draw: "/X1 Do", resources: " /XObject << /X1 7 0 R >>" }],
      " /OCProperties << /OCGs [6 0 R] /D << /OFF [6 0 R] >> >>",
      ["<< /Type /OCG /Name (Sundays) >>", form],
    ),
  );
  expect(drawn.lines).toContain("No boats on Sunday.");
  expect(drawn.said).toContain('ao could not tell which are those of "Sundays": pages/ may have them.');
});
