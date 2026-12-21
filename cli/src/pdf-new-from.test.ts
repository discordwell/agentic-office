// ao new on a PDF with --from: every page of each source in the order the command line gives them, the folder laid
// out as ao open lays it out, the sources left as they were, and a receipt that starts with the page count.
import { existsSync, readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

/** A file of that name in the folder of `beside`. */
const nextTo = (beside: string | undefined, name: string): string => join(dirname(beside ?? ""), name);

const tarrow = textPdf([{ lines: ["Tarrow sheet one"] }, { lines: ["Tarrow sheet two"] }]);
/** One A4 page with a text field that holds a value. */
const vessick = textPdf(
  [{ lines: ["Vessick sheet one"], keys: " /Annots [6 0 R]", size: [595, 842] }],
  " /AcroForm << /Fields [6 0 R] >>",
  ["<< /Type /Annot /Subtype /Widget /FT /Tx /T (Plover) /V (Odo Pelt) /Rect [72 600 300 620] /P 3 0 R /F 4 >>"],
);

it("makes a PDF of every page of each source in the order given, and leaves the sources as they were", async () => {
  const f = besides({ "tarrow.pdf": tarrow, "vessick.pdf": vessick });
  const before = readFileSync(f["vessick.pdf"] ?? "");
  const made = nextTo(f["tarrow.pdf"], "quire.pdf");
  const said = await runAo(["new", made, "--from", f["vessick.pdf"] ?? "", f["tarrow.pdf"] ?? ""], {});
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toBe("quire.pdf: 3 pages.");
  expect(pageMd(made, 1)).toContain("Vessick sheet one");
  expect(pageMd(made, 2)).toContain("Tarrow sheet one");
  expect(pageMd(made, 3)).toContain("Tarrow sheet two");
  expect(folderLines(made, "fields.md").join("\n")).toContain(": Odo Pelt");
  expect(readFileSync(f["vessick.pdf"] ?? "").equals(before)).toBe(true);
  expect(existsSync(`${f["vessick.pdf"]}.ao`)).toBe(false);
});

it("takes a --from before each source as it takes one --from before several", async () => {
  const f = besides({ "tarrow.pdf": tarrow, "vessick.pdf": vessick });
  const made = nextTo(f["tarrow.pdf"], "quire.pdf");
  const said = await runAo(
    ["new", made, "--from", f["tarrow.pdf"] ?? "", "--from", f["vessick.pdf"] ?? ""],
    {},
  );
  expect(said.exit).toBe(0);
  expect(pageMd(made, 1)).toContain("Tarrow sheet one");
  expect(pageMd(made, 3)).toContain("Vessick sheet one");
});

it("says what to add to a new PDF named with no source, and makes nothing", async () => {
  const f = besides({ "tarrow.pdf": tarrow });
  const made = nextTo(f["tarrow.pdf"], "quire.pdf");
  const said = await runAo(["new", made], {});
  expect(said.exit).toBe(2);
  expect(said.text).toContain(`ao new "${made}" --from "<first>.pdf" "<second>.pdf"`);
  expect(existsSync(made)).toBe(false);
});

it("refuses a deck as a source with no LibreOffice to draw it, in words that send for its PDF, and makes nothing", async () => {
  const f = besides({ "tarrow.pdf": tarrow, "ostrel.pptx": new Uint8Array([0x50, 0x4b, 3, 4]) });
  const made = nextTo(f["tarrow.pdf"], "quire.pdf");
  const said = await runAo(["new", made, "--from", f["tarrow.pdf"] ?? "", f["ostrel.pptx"] ?? ""], {});
  expect(said.exit).toBe(2);
  expect(said.text).toContain("drawing ostrel.pptx as pages needs LibreOffice (soffice), which is not installed here");
  expect(said.text).toContain("export a PDF from PowerPoint and give that PDF.");
  expect(existsSync(made)).toBe(false);
});
