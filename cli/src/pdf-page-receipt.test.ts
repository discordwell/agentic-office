// A page save's receipt says what went with the pages and names each thing that did not: a bookmark or a link to a
// page taken out; an attached file's signature, scripts and attached files; the tags, where the file's structure
// cannot hold the pages; a field renamed because another file's field has its name.
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { stream } from "./testing/pdf-bytes.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const order = (file: string): string => join(`${file}.ao`, "page-order.md");
const pageLines = (file: string): string[] =>
  existsSync(order(file)) ? folderLines(file, "page-order.md").filter((l) => l.startsWith("{")) : [];

/** page-order.md's page lines replaced by `lines`. */
function writeOrder(file: string, lines: readonly string[]): void {
  rmSync(order(file), { force: true });
  writeFileSync(order(file), `${lines.join("\n")}\n`);
}

/** Three pages; a bookmark and a link on page 1, each to page 2 (object 4). */
const teasel = textPdf(
  [
    { lines: ["Teasel page one"], keys: " /Annots [12 0 R]" },
    { lines: ["Teasel page two"] },
    { lines: ["Teasel page three"] },
  ],
  " /Outlines 10 0 R",
  [
    "<< /Type /Outlines /First 11 0 R /Last 11 0 R /Count 1 >>",
    "<< /Title (Teasel appendix) /Parent 10 0 R /Dest [4 0 R /Fit] >>",
    "<< /Type /Annot /Subtype /Link /Rect [72 600 300 620] /Border [0 0 0] /Dest [4 0 R /Fit] >>",
  ],
);

it("names the bookmark and the link whose page was taken out", async () => {
  const f = besides({ "teasel.pdf": teasel })["teasel.pdf"] ?? "";
  await runAo(["open", f], {});
  const [one = "", , three = ""] = pageLines(f);
  writeOrder(f, [one, three]);
  const said = await runAo(["save", f], {});
  expect(said.text.split("\n")[0]).toBe("teasel.pdf: 2 pages.");
  expect(said.text).toContain(
    'Not carried: the bookmark "Teasel appendix" of teasel.pdf, whose page is not in teasel.pdf; 1 link of teasel.pdf to a page that is not in teasel.pdf.',
  );
});

/** One page with a filled text field named Mallin (object 6). */
const own = textPdf(
  [{ lines: ["Teasel form"], keys: " /Annots [6 0 R]" }],
  " /AcroForm << /Fields [6 0 R] >> /MarkInfo << /Marked true >> /StructTreeRoot 7 0 R",
  [
    "<< /Type /Annot /Subtype /Widget /FT /Tx /T (Mallin) /V (Teasel value) /Rect [72 600 300 620] /P 3 0 R /F 4 >>",
    "<< /Type /StructTreeRoot /K [] >>",
  ],
);
/** One page with a field of the same name, a signed signature field, a script and an attached file. */
const varrow = textPdf(
  [{ lines: ["Varrow form"], keys: " /Annots [6 0 R 7 0 R]" }],
  " /AcroForm << /Fields [6 0 R 7 0 R] /SigFlags 3 >> /Names << /JavaScript 9 0 R /EmbeddedFiles 10 0 R >>",
  [
    "<< /Type /Annot /Subtype /Widget /FT /Tx /T (Mallin) /V (Varrow value) /Rect [72 600 300 620] /P 3 0 R /F 4 >>",
    "<< /Type /Annot /Subtype /Widget /FT /Sig /T (Sealer) /V 8 0 R /Rect [0 0 0 0] /P 3 0 R /F 132 >>",
    "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Varrow signer) /ByteRange [0 10 20 10] /Contents <00> >>",
    "<< /Names [(go) 11 0 R] >>",
    "<< /Names [(list.txt) 12 0 R] >>",
    "<< /S /JavaScript /JS (app.alert\\(1\\)) >>",
    "<< /Type /Filespec /F (list.txt) /EF << /F 13 0 R >> >>",
    stream("/Type /EmbeddedFile", "one line"),
  ],
);

it("says the fields that came with their values and the one renamed, and names the signature, scripts, attached files and tags not carried", async () => {
  const f = besides({ "teasel.pdf": own, "varrow.pdf": varrow })["teasel.pdf"] ?? "";
  await runAo(["open", f], {});
  writeOrder(f, [...pageLines(f), 'all of "varrow.pdf"']);
  const said = await runAo(["save", f], {});
  expect(said.exit).toBe(0);
  const lines = said.text.split("\n");
  expect(lines[0]).toBe("teasel.pdf: 2 pages.");
  expect(lines).toContain(
    'With the pages: from its own pages, 1 form field with its value; from "varrow.pdf", 1 form field with its value.',
  );
  expect(lines.find((l) => l.startsWith("Renamed: "))).toMatch(
    /^Renamed: the field "Mallin" of "varrow\.pdf" is now "Mallin 2", as [^;]*teasel\.pdf[^;]*\.$/u,
  );
  const left = lines.find((l) => l.startsWith("Not carried: ")) ?? "";
  expect(left).toContain(
    'the signature in the field "Sealer" of "varrow.pdf", signed by Varrow signer: a signature covers its own file only, so that field and its box are left out',
  );
  expect(left).toContain('the scripts of "varrow.pdf"');
  expect(left).toContain('1 file attached to "varrow.pdf"');
  expect(left).toContain("the tags, the structure a screen reader follows: teasel.pdf is not tagged");
  const fields = folderLines(f, "fields.md").join("\n");
  expect(fields).toContain(": Teasel value");
  expect(fields).toContain(": Varrow value");
  expect(folderLines(f, "README.md").join("\n")).toContain("not tagged");
  // The field the signature stood in is not in the file either, nor its box.
  expect(readFileSync(f, "latin1")).not.toMatch(/\(Sealer\)|\/FT \/Sig/u);
});
