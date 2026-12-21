// A page save that cannot be written says what to write instead: a signed file is not changed in place, and the line
// that makes a copy to change is given; a line that brings in an encrypted file, a file not there or pages past a
// file's count is left out with its reason while the rest is written; a list with no page left writes nothing.
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

const order = (file: string): string => join(`${file}.ao`, "page-order.md");
const pageLines = (file: string): string[] =>
  existsSync(order(file)) ? folderLines(file, "page-order.md").filter((l) => l.startsWith("{")) : [];
function writeOrder(file: string, lines: readonly string[]): void {
  rmSync(order(file), { force: true });
  writeFileSync(order(file), `${lines.join("\n")}\n`);
}

/** Two pages under an approval signature whose field holds the signature dictionary. */
const cobbet = textPdf(
  [{ lines: ["Cobbet lease, the terms"], keys: " /Annots [8 0 R]" }, { lines: ["Cobbet lease, the schedule"] }],
  " /AcroForm << /Fields [8 0 R] /SigFlags 3 >>",
  [
    "<< /FT /Sig /T (Sealer) /V 9 0 R /Type /Annot /Subtype /Widget /Rect [0 0 0 0] /P 3 0 R /F 132 >>",
    "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /Name (Ward Brennick) /ByteRange [0 10 20 10] /Contents <00> >>",
  ],
);

it("refuses a page change in a signed file, leaves it as it was, and gives the line that makes a copy to change", async () => {
  const f = besides({ "cobbet.pdf": cobbet })["cobbet.pdf"] ?? "";
  await runAo(["open", f], {});
  const before = readFileSync(f);
  writeOrder(f, pageLines(f).slice(0, 1));
  const said = await runAo(["save", f], {});
  expect(said.exit).toBe(1);
  expect(said.text.split("\n")[0]).toBe("cobbet.pdf: 2 pages.");
  expect(said.text).toContain("a change to its pages would break the signature");
  expect(said.text).toContain('ao new "cobbet copy.pdf" --from "cobbet.pdf"');
  expect(readFileSync(f).equals(before)).toBe(true);
});

const ardle = textPdf(["one", "two", "three"].map((n) => ({ lines: [`Ardle minutes ${n}`] })));
const encrypted = readFileSync(
  new URL("../../engine/service/src/core/pdf/objects/crypt/testing/rc4-v4.pdf", import.meta.url),
);

it("leaves out a line that brings in an encrypted file, a file not there or pages past its count, and writes the rest", async () => {
  const files = besides({
    "ardle.pdf": ardle,
    "padlock.pdf": encrypted,
    "cobbet copy.pdf": textPdf([{ lines: ["Cobbet copy"] }]),
  });
  const f = files["ardle.pdf"] ?? "";
  await runAo(["open", f], {});
  const [one = "", two = ""] = pageLines(f);
  writeOrder(f, [
    one,
    'all of "padlock.pdf"',
    'page 1 of "quintle.pdf"',
    'pages 7-9 of "cobbet copy.pdf"',
    two,
  ]);
  const said = await runAo(["save", f], {});
  expect(said.exit).toBe(1);
  const lines = said.text.split("\n");
  expect(lines[0]).toBe("ardle.pdf: 2 pages.");
  expect(said.text).toContain('Taken out: its page 3, 3 words: "Ardle minutes three".');
  expect(said.text).toContain(
    'page-order.md line 2 all of "padlock.pdf": "padlock.pdf" is encrypted, and ao does not read or change an encrypted PDF\'s pages',
  );
  expect(said.text).toContain(
    'page-order.md line 3 page 1 of "quintle.pdf": there is no PDF "quintle.pdf" in this file\'s folder',
  );
  expect(said.text).toContain(
    'page-order.md line 4 pages 7-9 of "cobbet copy.pdf": "cobbet copy.pdf" has 1 page, so pages 7-9 are not in it',
  );
  expect(pageLines(f)).toHaveLength(2);
});

it("writes nothing when every page line is deleted, as a PDF has one page at least", async () => {
  const f = besides({ "ardle.pdf": ardle })["ardle.pdf"] ?? "";
  await runAo(["open", f], {});
  const before = readFileSync(f);
  writeOrder(f, ["# every page line deleted"]);
  const said = await runAo(["save", f], {});
  expect(said.exit).toBe(1);
  expect(said.text.split("\n")[0]).toBe("ardle.pdf: 3 pages.");
  expect(said.text).toContain("no page is left in it, and a PDF has one page at least");
  expect(readFileSync(f).equals(before)).toBe(true);
});
