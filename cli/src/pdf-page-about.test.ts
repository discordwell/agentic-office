// A PDF made of other PDFs has the title and the author of the first of them in its document properties, from that
// file's /Info or its XMP, and its receipt says whose they are, or that the first file has none.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { lastBody, stream } from "./testing/pdf-bytes.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(removeFolders);

/** One page that prints `line`, its /Info (object 6) saying `info`. */
function withInfo(line: string, info: string): Uint8Array {
  const text = Buffer.from(textPdf([{ lines: [line] }], "", [`<< ${info} >>`])).toString("latin1");
  return Buffer.from(text.replace("trailer\n<< ", "trailer\n<< /Info 6 0 R "), "latin1");
}
const XMP = `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title><rdf:Alt><rdf:li xml:lang="x-default">Wrackline &amp; dunes</rdf:li></rdf:Alt></dc:title><dc:creator><rdf:Seq><rdf:li>Wendel Ockley</rdf:li><rdf:li>Ina Thrupp</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:RDF></x:xmpmeta>`;
const sandwort = withInfo("Sandwort survey", "/Title (Sandwort survey) /Author (Wendel Ockley) /Subject (Not asked for)");
const wrackline = textPdf([{ lines: ["Wrackline"] }], " /Metadata 6 0 R", [stream("/Type /Metadata /Subtype /XML", XMP)]);
const sallow = textPdf([{ lines: ["Sallow"] }]);

/** The receipt of a PDF made of the files, and what its /Info holds, null when it names none. */
async function made(files: Readonly<Record<string, Uint8Array>>): Promise<{ said: string; info: string | null }> {
  const paths = Object.values(besides(files));
  const file = join(dirname(paths[0] ?? ""), "binder.pdf");
  const said = await runAo(["new", file, "--from", ...paths], {});
  expect(said.exit).toBe(0);
  const bytes = readFileSync(file);
  const at = /trailer[\s\S]*\/Info (\d+) 0 R/u.exec(bytes.toString("latin1"))?.[1];
  return { said: said.text, info: at === undefined ? null : lastBody(bytes, Number(at)) };
}

it("has the first file's title and author, and says so", async () => {
  const { said, info } = await made({ "sandwort.pdf": sandwort, "wrackline.pdf": wrackline });
  expect(info).toMatch(/^<<\s*\/Title\s*\(Sandwort survey\)\s*\/Author\s*\(Wendel Ockley\)\s*>>$/u);
  expect(said).toContain(
    'Its title "Sandwort survey" and its author "Wendel Ockley" are those of "sandwort.pdf", the first file.',
  );
});

it("reads them from the first file's XMP where it has no /Info", async () => {
  const { said, info } = await made({ "wrackline.pdf": wrackline, "sandwort.pdf": sandwort });
  expect(info).toMatch(/\/Title\s*\(Wrackline & dunes\)\s*\/Author\s*\(Wendel Ockley, Ina Thrupp\)/u);
  expect(said).toContain('are those of "wrackline.pdf", the first file.');
});

it("says that it has none where the first file has none", async () => {
  const { said, info } = await made({ "sallow.pdf": sallow, "sandwort.pdf": sandwort });
  expect(info).toBeNull();
  expect(said).toContain('It has no title or author in its document properties, as "sallow.pdf", the first file, has none.');
});
