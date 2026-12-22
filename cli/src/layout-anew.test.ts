// The folder's body files are those a first open of the file lays out, whatever wrote the file last: a change made
// outside ao, an undo, a save that set a change aside. Kept as they were, one file held the whole text, the others
// no line, and an edit no save had taken in one of those was lost. Where the text went to other files, the answer
// says which files are gone and which hold it, since an edit written for body.md fails once the text is in body/.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import {
  DEFAULT_LIMITS,
  mainDocumentPart,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, bodyLines, copied, editBody, inserted, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const heading = (t: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;
const para = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const entry = (k: number): string =>
  `Entry ${k} of the log says who scrubbed the slipway that week, with what, and how long the tide gave them.`;
const PENDING = `<w:p><w:r><w:t xml:space="preserve">The rope is </w:t></w:r><w:ins w:id="7" w:author="Isolde Varnham" w:date="2026-10-12T09:00:00Z"><w:r><w:t xml:space="preserve">nearly </w:t></w:r></w:ins><w:r><w:t>new.</w:t></w:r></w:p>`;
/** Two sections of `n` entries, a pending change of Isolde's at the end of the second. */
const log = (n: number): string =>
  [1, 2]
    .map((s) => [heading(`Slipway ${s}`), ...[...Array(n).keys()].map((k) => para(entry(s * 100 + k)))].join(""))
    .join("") + PENDING;

async function opened(n: number): Promise<string> {
  const file = wordFile("Slipway log.docx", log(n));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

/** The file with `from` written as `to` by another program. */
function outside(file: string, from: string, to: string): void {
  const pkg = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!pkg.ok) throw new Error(pkg.refusal.detail);
  const part = mainDocumentPart(pkg.doc);
  const xml = partXml(pkg.doc, part);
  if (xml?.ok !== true) throw new Error("no document part");
  const done = replaceParts(pkg.doc, [{ part, text: xml.xml.text.replace(from, to) }]);
  if (!done.ok) throw new Error(done.refusal.detail);
  writeFileSync(file, savePackage(done.doc));
}

/** The words of each body file, by path, anchors left out. */
const laid = (file: string): Record<string, string> =>
  Object.fromEntries(
    bodyFiles(file).map((p) => [
      p,
      readFileSync(join(`${file}.ao`, p), "utf8").replaceAll(/\{[0-9a-z]{6}\}/gu, "{}"),
    ]),
  );
/** Those a first open of a copy of the file lays out. */
async function first(file: string): Promise<Record<string, string>> {
  const copy = copied(file, "Slipway log.docx");
  await runAo(["open", copy], {});
  return laid(copy);
}

describe("the folder's body files", () => {
  it("are a first open's after the file changed outside ao", async () => {
    const file = await opened(80);
    expect(bodyFiles(file).length).toBeGreaterThan(1);
    outside(file, entry(140), "The tide log for that week is lost.");
    await runAo(["open", file], {});
    expect(laid(file)).toEqual(await first(file));
  });

  it("keep an edit no save took through that, in the file that now holds its line", async () => {
    const file = await opened(80);
    editBody(file, (ls) => ls.map((l) => (l.includes(entry(203)) ? `${l} The key is kept.` : l)));
    outside(file, entry(140), "The tide log for that week is lost.");
    const s = await runAo(["open", file], {});
    expect(bodyLines(file).filter((l) => l.endsWith(`${entry(203)} The key is kept.`))).toHaveLength(1);
    expect(s.text).not.toContain("were not kept");
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(laid(file)).toEqual(await first(file));
  });

  it("are a first open's after a save that set a change aside", async () => {
    const file = await opened(80);
    editBody(file, (ls) => ls.map((l) => l.replace("↳ pending insertion", "↳ comment insertion")));
    const s = await runAo(["save", file], {});
    expect(s.exit, s.text).toBe(0);
    expect(laid(file)).toEqual(await first(file));
  });

  it("are a first open's after an undo, which says where the text is", async () => {
    const file = await opened(50);
    const before = laid(file);
    editBody(file, inserted(entry(249), ...[...Array(30).keys()].map((k) => entry(900 + k))));
    const saved = await runAo(["save", file], {});
    const split = bodyFiles(file);
    expect(split).toEqual(["body/01-slipway-1.md", "body/02-slipway-2.md"]);
    expect(saved.text).toContain(
      `No longer in the folder: body.md. The text no longer fits one file, and is in ${split.join(", ")}.`,
    );
    const undone = await runAo(["undo", file], {});
    expect(laid(file)).toEqual(before);
    expect(undone.text).toContain(
      `No longer in the folder: ${split.join(", ")}. The text fits one file, and is in body.md.`,
    );
  });
});
