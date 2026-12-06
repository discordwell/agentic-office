// A change made outside ao to a Word file that tracks changes, such as a script's while its folder is open, comes in at
// ao open as the agent's tracked changes, not as plain text. Accepting every change must give the script's file, and
// rejecting every one the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import type { OpenDocument } from "@agentic-office/contracts";
import {
  acceptRevisions,
  DEFAULT_LIMITS,
  mainDocumentPart,
  mintInitialAnchors,
  openPackage,
  partXml,
  rejectRevisions,
  replaceParts,
  revisionsOf,
  savePackage,
  viewOf,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const P = (text: string, rPr = ""): string =>
  `<w:p><w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const ROW = (...cells: string[]): string =>
  `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${P(c)}</w:tc>`).join("")}</w:tr>`;
const TABLE = (...rows: string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.join("")}</w:tbl>`;
const BOLD = "<w:rPr><w:b/></w:rPr>";

const SAVED = [
  P("The fee is 40.00 a day."),
  P("Bookings close on Friday."),
  P("Cancel by noon for a refund."),
  TABLE(ROW("Bike", "12.00"), ROW("Kayak", "30.00"), ROW("Tent", "18.00")),
  P("Prices include tax."),
].join("");
/** The script's change: words, a paragraph out and one in, a run made bold, a row out and one in, a last paragraph. */
const OUTSIDE = [
  P("The fee is 42.00 a day."),
  P("Cancel by noon for a refund.", BOLD),
  P("Helmets are free."),
  TABLE(ROW("Bike", "12.00"), ROW("Tent", "18.00"), ROW("Canoe", "25.00")),
  P("Prices include tax."),
  P("Call 555 0100 to book."),
].join("");

function opened(bytes: Uint8Array): OpenDocument {
  const r = openPackage(bytes, DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
}

/** The file with these parts' text changed, as a script writes it. */
function changed(file: string, part: string, change: (text: string) => string): void {
  const doc = opened(new Uint8Array(readFileSync(file)));
  const read = partXml(doc, part);
  const text = read?.ok === true ? read.xml.text : "";
  const r = replaceParts(doc, [{ part: part as PartName, text: change(text) }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}

const tracking = (file: string): void =>
  changed(file, "/word/settings.xml", (t) =>
    t.replace("<w:defaultTabStop", "<w:trackRevisions/><w:defaultTabStop"),
  );

/** The body's text blocks of a document, cell paragraphs included. */
const texts = (doc: OpenDocument): string[] =>
  (viewOf(doc).stories[0]?.blocks ?? []).flatMap((b) => (b.body.k === "text" ? [b.body.text] : []));

/** The file with every tracked change accepted, or every one rejected. */
function decided(file: string, how: "accept" | "reject"): OpenDocument {
  const doc = opened(new Uint8Array(readFileSync(file)));
  let k = 0;
  const entropy = {
    bytes: (n: number) => new Uint8Array(n).map((_, i) => (i === n - 1 ? ++k : 0)),
  };
  const state = { doc, anchors: mintInitialAnchors(doc, entropy) };
  const keys = revisionsOf(doc).entries.map((e) => e.key);
  return (how === "accept" ? acceptRevisions(state, keys) : rejectRevisions(state, keys)).doc;
}

/** The markup of the body paragraph that shows these words. */
const paragraphOf = (xml: string, words: string): string =>
  xml.match(new RegExp(`<w:p>(?:(?!</w:p>).)*${words}(?:(?!</w:p>).)*</w:p>`, "u"))?.[0] ?? "";

describe("a change made outside ao", () => {
  it("comes in as the agent's tracked changes in a file that tracks: accept all gives it, reject all takes it back", async () => {
    const file = wordFile("Rates.docx", SAVED);
    tracking(file);
    const before = texts(opened(new Uint8Array(readFileSync(file))));
    await runAo(["open", file], {});
    changed(file, mainDocumentPart(opened(new Uint8Array(readFileSync(file)))), (t) =>
      t.replace(SAVED, OUTSIDE),
    );
    const after = texts(opened(new Uint8Array(readFileSync(file))));
    const out = await runAo(["open", file], {});
    expect(out.exit).toBe(0);
    expect(out.text).toMatch(/your pending changes as "Agent"/u);
    expect(mainXml(file)).toMatch(/w:author="Agent"/u);
    const accepted = decided(file, "accept");
    const rejected = decided(file, "reject");
    expect(texts(accepted)).toEqual(after);
    expect(texts(rejected)).toEqual(before);
    const xml = (doc: OpenDocument): string => {
      const read = partXml(doc, mainDocumentPart(doc));
      return read?.ok === true ? read.xml.text : "";
    };
    expect(paragraphOf(xml(accepted), "Cancel by noon")).toContain("<w:b/>");
    expect(paragraphOf(xml(rejected), "Cancel by noon")).not.toContain("<w:b/>");
  });

  it("ao undo is not a change made outside ao: the file is back byte for byte, with no tracked change", async () => {
    const file = wordFile("Rates.docx", SAVED);
    tracking(file);
    const bytes = readFileSync(file);
    await runAo(["open", file], {});
    const body = `${file}.ao/body.md`;
    writeFileSync(body, readFileSync(body, "utf8").replace("40.00", "41.00"));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect((await runAo(["undo", file], {})).exit).toBe(0);
    expect(readFileSync(file).equals(bytes)).toBe(true);
  });

  it("names what no tracked change records, and keeps it as changed", async () => {
    const file = wordFile("Rates.docx", SAVED);
    tracking(file);
    await runAo(["open", file], {});
    changed(file, "/word/styles.xml", (t) =>
      t.replace(
        "</w:styles>",
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Fine"><w:name w:val="Fine"/></w:style></w:styles>',
      ),
    );
    const out = await runAo(["open", file], {});
    expect(out.text).toMatch(/Not tracked, kept as changed: style Fine/u);
    expect(mainXml(file, "/word/styles.xml")).toContain('w:styleId="Fine"');
  });
});
