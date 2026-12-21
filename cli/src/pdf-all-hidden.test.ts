// A deck whose every slide is hidden, or a workbook whose every sheet is, is not drawn: ao says which setting draws
// them, from ao new and from a page-order.md line, and makes nothing.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { partsRewritten } from "./testing/decks.ts";
import { rakuDeck } from "./testing/notes-deck.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(() => {
  removeFolders();
  removeCanned();
});

const page = textPdf([{ lines: ["Raku 1"] }]);

/** Two slides, both hidden. */
const hiddenDeck = (): Uint8Array =>
  partsRewritten(
    rakuDeck([["one"], ["two"]]),
    (d) => d.slides.map((x) => x.part),
    (xml) => xml.replace("<p:sld ", '<p:sld show="0" '),
  );

function hiddenBook(): Uint8Array {
  const s = new XSheet("Dowels");
  s.line(1, 1, [{ v: "cotters" }, { v: 4180 }]);
  s.state = "hidden";
  return writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false });
}

it("says that a deck's hidden slides are drawn when asked", async () => {
  const office = cannedSoffice([page]);
  const path = besides({ "raku.pptx": hiddenDeck() })["raku.pptx"] ?? "";
  const said = await runAo(["new", join(dirname(path), "raku.pdf"), "--from", path], office.env);
  expect(said).toEqual({
    exit: 2,
    text: "ao: raku.pptx was not drawn as pages: every slide of it is hidden (`· hidden slides too` after its name draws them). Nothing was made.",
  });
  expect(readdirSync(dirname(path))).toEqual(["raku.pptx"]);
}, 60_000);

it("says that a workbook's hidden sheets are drawn when named", async () => {
  const office = cannedSoffice([page]);
  const path = besides({ "dowels.xlsx": hiddenBook() })["dowels.xlsx"] ?? "";
  const said = await runAo(["new", join(dirname(path), "dowels.pdf"), "--from", path], office.env);
  expect(said).toEqual({
    exit: 2,
    text: 'ao: dowels.xlsx was not drawn as pages: every sheet of it is hidden (`· sheets "Dowels"` after its name draws them). Nothing was made.',
  });
}, 60_000);

it("says so of a page-order.md line too", async () => {
  const office = cannedSoffice([page]);
  const f = besides({ "raku.pptx": hiddenDeck(), "terms.pdf": page });
  const file = f["terms.pdf"] ?? "";
  await runAo(["open", file], office.env);
  const order = join(`${file}.ao`, "page-order.md");
  writeFileSync(order, `${readFileSync(order, "utf8").trimEnd()}\nall of "raku.pptx"\n`);
  const said = await runAo(["save", file], office.env);
  expect(said.exit).not.toBe(0);
  expect(said.text).toContain('"raku.pptx" was not drawn as pages: every slide of it is hidden (`· hidden slides too` after its name draws them); nothing was brought in from it');
  expect(said.text).not.toContain("PowerPoint");
}, 60_000);
