// What a deck leaves unsaid and LibreOffice draws otherwise than PowerPoint is said in the copy ao hands it: the width
// of a table's line that has a colour alone, and the weight of a chart's title. What the deck says stays as it is, and
// so does the file. Seen through a stand-in soffice; pdf-deck-unstated.harness.ts runs the real one.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";
import { ruledDeck } from "./testing/ruled-deck.ts";

afterEach(() => {
  removeFolders();
  removeCanned();
});

/** The part of the deck LibreOffice was given whose name ends so. */
function handed(bytes: Uint8Array | undefined, end: string): string {
  const opened = openPackage(bytes ?? new Uint8Array(), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = packageParts(opened.doc).find((p) => p.name.endsWith(end))?.name;
  const read = part === undefined ? undefined : partXml(opened.doc, part);
  if (read?.ok !== true) throw new Error(`no part ${end}`);
  return read.xml.text;
}

async function given(deck: Uint8Array): Promise<Uint8Array | undefined> {
  const office = cannedSoffice([textPdf([{ lines: ["Raku"] }])]);
  const path = besides({ "raku.pptx": deck })["raku.pptx"] ?? "";
  const said = await runAo(["new", join(dirname(path), "raku.pdf"), "--from", path], office.env);
  expect([said.exit, office.sent().length]).toEqual([0, 1]);
  expect(new Uint8Array(readFileSync(path))).toEqual(deck);
  return office.sent()[0];
}

const titleOf = (bytes: Uint8Array | undefined): string | undefined =>
  /<c:title>.*?<\/c:title>/su.exec(handed(bytes, "/chart1.xml"))?.[0];
const widths = (xml: string, line: RegExp): (string | null)[] =>
  [...xml.matchAll(line)].map((m) => /\bw="(\d+)"/u.exec(m[0])?.[1] ?? null);

it("states the width of a table line that states its colour alone, and the weight of a chart title that states none", async () => {
  const bytes = await given(ruledDeck({ width: null, weight: null }));
  expect(new Set(widths(handed(bytes, "/tableStyles.xml"), /<a:ln\b[^>]*>/gu))).toEqual(new Set(["9525"]));
  expect(widths(handed(bytes, "/slides/slide1.xml"), /<a:lnB\b[^>]*>/gu)).toEqual(["9525"]);
  expect(titleOf(bytes)).toMatch(/<a:rPr\b[^>]*\bb="0"/u);
}, 60_000);

it("states the weight of a title that takes its words from a cell in the title's own text properties", async () => {
  const bytes = await given(ruledDeck({ width: 9525, weight: null, fromCell: true }));
  expect(titleOf(bytes)).toMatch(/<\/c:tx>.*<c:overlay val="0"\/><c:txPr\b.*<a:defRPr b="0"\/>.*<\/c:txPr><\/c:title>$/su);
}, 60_000);

it("leaves a line and a title that state theirs as they are", async () => {
  const bytes = await given(ruledDeck({ width: 25_400, weight: true }));
  expect(new Set(widths(handed(bytes, "/tableStyles.xml"), /<a:ln\b[^>]*>/gu))).toEqual(new Set(["25400"]));
  expect(widths(handed(bytes, "/slides/slide1.xml"), /<a:lnB\b[^>]*>/gu)).toEqual(["25400"]);
  expect(titleOf(bytes)).toMatch(/<a:rPr\b[^>]*\bb="1"/u);
}, 60_000);
