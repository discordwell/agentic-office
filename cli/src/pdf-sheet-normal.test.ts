// A workbook whose file names no style, as small writers leave it, is handed to LibreOffice with its Normal style
// named, since LibreOffice draws its cells in a font of its own otherwise; one that names its styles goes as it is.
// Seen through a stand-in soffice; pdf-sheet-normal.harness.ts runs the real one.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core/opc";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";
import { baselessBook, namedBook, stylelessBook, unnamedBook } from "./testing/unnamed-book.ts";

afterEach(() => {
  removeFolders();
  removeCanned();
});

/** The styles of the workbook handed over: how often each part of the Normal style stands in it, and its first font. */
async function handed(book: Uint8Array) {
  const office = cannedSoffice([textPdf([{ lines: ["cotters"] }])]);
  const path = besides({ "dowels.xlsx": book })["dowels.xlsx"] ?? "";
  const said = await runAo(["new", join(dirname(path), "dowels.pdf"), "--from", path], office.env);
  expect(said.exit).toBe(0);
  expect(new Uint8Array(readFileSync(path))).toEqual(book);
  const opened = openPackage(office.sent()[0] ?? new Uint8Array(), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const styles = packageParts(opened.doc).filter((p) => p.contentType?.endsWith("spreadsheetml.styles+xml"));
  const read = styles[0] === undefined ? undefined : partXml(opened.doc, styles[0].name);
  const xml = read?.ok === true ? read.xml.text : "";
  const count = (what: RegExp): number => [...xml.matchAll(what)].length;
  return {
    parts: styles.length,
    named: count(/<cellStyle\b[^>]*name="Normal"[^>]*builtinId="0"/gu),
    bases: count(/<cellStyleXfs\b/gu),
    font: /<font>.*?<sz val="(\d+)"\/>.*?<name val="([^"]+)"/su.exec(xml)?.slice(1),
  };
}

it("names the Normal style of a workbook that names none, and gives it the format it stands on", async () => {
  const normal = { parts: 1, named: 1, bases: 1, font: ["11", "Calibri"] };
  expect(await handed(unnamedBook())).toEqual(normal);
  expect(await handed(baselessBook())).toEqual(normal);
  expect(await handed(stylelessBook())).toEqual(normal);
  expect(await handed(namedBook())).toEqual(normal);
}, 60_000);
