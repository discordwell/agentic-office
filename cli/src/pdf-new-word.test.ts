// A Word file drawn as PDF pages, seen through a converter that keeps the copy it is handed: the copy is set to show
// the tracked changes accepted, or marked when asked `with changes`, and holds every word of the file; the drawing
// counts the file's changes and comments, and the file is as it was. With no LibreOffice, ao new refuses and makes
// nothing. What LibreOffice draws is held by pdf-new-word.harness.ts.
import { readdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import type { ConvertInput, OfficeConverter } from "@agentic-office/contracts/render";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { drawSource } from "@agentic-office/service/print";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";
import { surveyReport } from "./testing/print-sources.ts";

afterEach(removeCopies);
afterEach(removeFolders);

function keeping(): { converter: OfficeConverter; given: ConvertInput[] } {
  const given: ConvertInput[] = [];
  const converter: OfficeConverter = {
    convert: (input, target) => {
      given.push(input);
      return Promise.resolve({ ok: true, target, pdf: textPdf([{ lines: ["Float survey"] }]) });
    },
  };
  return { converter, given };
}

/** The copy's revision view, as LibreOffice reads it, and whether its body still holds both words of the change. */
function copied(input: ConvertInput | undefined): { view: string; words: boolean } {
  const opened = openPackage(input?.bytes ?? new Uint8Array(), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const text = (end: string): string => {
    const part = packageParts(opened.doc).find((p) => p.name.endsWith(end))?.name;
    const read = part === undefined ? undefined : partXml(opened.doc, part);
    return read?.ok === true ? read.xml.text : "";
  };
  const body = text("/document.xml");
  return {
    view: /<w:revisionView [^>]*\/>/u.exec(text("/settings.xml"))?.[0] ?? "",
    words: body.includes("first light") && body.includes("dusk"),
  };
}

it("hands LibreOffice a copy with the changes accepted, and counts the changes and the comment", async () => {
  const bytes = surveyReport();
  const before = Uint8Array.from(bytes);
  const { converter, given } = keeping();
  const r = await drawSource({ name: "survey.docx", bytes }, { kind: "word", withChanges: false }, converter, 5_000);
  if (!r.ok) throw new Error(r.detail);
  expect(copied(given[0])).toEqual({
    view: '<w:revisionView w:markup="0" w:insDel="0" w:formatting="0"/>',
    words: true,
  });
  expect(r.drawn.facts).toMatchObject({
    kind: "word",
    withChanges: false,
    review: { insertions: 1, deletions: 1, moves: 0, formats: 0, comments: 1, replies: 0 },
  });
  expect(bytes).toEqual(before);
});

it("hands LibreOffice a copy with the changes marked when asked with changes", async () => {
  const { converter, given } = keeping();
  const r = await drawSource(
    { name: "survey.docx", bytes: surveyReport() },
    { kind: "word", withChanges: true },
    converter,
    5_000,
  );
  if (!r.ok) throw new Error(r.detail);
  expect(copied(given[0]).view).toBe('<w:revisionView w:markup="1" w:insDel="1" w:formatting="1"/>');
  expect(r.drawn.facts).toMatchObject({ kind: "word", withChanges: true });
});

it("refuses to draw a Word file with no LibreOffice here, and makes nothing", async () => {
  const f = besides({ "survey.docx": surveyReport() });
  const dir = dirname(f["survey.docx"] ?? "");
  const before = readdirSync(dir).sort();
  const said = await runAo(["new", join(dir, "survey.pdf"), "--from", f["survey.docx"] ?? ""], {
    PATH: "/nonexistent",
  });
  expect(said.exit).toBe(2);
  expect(said.text).toBe(
    "ao: drawing survey.docx as pages needs LibreOffice (soffice), which is not installed here. Nothing was made. Install it, or export a PDF from Word and give that PDF.",
  );
  expect(readdirSync(dir).sort()).toEqual(before);
});
