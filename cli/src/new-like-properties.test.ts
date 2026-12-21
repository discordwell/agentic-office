// A new Word file made like another takes that file's look, not its history: the other file's author, the name of
// who last saved it, its dates and its revision count do not go into the new file's properties.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const CORE = "/docProps/core.xml" as PartName;

function core(file: string): string {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  const x = o.ok ? partXml(o.doc, CORE) : undefined;
  return x?.ok === true ? x.xml.text : "";
}

/** `file` with these elements added to its core properties, as Word writes its dates and its count of saves. */
function withHistory(file: string): void {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!o.ok) throw new Error("the file does not open");
  const history =
    '<dcterms:created xsi:type="dcterms:W3CDTF">2020-03-02T09:00:00Z</dcterms:created>' +
    '<dcterms:modified xsi:type="dcterms:W3CDTF">2020-03-05T09:00:00Z</dcterms:modified>' +
    "<cp:revision>7</cp:revision>";
  const text = core(file)
    .replace(
      "<cp:coreProperties ",
      '<cp:coreProperties xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" ',
    )
    .replace("</cp:coreProperties>", `${history}</cp:coreProperties>`);
  const r = replaceParts(o.doc, [{ part: CORE, text }]);
  if (!r.ok) throw new Error("the properties were not replaced");
  writeFileSync(file, savePackage(r.doc));
}

it("gives a file made like another none of the other's author, dates or revision count", async () => {
  const other = wordFile(
    "Tidesheet.docx",
    '<w:p><w:r><w:t xml:space="preserve">The spring tidesheet.</w:t></w:r></w:p>',
    undefined,
    "Spring tidesheet",
    { author: "Ansel Rudge", lastModifiedBy: "Ansel Rudge" },
  );
  withHistory(other);
  const file = join(dirname(other), "Page.docx");
  const made = await runAo(["new", file, "--like", other], {});
  const now = core(file);
  expect({
    exit: made.exit,
    planted: ["Ansel Rudge", "2020-03-02", "2020-03-05", "<cp:revision>7"].filter((w) =>
      core(other).includes(w),
    ).length,
    kept: ["Ansel Rudge", "Spring tidesheet", "2020-03-02", "2020-03-05", "<cp:revision>"].filter((w) =>
      now.includes(w),
    ),
  }).toEqual({ exit: 0, planted: 4, kept: [] });
});
