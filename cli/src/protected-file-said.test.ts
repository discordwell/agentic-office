// A file its owner protects with Word's Restrict Editing says so in the folder's guide, and in the receipt of a save
// that writes it: what a person can still do in it, and that a save writes the body all the same.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const PARA = "<w:p><w:r><w:t>Name of the boat</w:t></w:r></w:p><w:p><w:r><w:t>Mooring fee paid</w:t></w:r></w:p>";
const section = (own = ""): string =>
  `<w:sectPr>${own}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;
/** A mooring form with `protection` in its settings, as Word writes it there. */
function mooring(protection: string, body = `${PARA}${section()}`): string {
  const file = wordFile("Mooring form.docx", body);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = "/word/settings.xml" as PartName;
  const read = partXml(opened.doc, part);
  const text = read?.ok === true ? read.xml.text : "";
  const on = text.replace("<w:defaultTabStop", `${protection}<w:defaultTabStop`);
  if (on === text) throw new Error("no w:defaultTabStop in settings.xml");
  const r = replaceParts(opened.doc, [{ part, text: on }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}
const enforced = (edit: string): string =>
  `<w:documentProtection w:edit="${edit}" w:enforcement="1"/>`;
const guided = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "README.md"), "utf8")
    .split("\n")
    .filter((l) => l.startsWith("Protected in Word"));
/** The receipt of a direct save that rewords the form's first line. */
async function reworded(file: string): Promise<string> {
  editBody(file, (ls) => ls.map((l) => l.replace("Name of the boat", "The boat's name")));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

describe("a protected Word file", () => {
  it.each([
    ["readOnly", "a person can only read it until"],
    ["comments", "a person can only add comments until"],
    ["forms", "a person can only fill in its form fields until"],
  ])("under %s says what a person can do, and is saved and stays protected", async (edit, can) => {
    const file = mooring(enforced(edit));
    await runAo(["open", file], {});
    expect(guided(file)).toEqual([expect.stringContaining(can)]);
    expect(guided(file)[0]).toContain("ao save writes body.md all the same");
    const said = await reworded(file);
    expect(said).toContain(`The file is still protected in Word (Review, Restrict Editing): ${can}`);
    expect(mainXml(file, "/word/settings.xml")).toContain(enforced(edit));
  });

  it("that lets every edit be tracked has a save's edits tracked", async () => {
    const file = mooring(enforced("trackedChanges"));
    await runAo(["open", file], {});
    expect(guided(file)).toEqual([expect.stringContaining("every edit is tracked until")]);
    expect(readFileSync(join(`${file}.ao`, "README.md"), "utf8")).toContain(
      "Tracked changes on, as the file's protection asks",
    );
    expect(await reworded(file)).toContain('tracked as "Agent"');
    expect(mainXml(file)).toContain("<w:ins ");
  });

  it("names the parts its owner left open", async () => {
    const file = mooring(enforced("forms"), `${PARA}${section('<w:formProt w:val="0"/>')}`);
    await runAo(["open", file], {});
    expect(guided(file)[0]).toContain(", and edit the parts its owner left open, until");
  });

  it("whose protection is not enforced says nothing of it", async () => {
    const file = mooring('<w:documentProtection w:edit="forms" w:enforcement="0"/>');
    await runAo(["open", file], {});
    expect(guided(file)).toEqual([]);
    expect(await reworded(file)).not.toContain("protected");
  });
});
