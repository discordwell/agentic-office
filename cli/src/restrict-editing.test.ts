// Word's Restrict Editing turned on and off by a few words on the last line of styles.md, as a person turns it on with no
// password: a form that is only filled in, a file that is only read, or commented on, or edited with changes tracked.
// A protection with a password is its owner's: a save says so and leaves it.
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
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const FIELD =
  '<w:p><w:r><w:t xml:space="preserve">Boat: </w:t></w:r><w:sdt><w:sdtPr><w:id w:val="88"/><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Its name</w:t></w:r></w:sdtContent></w:sdt></w:p>';
const SETTINGS = "/word/settings.xml" as PartName;
/** A form with `protection` in its settings, as Word writes it there. */
function form(protection = "", body = para("Berth form") + FIELD): string {
  const file = wordFile("Berth form.docx", body);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, SETTINGS);
  const text = (read?.ok === true ? read.xml.text : "").replace("<w:defaultTabStop", `${protection}<w:defaultTabStop`);
  const r = replaceParts(opened.doc, [{ part: SETTINGS, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}
const PROTECTION = /<w:documentProtection[^>]*>/u;
const protection = (file: string): string | undefined => PROTECTION.exec(mainXml(file, SETTINGS))?.[0];

const stylesOf = (file: string): string => join(`${file}.ao`, "styles.md");
const lastLine = (file: string): string =>
  readFileSync(stylesOf(file), "utf8").split("\n").find((l) => l.startsWith("File properties: ")) ?? "";
/** The save of the last line with `words` for what a person may still do. */
async function restricted(file: string, words: string): Promise<{ readonly exit: number; readonly text: string }> {
  const text = readFileSync(stylesOf(file), "utf8");
  const line = lastLine(file);
  const next = / · restrict editing "/u.test(line)
    ? line.replace(/restrict editing "[^"]*"/u, `restrict editing "${words}"`)
    : `${line} · restrict editing "${words}"`;
  writeFileSync(stylesOf(file), text.replace(line, () => next));
  return await runAo(["save", file], {});
}

describe("Restrict Editing on the last line of styles.md", () => {
  it.each([
    ["forms only", "forms", "a person can only fill in its form fields"],
    ["comments only", "comments", "a person can only add comments"],
    ["tracked changes only", "trackedChanges", "every edit is tracked"],
    ["read only", "readOnly", "a person can only read it"],
  ])("%s is turned on, with no password, and off again", async (words, edit, can) => {
    const file = form();
    await runAo(["open", file], {});
    expect(lastLine(file)).toContain('restrict editing "none"');
    const on = await restricted(file, words);
    expect(on.exit, on.text).toBe(0);
    expect(on.text).toContain(`restrict editing "${words}"`);
    expect(on.text).toContain(can);
    expect(protection(file)).toBe(`<w:documentProtection w:edit="${edit}" w:enforcement="1"/>`);
    expect(lastLine(file)).toContain(`restrict editing "${words}"`);
    const off = await restricted(file, "none");
    expect(off.exit, off.text).toBe(0);
    expect(protection(file)).toBeUndefined();
    expect(lastLine(file)).toContain('restrict editing "none"');
  });

  it.each([
    ["under it", 'restrict editing "forms only"\n'],
    ["as an item of a list", '\n- restrict editing "forms only".\n'],
    ["with its lead", 'File properties: title "Berth 9" · restrict editing "forms only"\n'],
  ])("is taken from a line of its own, %s", async (_, line) => {
    const file = form();
    await runAo(["open", file], {});
    const text = readFileSync(stylesOf(file), "utf8");
    writeFileSync(stylesOf(file), `${text.trimEnd()}\n${line}`);
    const r = await runAo(["save", file], {});
    expect(r.exit, r.text).toBe(0);
    expect(protection(file)).toBe('<w:documentProtection w:edit="forms" w:enforcement="1"/>');
    expect(lastLine(file)).toContain('restrict editing "forms only"');
    if (line.includes("title")) expect(lastLine(file)).toContain('title "Berth 9"');
  });

  it("on a line no reader takes is refused with what to write", async () => {
    const file = form();
    await runAo(["open", file], {});
    writeFileSync(stylesOf(file), `${readFileSync(stylesOf(file), "utf8").trimEnd()}\nRestrict editing: forms only\n`);
    const r = await runAo(["save", file], {});
    expect(r.exit).toBe(1);
    expect(r.text).toContain('write restrict editing "forms only"');
    expect(r.text).not.toContain("Only a style's line here takes a change");
  });

  it("is taken on the line of a file that is no form, which does not show it", async () => {
    const file = form("", para("Quay rules"));
    await runAo(["open", file], {});
    expect(lastLine(file)).not.toContain("restrict editing");
    const r = await restricted(file, "read only");
    expect(r.exit, r.text).toBe(0);
    expect(protection(file)).toContain('w:edit="readOnly"');
  });

  it("is offered by the save that makes a file's first fields, and what it says to write locks the form", async () => {
    const file = form("", para("Berth form"));
    await runAo(["open", file], {});
    editBody(file, inserted("Berth form", 'Length: ⟦control "In metres"⟧'));
    const made = await runAo(["save", file], {});
    const said = /restrict editing "([^"]+)" on styles\.md's last line/u.exec(made.text)?.[1] ?? "";
    expect(made.text).toContain("Its words can still be changed in Word");
    const r = await restricted(file, said);
    expect(r.exit, r.text).toBe(0);
    expect(r.text).toContain("a person can only fill in its form fields");
    expect(r.text).not.toContain("Its words can still be changed");
    expect(protection(file)).toContain('w:edit="forms"');
  });

  it("is not offered where its owner left a form open, nor for a table of contents", async () => {
    const file = form();
    await runAo(["open", file], {});
    editBody(file, inserted("Berth form", 'Length: ⟦control "In metres"⟧'));
    expect((await runAo(["save", file], {})).text).not.toContain("restrict editing");
    const contents = `<w:sdt><w:sdtPr><w:id w:val="9"/><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>${para("Contents")}</w:sdtContent></w:sdt>`;
    const report = form("", contents + para("Quay rules"));
    await runAo(["open", report], {});
    expect(lastLine(report)).not.toContain("restrict editing");
  });

  it("goes in after the body's edits of the same save", async () => {
    const file = form();
    await runAo(["open", file], {});
    editBody(file, inserted("Boat", 'Length: ⟦control "In metres"⟧'));
    const r = await restricted(file, "forms only");
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(mainXml(file)).toContain("In metres");
    expect(protection(file)).toContain('w:edit="forms"');
  });

  it("with a password is left as it is, and the save says who can stop it", async () => {
    const held =
      '<w:documentProtection w:edit="forms" w:enforcement="1" w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" w:hash="c2FtcGxl" w:salt="c2FsdA=="/>';
    const file = form(held);
    await runAo(["open", file], {});
    expect(lastLine(file)).toContain('restrict editing "forms only, password set"');
    const r = await restricted(file, "none");
    expect(r.text).toContain("whoever has the password stops it in Word");
    expect(protection(file)).toBe(held);
  });

  it("asked for with words it does not have is refused with those it has", async () => {
    const file = form();
    await runAo(["open", file], {});
    const r = await restricted(file, "forms only, password tern");
    expect(r.text).toContain('"forms only", "comments only", "tracked changes only", "read only"');
    expect(r.text).toContain("ao sets no password");
    expect(protection(file)).toBeUndefined();
  });
});
