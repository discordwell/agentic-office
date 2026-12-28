// ao new <file.docx> --from <old.doc>, .odt or .rtf: LibreOffice makes the Word file, and ao counts what stands in both
// files with readers of its own and names what the new one lacks. testing/from-old/winch.fodt holds, by hand, 60 words
// of text, 5 of header and footer without the page's number, 12 of notes and 5 of a comment; two tables, a picture, a
// footnote, an endnote, a comment, and a tracked insertion of 2 words and deletion of 4.
import { copyFileSync, existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { removeCopies, written } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCanned);
afterEach(removeCopies);

const OLD = fileURLToPath(new URL("./testing/from-old/", import.meta.url));
const old = (name: string): Uint8Array => new Uint8Array(readFileSync(join(OLD, name)));
/** Today's form of the winch file as LibreOffice makes it. */
const today = (): Uint8Array => old("winch.docx");
const beside = (file: string, name: string): string => join(dirname(file), name);

describe("ao new --from an old document", () => {
  it.each(["winch.doc", "winch.odt", "winch.rtf"])("makes a Word file of %s and counts what stands in both", async (name) => {
    const source = written(name, old(name));
    const soffice = cannedSoffice([today()], "docx");
    const made = beside(source, "winch new.docx");
    const said = await runAo(["new", made, "--from", source], soffice.env);
    expect(said.text).toContain(`Made winch new.docx from ${name} with LibreOffice 24.2. ${name} is as it was.`);
    expect(said.text).toContain(
      "Counted in both files and the same: 82 words, 2 tables, 1 picture, 1 footnote, 1 endnote, 1 comment, 2 words inserted and 4 words deleted as tracked changes.",
    );
    expect(said.exit).toBe(0);
    expect(said.text).toContain("Not compared: fonts, spacing, page breaks, which words and rows are hidden, where links lead,");
    expect(existsSync(join(`${made}.ao`, "body.md"))).toBe(true);
    expect(new Uint8Array(readFileSync(source))).toEqual(old(name));
    expect(soffice.sent()).toEqual([old(name)]);
  });

  it("names the words, tables, pictures and notes the new file lacks, and ends as a fault does", async () => {
    const source = written("winch.doc", old("winch.doc"));
    const short = wordFile("short.docx", "<w:p><w:r><w:t>Winch rules</w:t></w:r></w:p>");
    const soffice = cannedSoffice([new Uint8Array(readFileSync(short))], "docx");
    const said = await runAo(["new", beside(source, "a.docx"), "--from", source], soffice.env);
    expect(said.exit).toBe(1);
    expect(said.text).toContain("Not the same in a.docx:");
    expect(said.text).toContain('- 58 words of its text: "The winch turns from first light until the last boat is up." and 46 more words');
    expect(said.text).toContain("- 2 of its 2 tables");
    expect(said.text).toContain("- 1 of its 1 picture");
    expect(said.text).toContain("- 1 of its 1 footnote");
    expect(said.text).toContain('- 2 words of its tracked insertions: "and gloves"');
    expect(said.text).not.toContain("Counted in both files and the same");
  });

  it("says that macros stay behind", async () => {
    const source = written("winch.odt", old("winch.odt"));
    const said = await runAo(["new", beside(source, "a.docx"), "--from", source], cannedSoffice([today()], "docx").env);
    expect(said.text).toContain("Its macros were not carried over and none was run: the old file keeps them.");
  });

  it("refuses a file that opens only with a password, by name, with nothing made", async () => {
    const locked = old("winch.doc");
    // The main stream's flags ([MS-DOC] 2.5.2 fEncrypted), in the sector after the file's header.
    const at = Buffer.from(locked).indexOf(Buffer.from([0xec, 0xa5]));
    locked[at + 0x0b] = (locked[at + 0x0b] ?? 0) | 0x01;
    const source = written("locked.doc", locked);
    const soffice = cannedSoffice([today()], "docx");
    const said = await runAo(["new", beside(source, "a.docx"), "--from", source], soffice.env);
    expect(said).toEqual({
      exit: 2,
      text: "ao: locked.doc opens only with a password, and ao opens no such file. Nothing was made. Open it in Word, save a copy without the password, and give ao that copy.",
    });
    expect(soffice.sent()).toEqual([]);
    expect(existsSync(beside(source, "a.docx"))).toBe(false);
  });

  it("says what to install or do where LibreOffice is not installed, with nothing made", async () => {
    const source = written("winch.rtf", old("winch.rtf"));
    const said = await runAo(["new", beside(source, "a.docx"), "--from", source], { PATH: "" });
    expect(said.exit).toBe(2);
    expect(said.text).toBe(
      "ao: making a Word file from winch.rtf needs LibreOffice (soffice), which is not installed here. Nothing was made. Install LibreOffice, or open winch.rtf in Word or LibreOffice, save it as .docx and give ao that file.",
    );
    expect(existsSync(beside(source, "a.docx"))).toBe(false);
  });

  it("gives a .docx under an old name byte for byte, with no renderer", async () => {
    const source = written("report.doc", today());
    const made = beside(source, "report.docx");
    const said = await runAo(["new", made, "--from", source], { PATH: "" });
    expect(said.exit).toBe(0);
    expect(said.text).toContain("report.doc is a .docx file under an old name, so the new file is the same, byte for byte.");
    expect(new Uint8Array(readFileSync(made))).toEqual(today());
  });

  it("refuses a file that is no document, whatever its name says, before LibreOffice reads it as text", async () => {
    const source = written("torn.doc", new Uint8Array([0, 1, 2, 3, 200, 201, 0, 7]));
    const soffice = cannedSoffice([today()], "docx");
    const said = await runAo(["new", beside(source, "a.docx"), "--from", source], soffice.env);
    expect(said.exit).toBe(2);
    expect(said.text).toContain("torn.doc is not a Word 97 to 2003 file, though its name says so");
    expect(soffice.sent()).toEqual([]);
  });
});

describe("a command on an old document", () => {
  it.each([["open"], ["save"], ["look"]])("ao %s gives the line that makes a Word file, and the line works as written", async (verb) => {
    const source = written("winch.doc", old("winch.doc"));
    const said = await runAo([verb, source], cannedSoffice([today()], "docx").env);
    expect(said.exit).toBe(2);
    expect(said.text).not.toContain("\n");
    const line = /ao (new) "([^"]+)" (--from) "([^"]+)"$/u.exec(said.text);
    expect(line?.slice(1)).toEqual(["new", beside(source, "winch.docx"), "--from", source]);
    const made = await runAo(line?.slice(1) ?? [], cannedSoffice([today()], "docx").env);
    expect(made.exit).toBe(0);
    expect(mainXml(beside(source, "winch.docx"))).toContain("Winch rules");
  });

  it("names a free file where one of that name is there already", async () => {
    const source = written("winch.doc", old("winch.doc"));
    copyFileSync(source, beside(source, "winch.docx"));
    expect((await runAo(["open", source], {})).text).toContain(`ao new "${beside(source, "winch 2.docx")}" --from "${source}"`);
  });

  it("answers a PDF or a workbook asked of it with the line that makes a Word file first", async () => {
    const source = written("winch.doc", old("winch.doc"));
    for (const [name, words] of [["a.pdf", "does not draw as pages"], ["a.xlsx", "ao makes a Word file (.docx) from it"]] as const) {
      const said = await runAo(["new", beside(source, name), "--from", source], { PATH: "" });
      expect(said.exit).toBe(2);
      expect(said.text).toContain(words);
      expect(said.text).toContain(`ao new "${beside(source, "winch.docx")}" --from "${source}"`);
    }
  });

  it("says a file that is not there is not there", async () => {
    writeFileSync(written("x.doc", old("winch.doc")), "");
    expect(await runAo(["open", "/tmp/none here.doc"], {})).toEqual({ exit: 2, text: "ao: no file /tmp/none here.doc" });
  });
});
