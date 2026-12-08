// A field shows its code where the code decides its words, as Word shows field codes: a date or number picture, a
// format, an IF's condition and both branches, a merge field's name its result does not show. Fields as Word writes
// them, complex and simple, at a line's start, middle and end, in a table cell and in a footer; and what a save does
// with a field kept, and with one whose words are written in its place.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const esc = (t: string): string =>
  t.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll('"', "&quot;");
const run = (t: string): string => `<w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;
const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (t: string): string =>
  `<w:r><w:instrText xml:space="preserve">${esc(t)}</w:instrText></w:r>`;
/** A field as Word writes it: begin, its code, separate, its last result and end, each in a run of its own. */
const field = (instr: string, result: string): string =>
  `${mark("begin")}${code(` ${instr} `)}${mark("separate")}${run(result)}${mark("end")}`;
/** A field Word writes as one element: its code in an attribute, its result inside. */
const simple = (instr: string, result: string): string =>
  `<w:fldSimple w:instr=" ${esc(instr)} ">${run(result)}</w:fldSimple>`;
const para = (...parts: string[]): string => `<w:p>${parts.join("")}</w:p>`;
const cell = (...parts: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(...parts)}</w:tc>`;

/** An IF whose condition and both branches hold merge fields, as Word writes it: each nested field in its code. */
const IF_PLACE = [
  mark("begin"),
  code(" IF "),
  field("MERGEFIELD Location", "«Location»"),
  code(' = "Online" "The interview will be by video call with '),
  field("MERGEFIELD Panel", "«Panel»"),
  code('." "The interview will be at our '),
  field("MERGEFIELD Location", "«Location»"),
  code(' office."'),
  code(" "),
  mark("separate"),
  run("The interview will be at our «Location» office."),
  mark("end"),
].join("");
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(run("Fee"))}${cell(field('MERGEFIELD Fee \\# "£#,##0.00"', "«Fee»"))}</w:tr></w:tbl>`;
const SECTION =
  '<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const LETTER = [
  para(field('DATE \\@ "dddd d MMMM yyyy"', "Monday 14 December 2026")),
  para(field("DATE", "14/12/2026")),
  para(run("Dear "), field("MERGEFIELD FirstName", "«FirstName»"), run(",")),
  para(run("Our reference: "), field("MERGEFIELD Ref \\* MERGEFORMAT", "«Ref»")),
  para(
    run("Interview on "),
    field('MERGEFIELD InterviewDate \\@ "dddd d MMMM yyyy"', "«InterviewDate»"),
    run(" at "),
    field('MERGEFIELD InterviewTime \\@ "h:mm am/pm"', "«InterviewTime»"),
  ),
  para(run("For "), field("MERGEFIELD LastName \\* Upper", "«LastName»")),
  para(IF_PLACE),
  para(run("Sent to "), field("MERGEFIELD FirstName", "Priya")),
  para(run("Printed at "), simple('TIME \\@ "h:mm am/pm"', "9:30 am")),
  TABLE,
  para(run("Yours sincerely")),
  SECTION,
].join("");
const FOOTER = para(
  run("Ref "),
  field("MERGEFIELD Ref \\* Upper", "«Ref»"),
  run(" page "),
  field("PAGE", "1"),
);

const letter = (): string =>
  wordFileWithParts("Invitation.docx", LETTER, [
    { id: "rIdFooter1", file: "footer1.xml", kind: "footer", blocks: FOOTER },
  ]);
/** A line's words, after its anchor. */
const words = (line: string): string => line.replace(/^\{[0-9a-z]{6}\} /u, "");
const footerLines = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "header-footer.md"), "utf8").split("\n");

/** The tokens as Word's field codes (Alt+F9) show each field, before its last result. */
const DATED = '⟦field DATE \\@ "dddd d MMMM yyyy": "Monday 14 December 2026"⟧';
const ON = '⟦field MERGEFIELD InterviewDate \\@ "dddd d MMMM yyyy": "«InterviewDate»"⟧';
const AT = '⟦field MERGEFIELD InterviewTime \\@ "h:mm am/pm": "«InterviewTime»"⟧';
const PLACE =
  '⟦field IF { MERGEFIELD Location } = "Online" "The interview will be by video call with { MERGEFIELD Panel }." "The interview will be at our { MERGEFIELD Location } office.": "The interview will be at our «Location» office."⟧';
const FEE = '⟦field MERGEFIELD Fee \\# "£#,##0.00": "«Fee»"⟧';
const REF = '⟦field MERGEFIELD Ref \\* Upper: "«Ref»"⟧';

describe("a field's code in the folder", () => {
  it("shows where it sets the words: pictures, formats, an IF, a merge name unshown", async () => {
    const file = letter();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const lines = bodyLines(file).map(words);
    expect(lines).toEqual(
      expect.arrayContaining([
        DATED,
        `Interview on ${ON} at ${AT}`,
        'For ⟦field MERGEFIELD LastName \\* Upper: "«LastName»"⟧',
        PLACE,
        'Sent to ⟦field MERGEFIELD FirstName: "Priya"⟧',
        'Printed at ⟦field TIME \\@ "h:mm am/pm": "9:30 am"⟧',
        `| Fee | ${FEE} |`,
      ]),
    );
    expect(footerLines(file).some((l) => l.includes(`Ref ${REF} page ⟦field PAGE: "1"⟧`))).toBe(
      true,
    );
    const readme = readFileSync(join(`${file}.ao`, "README.md"), "utf8");
    expect(readme).toContain("A field shows its code where the code sets its words");
  });

  it("stays out where it decides nothing: no picture, a look-only format, «its name»", async () => {
    const file = letter();
    await runAo(["open", file], {});
    const lines = bodyLines(file).map(words);
    expect(lines).toEqual(
      expect.arrayContaining([
        '⟦field DATE: "14/12/2026"⟧',
        'Dear ⟦field MERGEFIELD: "«FirstName»"⟧,',
        'Our reference: ⟦field MERGEFIELD: "«Ref»"⟧',
      ]),
    );
    const section = SECTION.replace(/<w:footerReference[^>]*>/u, "");
    const body = `${para(run("Page "), field("PAGE", "1"))}${section}`;
    const plain = wordFileWithParts("Plain.docx", body, []);
    await runAo(["open", plain], {});
    expect(readFileSync(join(`${plain}.ao`, "README.md"), "utf8")).not.toContain(
      "A field shows its code",
    );
  });
});

describe("a save and a field with its code shown", () => {
  it("keeps a field a line keeps, in the body and a footer, code and all", async () => {
    const file = letter();
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) => l.replace("Interview on ", "Your interview is on ")),
    );
    const footer = join(`${file}.ao`, "header-footer.md");
    writeFileSync(footer, readFileSync(footer, "utf8").replace("Ref ⟦", "Our ref ⟦"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const xml = mainXml(file);
    expect(xml).toContain("Your interview is on ");
    expect(xml).toContain("MERGEFIELD InterviewDate \\@ &quot;dddd d MMMM yyyy&quot;");
    expect(mainXml(file, "/word/footer1.xml")).toContain("MERGEFIELD Ref \\* Upper");
    expect((await reopenedLines(file)).map(words)).toContain(`Your interview is on ${ON} at ${AT}`);
  });

  it("deletes a field whose words are written in its place, and names it by its name", async () => {
    const file = letter();
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) =>
        l
          .replace(ON, "Wednesday 3 March 2027")
          .replace(AT, "9:30 am")
          .replace(PLACE, "The interview will be by video call with Ravi Menon."),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(saved.text).toContain("(deleted ⟦field MERGEFIELD⟧, ⟦field MERGEFIELD⟧)");
    expect(saved.text).toContain("(deleted ⟦field IF⟧)");
    const xml = mainXml(file);
    expect(xml).toContain("Wednesday 3 March 2027");
    expect(xml).toContain("by video call with Ravi Menon.");
    expect(xml).not.toContain("MERGEFIELD InterviewDate");
    expect(xml).not.toContain("MERGEFIELD Location");
    expect(xml).toContain("DATE \\@ &quot;dddd d MMMM yyyy&quot;");
  });

  it("leaves the file byte for byte when nothing was edited", async () => {
    const file = letter();
    const before = readFileSync(file);
    await runAo(["open", file], {});
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(readFileSync(file).equals(before)).toBe(true);
  });
});
