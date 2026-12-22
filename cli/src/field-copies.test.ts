// A field typed whole on another line of the body is a copy of it, as a copy and paste in Word is: its code and its
// last result, on a new line, in a changed line, in a table cell, tracked or not, and moved when its first place loses
// it. A field the body does not hold, or one a copy would break, is still refused.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const esc = (t: string): string =>
  t.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll('"', "&quot;");
const run = (t: string): string => `<w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;
const mark = (type: string, inner = ""): string =>
  inner === ""
    ? `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
    : `<w:r><w:fldChar w:fldCharType="${type}">${inner}</w:fldChar></w:r>`;
const code = (t: string): string =>
  `<w:r><w:instrText xml:space="preserve">${esc(t)}</w:instrText></w:r>`;
/** A field as Word writes it: begin, its code, separate, its last result and end, each in a run of its own. */
const field = (instr: string, result: string, begin = mark("begin")): string =>
  `${begin}${code(` ${instr} `)}${mark("separate")}${run(result)}${mark("end")}`;
const simple = (instr: string, result: string): string =>
  `<w:fldSimple w:instr=" ${esc(instr)} ">${run(result)}</w:fldSimple>`;
const para = (...parts: string[]): string => `<w:p>${parts.join("")}</w:p>`;
const cell = (...parts: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(...parts)}</w:tc>`;

/** An IF whose condition and branches hold merge fields, as Word writes it. */
const IF_PLACE = [
  mark("begin"),
  code(" IF "),
  field("MERGEFIELD Site", "«Site»"),
  code(' = "Home" "At home." "At our '),
  field("MERGEFIELD Site", "«Site»"),
  code(' studio."'),
  mark("separate"),
  run("At our «Site» studio."),
  mark("end"),
].join("");
/** A field one of whose words is a pending insertion, which a copy would repeat with its change. */
const PENDING = field("MERGEFIELD Berth", "Berth 4").replace(
  run("Berth 4"),
  `${run("Berth ")}<w:ins w:id="90" w:author="Isolde Penwarren" w:date="2026-12-01T09:00:00Z">${run("4")}</w:ins>`,
);
/** A legacy text form field: its begin marker holds the form's data. */
const FORM = field(
  "FORMTEXT",
  "     ",
  mark("begin", '<w:ffData><w:name w:val="Text1"/><w:enabled/><w:textInput/></w:ffData>'),
);
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(run("Fee"))}${cell(run("£40"))}</w:tr></w:tbl>`;
const SECTION =
  '<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
const LETTER = [
  para(field('DATE \\@ "dddd d MMMM yyyy"', "Monday 14 December 2026")),
  para(run("Dear "), field("MERGEFIELD FirstName", "«FirstName»"), run(",")),
  para(IF_PLACE),
  para(run("Printed at "), simple('TIME \\@ "h:mm am/pm"', "9:30 am"), run(".")),
  para(run("Name: "), FORM),
  TABLE,
  para(run("Yours sincerely")),
  SECTION,
].join("");
const FOOTER = para(run("Page "), field("PAGE", "1"));

const letter = (first = ""): string =>
  wordFileWithParts("Letters.docx", first + LETTER, [
    { id: "rIdFooter1", file: "footer1.xml", kind: "footer", blocks: FOOTER },
  ]);
const words = (line: string): string => line.replace(/^\{[0-9a-z]{6}\} /u, "");
/** How many times the main part holds a field's code, as its instrText or its w:instr writes it. */
const codes = (file: string, instr: string): number => mainXml(file).split(esc(instr)).length - 1;

const DATED = '⟦field DATE \\@ "dddd d MMMM yyyy": "Monday 14 December 2026"⟧';
const NAMED = '⟦field MERGEFIELD: "«FirstName»"⟧';
const TIMED = '⟦field TIME \\@ "h:mm am/pm": "9:30 am"⟧';
const PLACE =
  '⟦field IF { MERGEFIELD Site } = "Home" "At home." "At our { MERGEFIELD Site } studio.": "At our «Site» studio."⟧';

describe("a field typed whole on another line of the body", () => {
  it.each([["direct", false] as const, ["tracked", true] as const])(
    "on new lines is a copy of it, code and result, %s",
    async (_, track) => {
      const file = letter();
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      expect(bodyLines(file).map(words)).toEqual(expect.arrayContaining([DATED, PLACE]));
      const added = [`[12 pt after] ${DATED}`, `Dear Flora, ${NAMED}`, PLACE];
      editBody(file, inserted("Yours sincerely", ...added));
      const saved = await runAo(["save", file], {});
      expect(saved.text).not.toContain("a save cannot add one");
      expect(saved.exit).toBe(0);
      expect(codes(file, ' DATE \\@ "dddd d MMMM yyyy" ')).toBe(2);
      expect(codes(file, " MERGEFIELD FirstName ")).toBe(2);
      expect(codes(file, " IF ")).toBe(2);
      expect(codes(file, " MERGEFIELD Site ")).toBe(4);
      const again = (await reopenedLines(file)).map(words);
      expect(again.filter((l) => l.endsWith(DATED))).toHaveLength(2);
      expect(again.some((l) => l.endsWith(`Dear Flora, ${NAMED}`))).toBe(true);
      expect(again.filter((l) => l.endsWith(PLACE))).toHaveLength(2);
      if (track) expect(mainXml(file)).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*DATE \\@/su);
    },
  );

  it("in a changed line, at its middle and in a table cell, goes where it is typed", async () => {
    const file = letter();
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.map((l) =>
        l
          .replace(`Printed at ${TIMED}.`, `Printed at ${TIMED} on ${DATED}.`)
          .replace("| Fee |", `| Fee due ${DATED} |`),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(codes(file, ' DATE \\@ "dddd d MMMM yyyy" ')).toBe(3);
    const xml = mainXml(file);
    const printed = xml.slice(xml.indexOf("Printed at"));
    expect(printed.indexOf("TIME")).toBeLessThan(printed.indexOf("DATE"));
    expect(printed.indexOf("DATE")).toBeLessThan(printed.indexOf("</w:p>"));
    const fee = xml.slice(xml.indexOf("due"));
    expect(fee.indexOf("DATE")).toBeGreaterThan(0);
    expect(fee.indexOf("DATE")).toBeLessThan(fee.indexOf("</w:tc>"));
    const again = (await reopenedLines(file)).map(words);
    expect(again).toContain(`Printed at ${TIMED} on ${DATED}.`);
    expect(again.some((l) => l.startsWith(`| Fee due ${DATED} |`))).toBe(true);
  });

  it("moves when its first place loses it", async () => {
    const file = letter();
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      lines.flatMap((l) =>
        words(l) === DATED ? [] : [l.replace("Yours sincerely", `Yours sincerely, ${DATED}`)],
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(codes(file, ' DATE \\@ "dddd d MMMM yyyy" ')).toBe(1);
    const xml = mainXml(file);
    expect(xml.indexOf("DATE")).toBeGreaterThan(xml.indexOf("Yours sincerely"));
  });

  it("is refused for a field the body lacks, or one with a pending change", async () => {
    const file = letter(para(run("Moored at "), PENDING));
    await runAo(["open", file], {});
    const form =
      bodyLines(file)
        .map(words)
        .find((l) => l.startsWith("Moored at "))
        ?.slice(10) ?? "";
    expect(form).toMatch(/^⟦field MERGEFIELD Berth: "Berth 4/u);
    editBody(file, inserted("Yours sincerely", 'Page ⟦field PAGE: "1"⟧', `Again: ${form}`));
    const saved = await runAo(["save", file], {});
    expect(saved.text).toContain('⟦field PAGE: "1"⟧ is not a field a save can copy here');
    expect(saved.text).toContain(`${form} is not a field a save can copy here`);
    expect(codes(file, " PAGE ")).toBe(0);
    expect(codes(file, " MERGEFIELD Berth ")).toBe(1);
  });

  it("is the older form field it names, with its data but its name, which a bookmark has once", async () => {
    const file = letter();
    await runAo(["open", file], {});
    const form = bodyLines(file).map(words).find((l) => l.startsWith("Name: "))?.slice(6) ?? "";
    expect(form).toMatch(/^⟦field FORMTEXT/u);
    editBody(file, inserted("Yours sincerely", `Again: ${form}`));
    const saved = await runAo(["save", file], {});
    expect(saved.text).not.toMatch(/Not saved|Not written/u);
    expect(codes(file, " FORMTEXT ")).toBe(2);
    expect(mainXml(file).match(/<w:name w:val="Text1"\/>/gu)).toHaveLength(1);
  });
});
