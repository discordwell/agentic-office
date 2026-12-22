// A field typed whole in a new table cell is a copy of it, as on a body line and as a copy and paste in Word is: in a
// new row, first or last, a new table, a new column and a cell's new paragraph. A field token no field of the body
// lets copy is refused in words that hold, with a line to write that leaves it out, and is never written into the
// file as its characters.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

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
/** A field as other tools write it: one w:fldSimple round its result. */
const simple = (instr: string, result: string): string =>
  `<w:fldSimple w:instr=" ${esc(instr)} ">${run(result)}</w:fldSimple>`;
const para = (...parts: string[]): string => `<w:p>${parts.join("")}</w:p>`;
const cell = (...parts: string[]): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(...parts)}</w:tc>`;
const row = (a: string, b: string): string => `<w:tr>${cell(run(a))}${cell(run(b))}</w:tr>`;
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
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${row("Fee", "£40")}${row("Paid", "No")}</w:tbl>`;
const BODY = [
  para(field('DATE \\@ "dddd d MMMM yyyy"', "Monday 14 December 2026")),
  para(run("Printed at "), simple('TIME \\@ "h:mm am/pm"', "9:30 am"), run(".")),
  para(run("Name: "), FORM),
  para(run("Fees follow.")),
  TABLE,
  para(run("Yours sincerely")),
].join("");

const DATED = '⟦field DATE \\@ "dddd d MMMM yyyy": "Monday 14 December 2026"⟧';
const TIMED = '⟦field TIME \\@ "h:mm am/pm": "9:30 am"⟧';
/** A field no line of the body shows. */
const PAGES = '⟦field NUMPAGES: "3"⟧';

const fees = (first = ""): string => wordFile("Fees.docx", first + BODY);
const words = (line: string): string => line.replace(/^\{[0-9a-z]{6}\} /u, "");
/** How many times the main part holds a field's code, as its instrText or its w:instr writes it. */
const codes = (file: string, instr: string): number => mainXml(file).split(esc(instr)).length - 1;
/** The words the main part shows, its w:t elements' text. */
const shown = (file: string): string =>
  [...mainXml(file).matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join("");
const DATE_CODE = ' DATE \\@ "dddd d MMMM yyyy" ';
const TIME_CODE = ' TIME \\@ "h:mm am/pm" ';
/** Each row line, with `edit` applied to the one whose words are `row`. */
const rowEdit =
  (edits: Readonly<Record<string, string>>) =>
  (lines: string[]): string[] =>
    lines.map((l) => {
      const key = Object.keys(edits).find((k) => words(l) === k);
      return key === undefined ? l : l.replace(key, edits[key] ?? key);
    });

async function saveOf(file: string): Promise<{ exit: number; text: string }> {
  const saved = await runAo(["save", file], {});
  return { exit: saved.exit, text: saved.text };
}

describe("a field typed whole in a new table cell", () => {
  it.each([["direct", false] as const, ["tracked", true] as const])(
    "in a new first row and a new last row is a copy of it, %s",
    async (_, track) => {
      const file = fees();
      await runAo(["open", file, ...(track ? ["--track"] : [])], {});
      editBody(file, (lines) =>
        lines.flatMap((l) =>
          words(l) === "| Fee | £40 |"
            ? [`| Date | ${DATED} |`, l]
            : words(l) === "| Paid | No |"
              ? [l, `| Time | ${TIMED} |`]
              : [l],
        ),
      );
      expect(await saveOf(file)).toMatchObject({ exit: 0 });
      expect(codes(file, DATE_CODE)).toBe(2);
      expect(codes(file, TIME_CODE)).toBe(2);
      expect(shown(file)).not.toContain("⟦");
      const again = await reopenedLines(file);
      expect(again.some((l) => l.includes("| Date |") && l.includes(DATED))).toBe(true);
      expect(again.some((l) => l.includes("| Time |") && l.includes(TIMED))).toBe(true);
    },
  );

  it("in a new table is a copy of it", async () => {
    const file = fees();
    await runAo(["open", file], {});
    editBody(file, inserted(TIMED, `| Due | ${DATED} |`, `| At | ${TIMED} |`));
    expect(await saveOf(file)).toMatchObject({ exit: 0 });
    expect(codes(file, DATE_CODE)).toBe(2);
    expect(codes(file, TIME_CODE)).toBe(2);
    expect(shown(file)).not.toContain("⟦");
    expect(mainXml(file).match(/<w:tbl>/gu)).toHaveLength(2);
  });

  it("in a new last column is a copy of it", async () => {
    const file = fees();
    await runAo(["open", file], {});
    editBody(
      file,
      rowEdit({
        "| Fee | £40 |": `| Fee | £40 | ${DATED} |`,
        "| Paid | No |": `| Paid | No | ${TIMED} |`,
      }),
    );
    expect(await saveOf(file)).toMatchObject({ exit: 0 });
    expect(codes(file, DATE_CODE)).toBe(2);
    expect(codes(file, TIME_CODE)).toBe(2);
    expect(shown(file)).not.toContain("⟦");
    const again = (await reopenedLines(file)).map(words);
    expect(again).toEqual(
      expect.arrayContaining([`| Fee | £40 | ${DATED} |`, `| Paid | No | ${TIMED} |`]),
    );
  });

  it("in a cell's new paragraph is a copy of it", async () => {
    const file = fees();
    await runAo(["open", file], {});
    editBody(file, rowEdit({ "| Fee | £40 |": `| Fee ¶ ${DATED} | £40 |` }));
    expect(await saveOf(file)).toMatchObject({ exit: 0 });
    expect(codes(file, DATE_CODE)).toBe(2);
    expect(shown(file)).not.toContain("⟦");
    const xml = mainXml(file);
    const fee = xml.slice(xml.indexOf(">Fee<"));
    expect(fee.indexOf("DATE")).toBeGreaterThan(0);
    expect(fee.indexOf("DATE")).toBeLessThan(fee.indexOf("</w:tc>"));
  });
});

describe("a field token no field of the body lets copy, typed in a new table cell", () => {
  /** The receipt's lines to write instead; a refusal that keeps the token would ask for the same line again. */
  const insteads = (text: string): string[] =>
    text.split("\n").filter((l) => l.trimStart().startsWith("write instead:"));

  it("in a new first column is refused, every row named, and never written as text", async () => {
    const file = fees();
    await runAo(["open", file], {});
    editBody(
      file,
      rowEdit({
        "| Fee | £40 |": `| ${PAGES} | Fee | £40 |`,
        "| Paid | No |": "| 3 | Paid | No |",
      }),
    );
    const saved = await saveOf(file);
    expect(saved.exit).toBe(1);
    expect(shown(file)).not.toContain("⟦");
    expect(codes(file, " NUMPAGES ")).toBe(0);
    const at = (row: string): number => bodyLines(file).findIndex((l) => words(l) === row) + 1;
    expect(saved.text).toContain(`body.md line ${at(`| ${PAGES} | Fee | £40 |`)}:`);
    expect(saved.text).toContain(`body.md line ${at("| 3 | Paid | No |")}:`);
    expect(insteads(saved.text).length).toBeGreaterThan(0);
    for (const l of insteads(saved.text)) expect(l).not.toContain("⟦field");
  });

  it("in a new row is refused in words that hold, with a line to write that leaves it out", async () => {
    const file = fees(para(run("Moored at "), PENDING));
    await runAo(["open", file], {});
    const form =
      bodyLines(file)
        .map(words)
        .find((l) => l.startsWith("Moored at "))
        ?.slice(10) ?? "";
    expect(form).toMatch(/^⟦field MERGEFIELD Berth: "Berth 4/u);
    editBody(file, inserted("| Paid | No |", `| Berth | ${form} |`));
    const saved = await saveOf(file);
    expect(saved.exit).toBe(1);
    // The body shows the field, so "not in the document" would not hold.
    expect(saved.text).not.toContain(`${form} is not in the document`);
    expect(saved.text).toContain(form);
    expect(insteads(saved.text).length).toBeGreaterThan(0);
    for (const l of insteads(saved.text)) expect(l).not.toContain("⟦field");
    expect(codes(file, " MERGEFIELD Berth ")).toBe(1);
  });
});
