// The fields of a Word form made by one short line in the body: a text field that shows its prompt, a date in its
// format, a list, a check box, each a content control as Word's Developer tab makes one. A field typed as another field
// of the document shows itself is one of that kind, so a row or a line of a form is made again by its words.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, reopenedLines } from "./testing/files.ts";
import { turn } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, rPr = ""): string => `<w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...parts: string[]): string => `<w:p>${parts.join("")}</w:p>`;
const TOP = "Hire form";
const LAST = para(run("Signed on the quay."));
const cell = (content: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (...rows: string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}</w:tbl>`;

/** The file opened, its body edited and saved: what the save said. */
async function saved(
  file: string,
  edit: (lines: string[]) => string[],
  flags: readonly string[] = [],
): Promise<{ readonly exit: number; readonly text: string }> {
  await runAo(["open", file, ...flags], {});
  editBody(file, edit);
  return await runAo(["save", file], {});
}
const readme = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");
/** Each content control of the body, whole. */
const controls = (file: string): string[] =>
  mainXml(file).match(/<w:sdt>(?:(?!<\/w:sdt>).)*<\/w:sdt>/gsu) ?? [];
/** The default style's words marked as `lang`. */
function markNormal(file: string, lang: string): void {
  const styles = "/word/styles.xml" as PartName;
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, styles);
  const text = (read?.ok === true ? read.xml.text : "").replace(
    /(<w:style [^>]*w:default="1"[^>]*w:styleId="Normal"[^>]*>(?:(?!<\/w:style>).)*?)(<w:rPr>|<\/w:style>)/su,
    (_all, head: string, end: string) =>
      end === "<w:rPr>" ? `${head}<w:rPr><w:lang w:val="${lang}"/>` : `${head}<w:rPr><w:lang w:val="${lang}"/></w:rPr></w:style>`,
  );
  if (!text.includes(`<w:lang w:val="${lang}"/>`)) throw new Error("no default style");
  const r = replaceParts(opened.doc, [{ part: styles, text }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}
const TEXT = '⟦control "Your full name"⟧';
const DATE = '⟦control "Pick the day" · date d MMMM yyyy⟧';
const LIST = '⟦control "Choose a boat" · Rowing boat, Sailing boat, Canoe⟧';

describe("a new form field", () => {
  it("is made by its line: a text field, a date, a list and a check box, each showing its prompt in grey", async () => {
    const file = wordFile("Hire.docx", para(run(TOP)) + LAST);
    const r = await saved(
      file,
      inserted(TOP, `Name: ${TEXT}`, `Day: ${DATE}`, `Boat: ${LIST}`, "⟦check box ☐⟧ I can swim"),
    );
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const [name = "", day = "", boat = "", swim = ""] = controls(file);
    expect(name).toMatch(/<w:alias w:val="Name"\/>.*<w:showingPlcHdr\/><w:text\/><\/w:sdtPr>/su);
    expect(name).toMatch(/<w:rStyle w:val="PlaceholderText"\/>.*Your full name/su);
    expect(day).toContain('<w:dateFormat w:val="d MMMM yyyy"/>');
    expect(boat).toMatch(/<w:dropDownList>.*<w:listItem w:displayText="Canoe" w:value="Canoe"\/><\/w:dropDownList>/su);
    expect(swim).toMatch(/<w14:checked w14:val="0"\/>.*☐/su);
    expect(mainXml(file, "/word/styles.xml")).toMatch(/<w:style w:type="character" w:styleId="PlaceholderText">/u);
    const ids = [...mainXml(file).matchAll(/<w:id w:val="(-?\d+)"\/>/gu)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(4);
    const lines = (await reopenedLines(file)).join("\n");
    for (const l of [`Name: ${TEXT}`, 'Day: ⟦control "Pick the day"⟧', 'Boat: ⟦control "Choose a boat"⟧', "⟦check box ☐⟧ I can swim"])
      expect(lines).toContain(l);
    expect(readme(file)).toContain('"Boat" takes Rowing boat, Sailing boat or Canoe.');
    expect(readme(file)).toContain('A date field takes its date written as the field shows it: d MMMM yyyy for "Day".');
  });

  it("is then filled and ticked as any other, a list held to its entries", async () => {
    const file = wordFile("Hire.docx", para(run(TOP)) + LAST);
    await saved(file, inserted(TOP, `Day: ${DATE}`, `Boat: ${LIST}`, "⟦check box ☐⟧ I can swim"));
    const fill = (boat: string) => (lines: string[]) =>
      lines.map((l) =>
        l.replace("Pick the day", "2 June 2027").replace("Choose a boat", boat).replace("☐", "☒"),
      );
    const no = await saved(file, fill("Raft"));
    expect(no.text).toContain('"Boat"; it needs one of: "Rowing boat", "Sailing boat", "Canoe".');
    const yes = await saved(file, fill("Canoe"), ["--fresh"]);
    expect(yes.text).not.toMatch(/Not written|Not saved/u);
    const [day = "", boat = "", swim = ""] = controls(file);
    expect(day).toMatch(/w:fullDate="2027-06-02T00:00:00Z".*2 June 2027/su);
    expect(boat).toMatch(/<w:t[^>]*>Canoe<\/w:t>/u);
    expect(boat + day).not.toMatch(/showingPlcHdr|PlaceholderText/u);
    expect(swim).toMatch(/<w14:checked w14:val="1"\/>.*☒/su);
  });

  it("stands in the place of a blank line's rule, in the look of the words there", async () => {
    const file = wordFile("Hire.docx", para(run("Name: "), run("________", "<w:rPr><w:b/></w:rPr>")) + LAST);
    const r = await saved(file, (lines) => lines.map((l) => l.replace(/\*\*_+\*\*|_{8}/u, TEXT)));
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(controls(file)).toHaveLength(1);
    expect((await reopenedLines(file)).join("\n")).toContain(`Name: ${TEXT}`);
  });

  it("goes into the cells of a new table", async () => {
    const file = wordFile("Hire.docx", para(run(TOP)) + LAST);
    const r = await saved(
      file,
      inserted(TOP, "⟦table⟧", `| Name | ${TEXT} |`, `| Boat | ${LIST} |`, "| Paid | ⟦check box ☐⟧ |"),
    );
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(controls(file)).toHaveLength(3);
    expect(mainXml(file)).toMatch(/<w:tc>(?:(?!<\/w:tc>).)*<w:dropDownList>/su);
    // Each is named by the words of the cell before it, as Word shows over it.
    expect(controls(file).map((c) => /<w:alias w:val="([^"]*)"\/>/u.exec(c)?.[1])).toEqual(["Name", "Boat", undefined]);
  });

  it("in a cell that stands is named by the cell before it, in the file and in what its list takes", async () => {
    const blank = (label: string): string => cell(para(run(label))) + cell(para());
    const file = wordFile("Hire.docx", table(blank("Name"), blank("Boat")) + LAST);
    const r = await saved(file, (lines) => lines.map((l) => l.replace("| Boat |  |", `| Boat | ${LIST} |`)));
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(controls(file).join("")).toContain('<w:alias w:val="Boat"/>');
    expect(readme(file)).toContain('"Boat" takes Rowing boat, Sailing boat or Canoe.');
  });

  it("takes a value it can hold in place of a prompt", async () => {
    const file = wordFile("Hire.docx", para(run(TOP)) + LAST);
    await saved(
      file,
      inserted(TOP, 'Day: ⟦control "03/05/2027" · date dd/MM/yyyy⟧', 'Boat: ⟦control "Canoe" · Canoe, Raft⟧', "⟦check box ☒⟧ Paid"),
    );
    const [day = "", boat = "", paid = ""] = controls(file);
    expect(day).toMatch(/w:fullDate="2027-05-03T00:00:00Z".*03\/05\/2027/su);
    expect(day + boat).not.toContain("showingPlcHdr");
    expect(boat).toMatch(/<w:t[^>]*>Canoe<\/w:t>/u);
    expect(paid).toContain('<w14:checked w14:val="1"/>');
  });

  it.each([
    ["a German style in a file marked American", "de-DE", ["Bitte bis Montag schicken."], "Montag", ["de-DE", "dd.MM.yyyy"]],
    ["German words in a file marked American", null, ["Bitte das Boot bis zum Abend auf die Insel und nicht in den Hafen bringen, es ist für die Kinder."], "Abend", ["de-DE", "dd.MM.yyyy"]],
    ["words that write 14 May 2027", null, ["The boat leaves on Friday 14 May 2027."], "Tag", ["en-US", "d MMMM yyyy"]],
    ["words that write May 14, 2027", null, ["The boat leaves on Friday, May 14, 2027."], "Day", ["en-US", "MMMM d, yyyy"]],
  ])("a date with no format takes the one of %s", async (_, lang, texts, label, [lid, format]) => {
    const file = wordFile("Hire.docx", para(run(TOP)) + texts.map((t) => para(run(t))).join("") + LAST);
    if (lang !== null) markNormal(file, lang);
    const r = await saved(file, inserted(TOP, `${label}: ⟦control "Pick" · date⟧`));
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(controls(file)[0]).toContain(`<w:dateFormat w:val="${format}"/><w:lid w:val="${lid}"/>`);
  });

  it("with changes tracked goes with the line it stands on when the change is rejected, and stays when accepted", async () => {
    for (const verdict of ["reject", "accept"] as const) {
      const file = wordFile("Hire.docx", para(run(TOP)) + LAST);
      const before = mainXml(file);
      const r = await saved(file, inserted(TOP, `Boat: ${LIST}`), ["--track"]);
      expect(r.text).not.toMatch(/Not written|Not saved/u);
      const [start = "", end = ""] = ["Start", "End"].map(
        (x) => new RegExp(`<w:customXmlInsRange${x} w:id="(\\d+)"`, "u").exec(mainXml(file))?.[1] ?? x,
      );
      expect(start).toBe(end);
      turn(file, () => true, "your pending", `your ${verdict}`);
      const done = await runAo(["save", file], {});
      expect(done.text).not.toMatch(/Not written|Not saved/u);
      const now = mainXml(file);
      expect(now).not.toMatch(/customXmlInsRange|<w:ins /u);
      if (verdict === "reject") expect(now.replace(/\s/gu, "")).toBe(before.replace(/\s/gu, ""));
      else expect(controls(file)).toHaveLength(1);
    }
  });

  it("a date with no format is in the order of the dates the same save writes, on other lines too", async () => {
    const file = wordFile("Hire.docx", LAST);
    const lines = ["Boats go out on Friday 14 May 2027.", "", "⟦table⟧", '| Born | ⟦control "Pick" · date⟧ |', '| Name | ⟦control "Name"⟧ |'];
    const r = await saved(file, (had) => [...lines, "", ...had]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(controls(file)[0]).toContain('<w:dateFormat w:val="d MMMM yyyy"/>');
  });

  it("that no form of a field reads is refused with the lines that make one", async () => {
    const file = wordFile("Hire.docx", para(run(TOP)) + LAST);
    for (const typed of ['⟦control "Boat" · Canoe⟧', '⟦drop-down "Canoe, Raft"⟧', "⟦date⟧", '⟦control "Day" · date soon⟧']) {
      const r = await saved(file, inserted(TOP, `Here: ${typed}`), ["--fresh"]);
      expect(r.text).toContain('⟦control "Pick a date" · date d MMMM yyyy⟧');
      expect(r.text).toContain('⟦control "Choose" · First, Second⟧');
      expect(r.text).toContain("⟦check box ☐⟧");
    }
  });

  it("with a date its format writes otherwise is refused with the date as the field shows it", async () => {
    const file = wordFile("Hire.docx", para(run(TOP)) + LAST);
    const r = await saved(file, inserted(TOP, 'Day: ⟦control "3 May 2027" · date dd/MM/yyyy⟧'));
    expect(r.text).toContain('"03/05/2027"');
    expect(controls(file)).toHaveLength(0);
  });
});

/** A form's own list, bound to data and named for the program that reads it. */
const NAMES = '<w:alias w:val="Boat"/><w:tag w:val="boat_kind"/>';
const BINDING = '<w:dataBinding w:xpath="/hire/boat" w:storeItemID="{0A0A0A0A-1111-2222-3333-444444444444}"/>';
const entry = (x: string): string => `<w:listItem w:displayText="${x}" w:value="${x}"/>`;
const OWN_LIST = `<w:sdt><w:sdtPr>${NAMES}<w:id w:val="51"/><w:showingPlcHdr/>${BINDING}<w:dropDownList>${entry("Canoe")}${entry("Raft")}</w:dropDownList></w:sdtPr><w:sdtContent>${run("Choose a boat")}</w:sdtContent></w:sdt>`;

describe("a field typed in another's place", () => {
  it.each([[[]], [["--track"]]])("keeps the names and the data it had, its list the one typed %s", async (flags) => {
    const file = wordFile("Hire.docx", para(run("Boat: "), OWN_LIST, run(" and "), OWN_LIST.replace("boat_kind", "second").replace('"51"', '"52"').replace("Choose a boat", "Another")) + LAST);
    const r = await saved(
      file,
      (lines) => lines.map((l) => l.replace('⟦control "Choose a boat"⟧', '⟦control "Choose a boat" · Canoe, Raft, Punt⟧')),
      flags,
    );
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const now = controls(file).find((c) => c.includes("Punt")) ?? "";
    expect(now).toContain(NAMES);
    expect(now).toMatch(/<w:showingPlcHdr\/><w:dataBinding [^>]*\/><w:dropDownList>/u);
    expect(now).not.toContain('w:val="51"');
    expect(controls(file).filter((c) => c.includes('"second"'))).toHaveLength(1);
  });

  it("of another kind keeps its names alone", async () => {
    const file = wordFile("Hire.docx", para(run("Boat: "), OWN_LIST) + LAST);
    await saved(file, (lines) => lines.map((l) => l.replace('⟦control "Choose a boat"⟧', '⟦control "Pick" · date dd/MM/yyyy⟧')));
    const [now = ""] = controls(file);
    expect(now).toContain(NAMES);
    expect(now).toContain("<w:date>");
    expect(now).not.toContain("dataBinding");
  });
});

describe("a field typed as another of the document shows", () => {
  const items = ["Pontoon", "Mooring"].map((x) => `<w:listItem w:displayText="${x}" w:value="${x}"/>`).join("");
  const own = (kind: string, words: string): string =>
    `<w:sdt><w:sdtPr><w:alias w:val="Where"/><w:tag w:val="w1"/><w:id w:val="31"/><w:showingPlcHdr/>${kind}</w:sdtPr><w:sdtContent>${run(words)}</w:sdtContent></w:sdt>`;

  it("is one of its kind, with a name and an id of its own", async () => {
    const file = wordFile(
      "Hire.docx",
      table(
        cell(para(run("Morning"))) + cell(para(own(`<w:dropDownList>${items}</w:dropDownList>`, "Choose a place"))),
      ) + LAST,
    );
    const r = await saved(file, (lines) =>
      lines.flatMap((l) => (l.includes("Morning") ? [l, '| Evening | ⟦control "Choose a place"⟧ |'] : [l])),
    );
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const [, evening = ""] = controls(file);
    expect(evening).toContain(items);
    expect(evening).toContain("<w:showingPlcHdr/>");
    expect(evening).not.toMatch(/w:val="(?:31|w1|Where)"/u);
  });

  it("is an older field with its data, and no name a bookmark has", async () => {
    const mark = (type: string, data = ""): string =>
      `<w:r><w:fldChar w:fldCharType="${type}">${data}</w:fldChar></w:r>`;
    const older = `<w:bookmarkStart w:id="4" w:name="Berth"/>${mark("begin", '<w:ffData><w:name w:val="Berth"/><w:enabled/><w:textInput><w:maxLength w:val="12"/></w:textInput></w:ffData>')}<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r>${mark("separate")}${run("none", "<w:rPr><w:noProof/></w:rPr>")}${mark("end")}<w:bookmarkEnd w:id="4"/>`;
    const file = wordFile("Hire.docx", para(run(TOP)) + para(run("Berth: "), older) + LAST);
    const r = await saved(file, inserted(TOP, 'Buoy: ⟦field FORMTEXT: "none"⟧'));
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const xml = mainXml(file);
    expect(xml.match(/<w:maxLength w:val="12"\/>/gu)).toHaveLength(2);
    expect(xml.match(/<w:name w:val="Berth"\/>/gu)).toHaveLength(1);
    expect(xml.match(/w:name="Berth"/gu)).toHaveLength(1);
    expect(bodyLines(file).join("\n")).toContain('Buoy: ⟦field FORMTEXT: "none"⟧');
  });
});
