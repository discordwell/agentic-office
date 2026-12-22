// The fields of a Word form filled as a person fills them: a content control with no tag, as Word inserts one, two
// that share a tag, one that holds its whole paragraph or its whole table cell, a drop-down held to its list, and the
// older form fields. What is written takes the control's own look, and its prompt and the prompt's grey go.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const PROMPT = "Click or tap here to enter text.";
const GREY = '<w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr>';
const run = (text: string, rPr = ""): string =>
  `<w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...parts: string[]): string => `<w:p>${parts.join("")}</w:p>`;

let id = 70;
/** A content control showing its prompt, of this kind, round `content`. */
const control = (kind: string, content: string, more = ""): string =>
  `<w:sdt><w:sdtPr>${more}<w:id w:val="${++id}"/><w:showingPlcHdr/>${kind}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const text = (more = "", kind = "<w:text/>"): string => control(kind, run(PROMPT, GREY), more);
const tag = (name: string): string => `<w:alias w:val="${name}"/><w:tag w:val="${name}"/>`;
const LIST =
  '<w:dropDownList><w:listItem w:displayText="Rowing boat" w:value="row"/><w:listItem w:displayText="Sailing boat" w:value="sail"/><w:listItem w:displayText="Canoe" w:value="canoe"/></w:dropDownList>';
const DAY =
  '<w:date><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-GB"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>';
const BOX =
  '<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>';

const cell = (content: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const table = (...rows: string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join("")}</w:tbl>`;

const mark = (type: string, data = ""): string =>
  data === ""
    ? `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
    : `<w:r><w:fldChar w:fldCharType="${type}">${data}</w:fldChar></w:r>`;
/** An older form field, its data in its begin marker (ECMA-376 17.16.17). */
const older = (code: string, data: string, result: string): string =>
  [
    mark("begin", `<w:ffData><w:name w:val="F${++id}"/><w:enabled/><w:calcOnExit w:val="0"/>${data}</w:ffData>`),
    `<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>`,
    mark("separate"),
    result,
    mark("end"),
  ].join("");
const EMPTY = "\u2002\u2002\u2002\u2002\u2002";
const olderText = (input = "<w:textInput/>", result = EMPTY): string =>
  older("FORMTEXT", input, run(result, "<w:rPr><w:b/></w:rPr>"));
const olderList = (chosen = ""): string =>
  older(
    "FORMDROPDOWN",
    `<w:ddList>${chosen}<w:listEntry w:val="North shore"/><w:listEntry w:val="South shore"/><w:listEntry w:val="Island"/></w:ddList>`,
    "",
  );

const olderBox = (): string =>
  older("FORMCHECKBOX", '<w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox>', "");

const shown = (words: string): string => `⟦control "${words}"⟧`;
/** The lines with, on the line that holds `on`, `from` written as `to`. */
const written =
  (on: string, from: string, to: string) =>
  (lines: string[]): string[] =>
    lines.map((l) => (l.includes(on) ? l.replace(from, () => to) : l));

/** The file opened, its body edited and saved: what the save said. */
async function saved(
  file: string,
  edits: readonly ((lines: string[]) => string[])[],
  flags: readonly string[] = [],
): Promise<{ readonly exit: number; readonly text: string }> {
  await runAo(["open", file, ...flags], {});
  for (const e of edits) editBody(file, e);
  return await runAo(["save", file], {});
}
const readme = (file: string): string => readFileSync(join(`${file}.ao`, "README.md"), "utf8");
/** Each content control of the body, whole. */
const controls = (file: string): string[] =>
  mainXml(file).match(/<w:sdt>(?:(?!<\/w:sdt>).)*<\/w:sdt>/gsu) ?? [];

describe("a content control of a form", () => {
  it("with no tag, as Word inserts one, takes the words written between its quotes", async () => {
    const file = wordFile("Berth.docx", para(run("Phone: "), text(), run(" Fax: "), text()));
    const r = await saved(file, [written("Fax", `Fax: ${shown(PROMPT)}`, `Fax: ${shown("0117 496 0112")}`)]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const [phone = "", fax = ""] = controls(file);
    expect(phone).toContain(PROMPT);
    expect(fax).toContain("0117 496 0112");
    expect(fax).not.toMatch(/PlaceholderText|showingPlcHdr/u);
    expect((await reopenedLines(file)).join("\n")).toContain(
      `Phone: ${shown(PROMPT)} Fax: ${shown("0117 496 0112")}`,
    );
  });

  it("is filled alone where another has the same tag", async () => {
    const who = tag("skipper");
    const file = wordFile("Berth.docx", para(run("Skipper: "), text(who)) + para(run("Mate: "), text(who)));
    const r = await saved(file, [
      written("Skipper", shown(PROMPT), shown("Ines Moura")),
      written("Mate", shown(PROMPT), shown("Tomas Rey")),
    ]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const again = (await reopenedLines(file)).join("\n");
    expect(again).toContain(`Skipper: ${shown("Ines Moura")}`);
    expect(again).toContain(`Mate: ${shown("Tomas Rey")}`);
  });

  it("that holds its whole paragraph is shown and filled as one among words is", async () => {
    const file = wordFile(
      "Berth.docx",
      para(run("Notes")) +
        control("<w:text/>", para(run(PROMPT, GREY))) +
        control(LIST, para(run("Choose an item.", GREY))) +
        control(DAY, para(run("Click or tap to enter a date.", GREY))) +
        para(run("End")),
    );
    await runAo(["open", file], {});
    const lines = bodyLines(file).join("\n");
    for (const p of [PROMPT, "Choose an item.", "Click or tap to enter a date."])
      expect(lines).toContain(shown(p));
    const r = await saved(file, [
      written(PROMPT, PROMPT, "Two bunks"),
      written("Choose", "Choose an item.", "Canoe"),
      written("enter a date", "Click or tap to enter a date.", "3 May 2027"),
    ]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const all = controls(file);
    expect(all).toHaveLength(3);
    for (const c of all) expect(c).not.toMatch(/PlaceholderText|showingPlcHdr/u);
    expect(all[0]).toContain("Two bunks");
    expect(all[1]).toContain("Canoe");
    expect(all[2]).toMatch(/w:fullDate="2027-05-03T00:00:00Z"/u);
  });

  it.each([
    ["with a prompt of its own", '<w:placeholder><w:docPart w:val="DefaultPlaceholder_-1854013440"/></w:placeholder>'],
    ["with none", ""],
  ])("of rich text %s takes words, and others after them", async (_, prompt) => {
    const file = wordFile(
      "Berth.docx",
      para(run("Notes")) + control("", para(run(PROMPT, GREY)), prompt) + para(run("End")),
    );
    const r = await saved(file, [written(PROMPT, PROMPT, "Two bunks")]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(controls(file)[0]).not.toMatch(/PlaceholderText|showingPlcHdr/u);
    const again = await saved(file, [written("Two bunks", "Two bunks", "Three bunks")]);
    expect(again.text).not.toMatch(/Not written|Not saved/u);
    expect((await reopenedLines(file)).join("\n")).toContain(shown("Three bunks"));
  });

  it("round a whole table cell is shown, filled and ticked in its row", async () => {
    const file = wordFile(
      "Berth.docx",
      para(run("Boat")) +
        table(
          cell(para(run("Name"))) + control("<w:text/>", cell(para(run(PROMPT, GREY)))),
          cell(para(run("Insured"))) + control(BOX, cell(para(run("☐")))).replace("<w:showingPlcHdr/>", ""),
        ) +
        para(run("End")),
    );
    await runAo(["open", file], {});
    const lines = bodyLines(file).join("\n");
    expect(lines).toContain(`| Name | ${shown(PROMPT)} |`);
    expect(lines).toContain("| Insured | ⟦check box ☐⟧ |");
    const r = await saved(file, [
      written("Name", PROMPT, "Nettleby"),
      written("Insured", "☐", "☒"),
    ]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const [name = "", insured = ""] = controls(file);
    expect(name).toContain("Nettleby");
    expect(name).not.toMatch(/PlaceholderText|showingPlcHdr/u);
    expect(insured).toContain('<w14:checked w14:val="1"/>');
    expect(insured).toContain("☒");
  });

  it("with nothing in it takes words", async () => {
    const empty = control("<w:text/>", para()).replace("<w:showingPlcHdr/>", "");
    const file = wordFile("Berth.docx", para(run("Notes")) + empty + para(run("End")));
    const r = await saved(file, [written('control ""', '""', '"Two bunks"')]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(mainXml(file)).toMatch(/<w:sdtContent><w:p>.*Two bunks.*<\/w:p><\/w:sdtContent>/su);
  });

  it("is written tracked when changes are tracked", async () => {
    const file = wordFile("Berth.docx", para(run("Notes")) + control("<w:text/>", para(run(PROMPT, GREY))) + para(run("End")));
    const r = await saved(file, [written(PROMPT, PROMPT, "Two bunks")], ["--track"]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const [c = ""] = controls(file);
    expect(c).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*Two bunks/su);
    expect(c).toMatch(/<w:del [^>]*>(?:(?!<\/w:del>).)*Click or tap here/su);
  });

  it("whose content is locked is left, and the refusal says so", async () => {
    const file = wordFile("Berth.docx", para(run("Berth: "), text('<w:lock w:val="contentLocked"/>')));
    const r = await saved(file, [written("Berth", PROMPT, "B14")]);
    expect(r.exit).toBe(1);
    expect(r.text).toMatch(/locked/u);
    expect(mainXml(file)).not.toContain("B14");
  });
});

describe("a drop-down", () => {
  const file = (): string =>
    wordFile("Berth.docx", para(run("Kind: "), control(LIST, run("Choose an item.", GREY), tag("kind"))));

  it("has its list in README.md", async () => {
    const f = file();
    await runAo(["open", f], {});
    expect(readme(f)).toContain('"kind" takes Rowing boat, Sailing boat or Canoe');
  });

  it("takes an item as it reads, and refuses the value kept behind one with its list", async () => {
    const f = file();
    const r = await saved(f, [written("Kind", "Choose an item.", "sail")]);
    expect(r.exit).toBe(1);
    expect(r.text).toContain('"Rowing boat", "Sailing boat", "Canoe"');
    expect(mainXml(f)).toContain("Choose an item.");
    const g = file();
    expect((await saved(g, [written("Kind", "Choose an item.", "Sailing boat")])).exit).toBe(0);
    expect(controls(g)[0]).toContain(">Sailing boat<");
  });
});

describe("a tick and an older field's entry, with changes tracked", () => {
  it("are saved beside the tracked words, and said not to be tracked", async () => {
        const inline = control(BOX, run("☐")).replace("<w:showingPlcHdr/>", "");
    const file = wordFile(
      "Berth.docx",
      para(inline, run(" Insured")) +
        control(BOX, para(run("☐"))).replace("<w:showingPlcHdr/>", "") +
        para(olderBox(), run(" Member")) +
        para(run("Shore: "), olderList()) +
        para(run("Name: "), text()),
    );
    const r = await saved(
      file,
      [
        (lines) => lines.map((l) => l.replace("☐", "☒")),
        written("Shore", "North shore", "Island"),
        written("Name", PROMPT, "Ines Moura"),
      ],
      ["--track"],
    );
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(r.exit).toBe(0);
    expect(r.text.match(/check box 1 ticked \(not tracked: Word records no change of a tick\)/gu)).toHaveLength(3);
    expect(r.text).toContain('form field filled: "Island" (not tracked: Word records no change of an entry chosen in an older drop-down)');
    expect(r.text).toMatch(/form field filled: "Ines Moura"$/mu);
    const xml = mainXml(file);
    expect(xml.match(/<w14:checked w14:val="1"\/>/gu)).toHaveLength(2);
    expect(xml).toMatch(/<w:checkBox>(?:(?!<\/w:checkBox>).)*<w:checked(?: w:val="1")?\/>/su);
    expect(xml).toContain('<w:result w:val="2"/>');
  });
});

describe("a control that holds its whole paragraph", () => {
  const file = (): string =>
    wordFile(
      "Berth.docx",
      para(run("Notes")) + control("<w:text/>", para(run(PROMPT, GREY))) + para(run("End")),
    );

  it.each([[[]], [["--track"]]])("goes when its own words are written in its place (%j)", async (flags) => {
    const f = file();
    const r = await saved(f, [written(PROMPT, shown(PROMPT), PROMPT)], flags);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const again = (await reopenedLines(f)).map((l) => l.replace(/^\{\w+\} /u, ""));
    expect(again).toContain(PROMPT);
    expect(again.join("\n")).not.toContain("⟦control");
  });

  it("goes with its line", async () => {
    const f = file();
    const r = await saved(f, [(lines) => lines.filter((l) => !l.includes(PROMPT))]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(mainXml(f)).not.toContain("<w:sdt>");
    expect((await reopenedLines(f)).join("\n")).toMatch(/Notes\n.*End/u);
  });

  it("does not take in a line written under it", async () => {
    const f = file();
    const r = await saved(f, [inserted(PROMPT, "Signed at the office.")]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(controls(f)[0]).not.toContain("Signed at the office.");
    expect(mainXml(f)).toMatch(/<\/w:sdt><w:p[ >](?:(?!<\/w:p>).)*Signed at the office\./su);
  });

  it("takes words beside it, and stands among them", async () => {
    const f = file();
    const r = await saved(f, [written(PROMPT, shown(PROMPT), `Remarks: ${shown(PROMPT)} (if any)`)]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect((await reopenedLines(f)).join("\n")).toContain(`Remarks: ${shown(PROMPT)} (if any)`);
  });
});

describe("an older form field", () => {
  it("for text shows its words and takes others in their look", async () => {
    const file = wordFile("Berth.docx", para(run("Name: "), olderText()) + para(run("Club: "), olderText("<w:textInput/>", "Avon SC")));
    await runAo(["open", file], {});
    expect(bodyLines(file).join("\n")).toContain('Club: ⟦field FORMTEXT: "Avon SC"⟧');
    const r = await saved(file, [
      (lines) => lines.map((l) => (l.includes("Name: ") ? l.replace(/: "[^"]*"⟧/u, ': "Ines Moura"⟧') : l)),
      written("Club", "Avon SC", "Bar SC"),
    ]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const xml = mainXml(file);
    expect(xml).toMatch(/<w:rPr><w:b\/><\/w:rPr><w:t[^>]*>Ines Moura<\/w:t>/u);
    expect(xml).toContain("Bar SC");
    expect(xml).not.toContain("Avon SC");
    expect(xml).not.toContain(EMPTY);
    expect(xml.match(/<w:textInput\/>/gu)).toHaveLength(2);
    expect(xml.match(/w:fldCharType="end"/gu)).toHaveLength(2);
  });

  it("for text that holds nothing shows empty quotes, takes words between them and shows them again once emptied", async () => {
    const file = wordFile(
      "Berth.docx",
      para(run("Name: "), olderText()) +
        para(run("Mooring: "), olderText("<w:textInput/>", "")) +
        para(run("Club: "), olderText("<w:textInput/>", "Avon SC")) +
        para(run("Boat: "), olderText()),
    );
    await runAo(["open", file], {});
    const none = '⟦field FORMTEXT: ""⟧';
    const lines = bodyLines(file).join("\n");
    expect(lines).toContain(`Name: ${none}`);
    expect(lines).toContain(`Mooring: ${none}`);
    const r = await saved(file, [
      written("Name", '""', '"Ines Moura"'),
      written("Mooring", '""', '"East quay"'),
      written("Club", '"Avon SC"', '""'),
      written("Boat", '""', '"   "'),
    ]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    const again = (await reopenedLines(file)).join("\n");
    expect(again).toContain('Name: ⟦field FORMTEXT: "Ines Moura"⟧');
    expect(again).toContain('Mooring: ⟦field FORMTEXT: "East quay"⟧');
    expect(again).toContain(`Club: ${none}`);
    expect(again).toContain(`Boat: ${none}`);
    expect(mainXml(file).split(EMPTY)).toHaveLength(3);
  });

  it("for text is held to its length, its date to its format, and one Word works out is left", async () => {
    const file = wordFile(
      "Berth.docx",
      para(run("Code: "), olderText('<w:textInput><w:maxLength w:val="4"/></w:textInput>', "AB1")) +
        para(run("Day: "), olderText('<w:textInput><w:type w:val="date"/><w:format w:val="dd/MM/yyyy"/></w:textInput>', "01/02/2027")) +
        para(run("Total: "), olderText('<w:textInput><w:type w:val="calculated"/><w:default w:val="=2+2"/></w:textInput>', "4")),
    );
    const r = await saved(file, [
      written("Code", "AB1", "AB123"),
      written("Day", "01/02/2027", "3 May 2027"),
      written("Total", '"4"', '"5"'),
    ]);
    expect(r.exit).toBe(1);
    const said = r.text.split(/^- body\.md line \d+: /mu);
    expect(said.find((s) => s.includes("AB123"))).toMatch(/4 characters/u);
    expect(said.find((s) => s.includes("3 May 2027"))).toContain('"03/05/2027"');
    expect(said.at(-1)).toMatch(/works? (it )?out/u);
    expect(mainXml(file)).not.toContain("<w:ins ");
    const again = await saved(file, [written("Day", "01/02/2027", "03/05/2027")], ["--fresh"]);
    expect(again.exit).toBe(0);
  });

  it("with a list shows the entry chosen, takes another of its entries and refuses any other word", async () => {
    const file = wordFile(
      "Berth.docx",
      para(run("Shore: "), olderList('<w:result w:val="1"/>')) + para(run("Second: "), olderList()),
    );
    await runAo(["open", file], {});
    const lines = bodyLines(file).join("\n");
    expect(lines).toContain('Shore: ⟦field FORMDROPDOWN: "South shore"⟧');
    expect(lines).toContain('Second: ⟦field FORMDROPDOWN: "North shore"⟧');
    const bad = await saved(file, [written("Shore", "South shore", "West shore")]);
    expect(bad.exit).toBe(1);
    expect(bad.text).toContain('"North shore", "South shore", "Island"');
    const r = await saved(file, [
      written("Shore", "West shore", "Island"),
      written("Second", "North shore", "South shore"),
    ]);
    expect(r.text).not.toMatch(/Not written|Not saved/u);
    expect(mainXml(file).match(/<w:ddList><w:result w:val="\d"\/>/gu)).toEqual([
      '<w:ddList><w:result w:val="2"/>',
      '<w:ddList><w:result w:val="1"/>',
    ]);
  });
});
