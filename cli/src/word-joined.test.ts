// ao new whole.docx --from a.docx b.docx: Word files joined into one, each as it looked in its own file.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { compoundFile } from "../../engine/service/src/core/opc/packages.fixture.ts";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies, written } from "./testing/files.ts";
import { item, otherTool, para } from "./testing/lists.ts";
import { editStyles, mainXml, withComments, withStyles, wordFile, wordFileWithNotes, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const ENV = { PATH: "" };
/** The files joined into whole.docx beside the first; what ao said. */
const joined = (...from: readonly string[]): Promise<{ readonly file: string; readonly text: string }> => joinedLike(null, ...from);
/** The same, in the look of `like`. */
async function joinedLike(like: string | null, ...from: readonly string[]): Promise<{ readonly file: string; readonly text: string }> {
  const file = join(dirname(from[0] ?? ""), "whole.docx");
  const out = await runAo(["new", file, "--from", ...from, ...(like === null ? [] : ["--like", like])], ENV);
  expect(out.exit, out.text).toBe(0);
  return { file, text: out.text };
}
const folder = (file: string, name: string): string => readFileSync(join(`${file}.ao`, name), "utf8");
/** The body's lines with no anchors. */
const lines = (file: string): string[] =>
  bodyLines(file).flatMap((l) => (l.trim() === "" ? [] : [l.replace(/^\{\w+\} ?/u, "")]));
const holds = (file: string, part: string, what: RegExp): string[] => [...mainXml(file, part).matchAll(what)].map((m) => m[1] ?? "");

const styled = (id: string, words: string): string => para(words, `<w:pStyle w:val="${id}"/>`);
const section = (inner: string, page = 'w:w="11906" w:h="16838"', left = 1440): string =>
  `<w:sectPr>${inner}<w:pgSz ${page}/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="${left}" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;
const field = (code: string, shown: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${shown}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;

describe("Word files joined into one", () => {
  it("stand after each other, each in a section of its own on a new page, and the receipt says where", async () => {
    const wall = wordFile("wall.docx", para("The wall was walked at low tide.") + para("Three joints have opened."));
    const costs = wordFile("costs.docx", para("Two firms sent a price."));
    const dates = wordFile("dates.docx", para("Work can start in May."));
    const { file, text } = await joined(wall, costs, dates);
    expect(lines(file)).toEqual([
      "The wall was walked at low tide.",
      "Three joints have opened.",
      "[A4 portrait · margins 72 pt] ⟦section break · next page⟧",
      "Two firms sent a price.",
      "[A4 portrait · margins 72 pt · page numbers from 1] ⟦section break · next page⟧",
      "Work can start in May.",
      "[A4 portrait · margins 72 pt · page numbers from 1] ⟦end of the document⟧",
    ]);
    expect(text).toContain("- wall.docx: from body.md line 1\n- costs.docx: from body.md line 4\n- dates.docx: from body.md line 6\n");
  });

  it("are left as they were", async () => {
    const files = [wordFile("wall.docx", para("Three joints have opened.")), wordFile("costs.docx", para("Two firms sent a price."))];
    const before = files.map((f) => readFileSync(f));
    await joined(...files);
    expect(files.map((f) => readFileSync(f))).toEqual(before);
    expect(files.map((f) => existsSync(`${f}.ao`))).toEqual([false, false]);
  });

  it("keep each its own look where a style of one name looks otherwise, and share one that looks the same", async () => {
    const [wall, costs] = ["wall.docx", "costs.docx"].map((n) => wordFile(n, styled("Heading1", "What was seen") + styled("Note", "Read at low tide.")));
    const note = (color: string): string =>
      `<w:style w:type="paragraph" w:customStyle="1" w:styleId="Note"><w:name w:val="Note"/><w:basedOn w:val="Normal"/><w:rPr><w:color w:val="${color}"/></w:rPr></w:style>`;
    withStyles(wall ?? "", note("112233"));
    withStyles(costs ?? "", note("AA0000"));
    const { file } = await joined(wall ?? "", costs ?? "");
    expect(lines(file).filter((l) => !l.includes("⟦"))).toEqual([
      "# What was seen",
      "[Note] Read at low tide.",
      "# What was seen",
      "[Note (costs)] Read at low tide.",
    ]);
    const styles = mainXml(file, "/word/styles.xml");
    expect(styles.match(/<w:style [^>]*w:styleId="Heading1/gu)).toHaveLength(1);
    expect(/<w:name w:val="Note \(costs\)"\/>.*?<w:color w:val="(\w+)"/u.exec(styles)?.[1]).toBe("AA0000");
  });

  it("keep the font a paragraph had where only the document's own font differs", async () => {
    const wall = wordFile("wall.docx", para("Three joints have opened."));
    const costs = wordFile("costs.docx", para("Two firms sent a price."));
    editStyles(costs, (xml) => xml.replace(/<w:docDefaults>.*?<\/w:docDefaults>/u, '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="26"/></w:rPr></w:rPrDefault></w:docDefaults>').replace(/<w:style [^>]*w:styleId="Normal".*?<\/w:style>/u, '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'));
    const { file } = await joined(wall, costs);
    expect(lines(file).find((l) => l.includes("Two firms"))).toBe("[Normal (costs)] Two firms sent a price.");
    expect(mainXml(file, "/word/styles.xml")).toMatch(/<w:name w:val="Defaults \(costs\)"\/>.*?w:ascii="Georgia" w:hAnsi="Georgia"\/><w:sz w:val="26"\/>/u);
  });

  it("have lists that count each their own", async () => {
    const list = '<w:abstractNum w:abstractNumId="7"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>';
    const [a, b] = ["wall.docx", "costs.docx"].map((n) => otherTool(n, item("Joint 4", 7) + item("Joint 9", 7), list, '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>'));
    const { file } = await joined(a ?? "", b ?? "");
    expect(lines(file).flatMap((l) => /⟨(.*?)⟩/u.exec(l)?.[1] ?? [])).toEqual(["1.", "2.", "1.", "2."]);
  });

  it("have notes and comments numbered through, each still at its words", async () => {
    const noted = (name: string, words: string, note: string): string => {
      const f = wordFileWithNotes(name, `<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>${words}</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`, [note]);
      withComments(f, `<w:comment w:id="0" w:author="Reader" w:date="2026-05-04T08:00:00Z"><w:p><w:r><w:t>Is this so? ${note}</w:t></w:r></w:p></w:comment>`);
      return f;
    };
    const { file } = await joined(noted("wall.docx", "Three joints have opened.", "Seen in May."), noted("costs.docx", "Two firms sent a price.", "By post."));
    expect(lines(file)).toEqual(expect.arrayContaining(["Three joints have opened.[^1]", "Two firms sent a price.[^2]"]));
    expect(folder(file, "notes.md")).toMatch(/\[\^1\][^\n]*Seen in May\.\n[^[]*\[\^2\][^\n]*By post\./u);
    const ids = holds(file, "/word/comments.xml", /<w:comment [^>]*w:id="(\d+)"/gu);
    expect(new Set(ids).size).toBe(2);
    expect(holds(file, "/word/document.xml", /<w:commentReference w:id="(\d+)"/gu)).toEqual(ids);
    expect(holds(file, "/word/comments.xml", /Is this so\? ([^<]*)</gu)).toEqual(["Seen in May.", "By post."]);
  });

  it("have links that go to their own file's bookmark, where both name one alike", async () => {
    const linked = (name: string, words: string): string =>
      wordFile(name, `<w:p><w:bookmarkStart w:id="3" w:name="joints"/><w:r><w:t>${words}</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p><w:p>${field("REF joints \\h", words)}</w:p>`);
    const { file } = await joined(linked("wall.docx", "Joint 4"), linked("costs.docx", "Resin"));
    const names = holds(file, "/word/document.xml", /<w:bookmarkStart [^>]*w:name="([^"]*)"/gu);
    expect(new Set(names).size).toBe(2);
    expect(holds(file, "/word/document.xml", /REF (\w+) /gu)).toEqual(names);
    expect(new Set(holds(file, "/word/document.xml", /<w:bookmarkStart [^>]*w:id="(\d+)"/gu)).size).toBe(2);
  });

  it("have tracked changes still pending, each under its author", async () => {
    const changed = (name: string, author: string): string =>
      wordFile(name, `<w:p><w:r><w:t xml:space="preserve">The wall is </w:t></w:r><w:ins w:id="5" w:author="${author}" w:date="2026-05-04T08:00:00Z"><w:r><w:t>sound</w:t></w:r></w:ins></w:p>`);
    const { file } = await joined(changed("wall.docx", "Surveyor"), changed("costs.docx", "Clerk"));
    expect(holds(file, "/word/document.xml", /<w:ins [^>]*w:author="([^"]*)"/gu)).toEqual(["Surveyor", "Clerk"]);
    expect(new Set(holds(file, "/word/document.xml", /<w:ins [^>]*w:id="([^"]*)"/gu)).size).toBe(2);
  });
});

describe("the pages of joined Word files", () => {
  const reference = (which: "header" | "footer"): string => `<w:${which}Reference w:type="default" r:id="rId${which}"/>`;
  const wall = (): string =>
    wordFileWithParts("wall.docx", para("Three joints have opened.") + section(reference("header") + reference("footer")), [
      { id: "rIdheader", file: "header1.xml", kind: "header", blocks: para("Garden wall") },
      { id: "rIdfooter", file: "footer1.xml", kind: "footer", blocks: `<w:p>${field("PAGE", "1")}<w:r><w:t xml:space="preserve"> of </w:t></w:r>${field("NUMPAGES", "1")}</w:p>` },
    ]);
  const costs = (): string =>
    wordFileWithParts("costs.docx", para("Two firms sent a price.") + section(reference("header"), 'w:w="16838" w:h="11906" w:orient="landscape"', 1134), [
      { id: "rIdheader", file: "header1.xml", kind: "header", blocks: para("Costs") },
    ]);

  it("are as they were: paper, margins, header, footer, numbers", async () => {
    const plain = wordFile("dates.docx", para("Work can start in May."));
    const { file } = await joined(wall(), costs(), plain);
    expect(lines(file).filter((l) => l.includes("⟦"))).toEqual([
      "[A4 portrait · margins 72 pt] ⟦section break · next page⟧",
      "[A4 landscape · margins 72 pt top, 72 pt right, 72 pt bottom, 56.7 pt left · page numbers from 1 · own header and footer] ⟦section break · next page⟧",
      "[A4 portrait · margins 72 pt · page numbers from 1 · own header and footer] ⟦end of the document⟧",
    ]);
    const shown = folder(file, "header-footer.md").split("\n").map((l) => l.replace(/^\{\w+\} /u, "").trim());
    expect(shown).toContain("[section 1 · header] Garden wall");
    expect(shown).toContain("[section 2 · header] Costs");
    // A file that shows none shows none here, where Word would go on with the one before.
    expect(shown).toContain("[section 3 · header · 0 pt after · line 1]");
    expect(shown).toContain("[section 2 · footer · 0 pt after · line 1]");
    expect(shown.find((l) => l.includes("section 1 · footer"))).toMatch(/PAGE: "1"⟧ of ⟦field SECTIONPAGES: "1"⟧$/u);
  });

  it("start on a new page where the file says its first section goes on", async () => {
    const goes = wordFileWithParts("goes.docx", para("Two firms sent a price.") + section('<w:type w:val="continuous"/>'), []);
    const { file } = await joined(wordFile("wall.docx", para("Three joints have opened.")), goes);
    expect(lines(file)[1]).toContain("⟦section break · next page⟧");
  });

  it("run together once the lines the receipt names are written as it says", async () => {
    const { file, text } = await joined(wall(), costs());
    expect(text).toContain('- no new page before a file: ⟦section break · continuous⟧ in body.md line 2\n');
    expect(text).toContain('- one page numbering: body.md line 4 without "page numbers from 1"; in header-footer.md ⟦field NUMPAGES⟧, all the pages, for ⟦field SECTIONPAGES⟧, a file\'s own\n');
    expect(text).toContain('- one header and footer: "header and footer as the section before" for "own header and footer" in body.md line 4\n');
    editBody(file, (ls) =>
      ls.map((l) =>
        l.replace("next page", "continuous").replace(" · page numbers from 1", "").replace("own header and footer", "header and footer as the section before"),
      ),
    );
    const at = join(`${file}.ao`, "header-footer.md");
    writeFileSync(at, readFileSync(at, "utf8").replace("SECTIONPAGES", "NUMPAGES"));
    const saved = await runAo(["save", file], ENV);
    expect(saved.exit, saved.text).toBe(0);
    expect(lines(file).filter((l) => l.includes("⟦"))).toEqual([
      "[A4 portrait · margins 72 pt] ⟦section break · continuous⟧",
      "[A4 landscape · margins 72 pt top, 72 pt right, 72 pt bottom, 56.7 pt left · header and footer as the section before] ⟦end of the document⟧",
    ]);
    expect(folder(file, "header-footer.md")).not.toContain("Costs");
    expect(folder(file, "header-footer.md")).toContain("NUMPAGES");
  });
});

describe("a join that cannot be", () => {
  it("names each file that stands in the way with what to give instead, and makes nothing", async () => {
    const wall = wordFile("wall.docx", para("Three joints have opened."));
    const locked = written("prices.docx", compoundFile(["EncryptionInfo", "EncryptedPackage"]));
    const plan = written("plan.pdf", new TextEncoder().encode("%PDF-1.7"));
    const old = written("terms.doc", new Uint8Array([0xd0, 0xcf]));
    const broken = written("broken.docx", new TextEncoder().encode("no zip"));
    const file = join(dirname(wall), "whole.docx");
    const out = await runAo(["new", file, "--from", wall, locked, plan, old, broken, "gone.docx"], ENV);
    expect(out.exit).toBe(2);
    expect(out.text).toMatch(/^ao: nothing was made:\n/u);
    expect(out.text).toContain("- prices.docx opens with a password, which ao does not take off: give a copy of it saved without one\n");
    expect(out.text).toContain(`plan.pdf is a PDF: make a Word file of it first, ao new "${join(dirname(plan), "plan.docx")}" --from "${plan}", and join that`);
    expect(out.text).toContain("terms.doc is a Word 97 to 2003 file: make a Word file of it first");
    expect(out.text).toContain("broken.docx cannot be read as a Word file");
    expect(out.text).toContain("no file gone.docx");
    expect(existsSync(file)).toBe(false);
  });

  it("of one file alone says what makes a copy's look and what joins", async () => {
    const wall = wordFile("wall.docx", para("Three joints have opened."));
    const file = join(dirname(wall), "whole.docx");
    const out = await runAo(["new", file, "--from", wall], ENV);
    expect(out).toEqual({
      exit: 2,
      text: `ao: --from joins two Word files or more, ao new "${file}" --from "${wall}" "<next>.docx"; a new one in the look of ${wall} is ao new "${file}" --like "${wall}"`,
    });
  });
});

describe("a joined file whose first page has a header or footer of its own", () => {
  it("shows none there where it had none, not the one of the file before", async () => {
    const part = (id: string, file: string, kind: "header" | "footer", words: string) => ({ id, file, kind, blocks: para(words) });
    const wall = wordFileWithParts("wall.docx", para("Three joints have opened.") + section('<w:footerReference w:type="default" r:id="rId71"/>'), [part("rId71", "footer1.xml", "footer", "Wall survey")]);
    const terms = wordFileWithParts(
      "terms.docx",
      para("We inspect what the form names.") + section('<w:footerReference w:type="default" r:id="rId71"/>').replace("</w:sectPr>", "<w:titlePg/></w:sectPr>"),
      [part("rId71", "footer1.xml", "footer", "Terms of engagement")],
    );
    const { file } = await joined(wall, terms);
    const last = mainXml(file).split("<w:sectPr").at(-1) ?? "";
    const first = /<w:footerReference w:type="first" r:id="(\w+)"\/>/u.exec(last)?.[1] ?? "none";
    const target = new RegExp(`Id="${first}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${first}"`, "u").exec(mainXml(file, "/word/_rels/document.xml.rels"));
    expect(mainXml(file, `/word/${target?.[1] ?? target?.[2] ?? "none"}`)).not.toContain("<w:t");
  });
});

describe("Word files joined in the look of another", () => {
  const face = (font: string, half: number): string => `<w:rFonts w:ascii="${font}" w:hAnsi="${font}"/><w:sz w:val="${half}"/>`;
  const custom = (name: string, look: string): string =>
    `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${name}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:rPr>${look}</w:rPr></w:style>`;
  /** A file whose text is in one face, with styles of its own. */
  const inFace = (name: string, body: string, font: string, half: number, ...styles: readonly string[]): string => {
    const file = wordFile(name, body);
    withStyles(file, styles.join(""));
    editStyles(file, (xml) => xml.replace(/<w:docDefaults>.*?<\/w:docDefaults>/u, `<w:docDefaults><w:rPrDefault><w:rPr>${face(font, half)}</w:rPr></w:rPrDefault></w:docDefaults>`));
    return file;
  };

  it("have its styles by their names, and the receipt names those it lacks, which keep their look", async () => {
    const house = inFace("house.docx", para("Our letters open with a greeting."), "Georgia", 24, custom("Note", face("Georgia", 20)));
    const wall = inFace("wall.docx", para("Three joints have opened.") + styled("Note", "Read at low tide."), "Verdana", 18, custom("Note", face("Verdana", 30)));
    const costs = inFace("costs.docx", para("Two firms sent a price.") + styled("Price", "£4,100"), "Arial", 22, custom("Price", face("Courier New", 26)));
    const { file, text } = await joinedLike(house, wall, costs);
    expect(lines(file).filter((l) => !l.includes("⟦"))).toEqual(["Three joints have opened.", "[Note] Read at low tide.", "Two firms sent a price.", "[Price] £4,100"]);
    const styles = mainXml(file, "/word/styles.xml");
    expect(styles).not.toMatch(/Verdana|w:val="(?:Normal|Note|Defaults) \(/u);
    expect(styles).toMatch(/<w:docDefaults>.*Georgia.*<\/w:docDefaults>/su);
    expect(/<w:name w:val="Price"\/>.*?w:ascii="([^"]+)"/u.exec(styles)?.[1]).toBe("Courier New");
    expect(text).toContain("in the look of house.docx");
    expect(text).toContain('- a style house.docx has none of, as in its own file: "Price"');
  });

  it("hold none of its words, headers or footers, and each keep their own pages", async () => {
    const head = (words: string) => [{ id: "rId71", file: "header1.xml", kind: "header" as const, blocks: para(words) }];
    const ref = '<w:headerReference w:type="default" r:id="rId71"/>';
    const house = wordFileWithParts("house.docx", para("Our letters open with a greeting.") + section(ref), head("House of Brackenlow"));
    const wall = wordFileWithParts("wall.docx", para("Three joints have opened.") + section(ref, 'w:w="16838" w:h="11906" w:orient="landscape"'), head("The wall"));
    const costs = wordFile("costs.docx", para("Two firms sent a price."));
    const { file } = await joinedLike(house, wall, costs);
    expect(lines(file).join("\n")).toContain("A4 landscape");
    expect(folder(file, "header-footer.md")).toContain("The wall");
    expect(`${folder(file, "body.md")}${folder(file, "header-footer.md")}`).not.toMatch(/House of Brackenlow|greeting/u);
  });

  it("take no protection from it, which was of its own words", async () => {
    const house = wordFile("house.docx", para("Name of the boat"));
    await runAo(["open", house], ENV);
    const last = join(`${house}.ao`, "styles.md");
    writeFileSync(last, readFileSync(last, "utf8").replace(/(File properties: .*)/u, '$1 · restrict editing "read only"'));
    expect((await runAo(["save", house], ENV)).text).toContain("now protected in Word");
    const { file } = await joinedLike(house, wordFile("wall.docx", para("Three joints have opened.")), wordFile("costs.docx", para("Two firms sent a price.")));
    expect(mainXml(file, "/word/settings.xml")).not.toContain("documentProtection");
  });

  it("are not made where that one cannot be read, and the refusal names every file in the way", async () => {
    const wall = wordFile("wall.docx", para("Three joints have opened."));
    const costs = wordFile("costs.docx", para("Two firms sent a price."));
    const whole = join(dirname(wall), "whole.docx");
    const out = await runAo(["new", whole, "--from", wall, costs, "--like", join(dirname(wall), "house.docx")], ENV);
    expect(out.exit).toBe(2);
    expect(out.text).toContain("no file");
    expect(existsSync(whole)).toBe(false);
  });
});
