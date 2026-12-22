// A new line with no words but a look an empty paragraph shows, as [6 pt after], [Arial 4 pt] or [bottom rule], is
// written as that paragraph, and an empty paragraph moved goes with its line, where the save refused both as an empty
// line. One that asks for a new page above a line of words is refused with that line written to start it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { decided } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const cell = (t: string): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(r(t))}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell("Rope")}${cell("Pulley")}</w:tr></w:tbl>`;
const NEW_TABLE = ["| Sieve | Hopper |", "| 4 | 2 |"];

/** The mill's rules, with an empty paragraph after the first and a table before the last. */
async function mill(): Promise<string> {
  const file = wordFile(
    "Mill.docx",
    p(r("Oil the hinge.")) + "<w:p/>" + p(r("Sweep the floor.")) + TABLE + p(r("Closed on Monday.")),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

/** Each body paragraph and table of `xml`, in order: a paragraph's words, "" for none, or "table". */
const shape = (xml: string): string[] =>
  [...xml.replaceAll(/<w:tbl>.*?<\/w:tbl>/gsu, "<w:p><w:t>table</w:t></w:p>").matchAll(/<w:p(?: [^>]*)?(?:\/>|>(.*?)<\/w:p>)/gsu)].map(
    (m) => [...(m[1] ?? "").matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""),
  );
const WAS = ["Oil the hinge.", "", "Sweep the floor.", "table", "Closed on Monday."];

describe.each([[[]], [["--track"]]])("saved with %j", (flags) => {
  const save = (file: string) => runAo(["save", file, ...flags], {});
  /** The file as its changes leave it, once Reject All is seen to give back the paragraphs it had. */
  const now = (file: string): string => {
    if (flags.length > 0) expect(shape(decided(file, "reject"))).toEqual(WAS);
    return decided(file, "accept");
  };

  it.each([
    ["[6 pt after]", '<w:spacing w:after="120"/>'],
    ["[Arial 4 pt]", '<w:sz w:val="8"/>'],
    ["[bottom rule in 1F3864]", "<w:pBdr><w:bottom "],
    ["[shaded D9D9D9]", 'w:fill="D9D9D9"'],
  ])("%s with no words is an empty paragraph with that look, wherever it stands", async (look, xml) => {
    for (const [after, ...is] of [
      ["Sweep", "Oil the hinge.", "", "Sweep the floor.", "", "table", "Closed on Monday."],
      ["Rope", "Oil the hinge.", "", "Sweep the floor.", "table", "", "Closed on Monday."],
      ["Closed", ...WAS, ""],
    ] as const) {
      const file = await mill();
      editBody(file, inserted(after, look));
      const s = await save(file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).toContain("new empty line (");
      expect(s.text).not.toContain('""');
      const x = now(file);
      expect(shape(x)).toEqual(is);
      expect(x).toContain(xml);
    }
  });

  it.each(["[6 pt after]", "[page break before]"])(
    "%s between two tables is the paragraph that parts them",
    async (look) => {
      const file = await mill();
      editBody(file, inserted("Rope", look, ...NEW_TABLE));
      const s = await save(file);
      expect(s.exit, s.text).toBe(0);
      expect(s.text).not.toContain("the save wrote an empty paragraph");
      const x = now(file);
      expect(shape(x)).toEqual([...WAS.slice(0, 4), "", "table", "Closed on Monday."]);
      expect(x).toContain(look === "[6 pt after]" ? '<w:spacing w:after="120"/>' : "<w:pageBreakBefore/>");
    },
  );

  it("[page break before] starts the page of the table under it", async () => {
    const file = await mill();
    editBody(file, inserted("Sweep", "[page break before]"));
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    const x = now(file);
    expect(shape(x)).toEqual([...WAS.slice(0, 3), "", ...WAS.slice(3)]);
    expect(x).toContain("<w:pageBreakBefore/>");
  });

  it.each([1, 2])("an empty paragraph moved, %j line(s) of it, goes there", async (count) => {
    const file = await mill();
    editBody(file, (ls) => {
      const cut = ls.splice(2 - count, count);
      const at = ls.findIndex((l) => l.includes("Closed"));
      return [...ls.slice(0, at), ...cut, ...ls.slice(at)];
    });
    const s = await save(file);
    expect(s.exit, s.text).toBe(0);
    expect(s.text).toContain("moved an empty line here from line 2");
    // It did not go, so no note says that the space went.
    expect(s.text).not.toContain("that spaced the text went");
    const kept = WAS.toSpliced(2 - count, count);
    expect(shape(now(file))).toEqual([...kept.slice(0, -1), ...WAS.slice(2 - count, 2), "Closed on Monday."]);
  });
});

it("[page break before] with no words above a line of words is refused with that line starting the page", async () => {
  const file = await mill();
  editBody(file, inserted("Rope", "[page break before]"));
  const was = mainXml(file);
  const s = await runAo(["save", file], {});
  expect(s.exit).not.toBe(0);
  expect(s.text).toMatch(/write body\.md line \d+ so: \{[0-9a-z]{6}\} \[page break before\] Closed on Monday\./u);
  expect(mainXml(file)).toBe(was);
});

it("an empty line with no look, or with one that shows only beside words, is still no paragraph", async () => {
  const file = await mill();
  editBody(file, inserted("Oil", "[keep with next]"));
  const s = await runAo(["save", file], {});
  expect(s.exit).not.toBe(0);
  expect(s.text).toContain("An empty line spaces nothing in the document");
  editBody(file, (ls) => ls.flatMap((l) => (l === "[keep with next]" ? ["", ""] : [l])));
  const again = await runAo(["save", file], {});
  expect(shape(mainXml(file)), again.text).toEqual(WAS);
  expect(bodyLines(file).filter((l) => l.includes("⟦table"))).toHaveLength(1);
});
