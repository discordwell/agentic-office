// Tab stop and indent words a save does not read, such as "tabs N pt lined", are refused with the forms it reads,
// never dropped unsaid, and an unread word leaves the line's own tab stops on; "tabs N pt underline" is a stop with a
// line to write on up to it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { mainXml, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const STYLE =
  '<w:style w:type="paragraph" w:customStyle="1" w:styleId="FieldLine"><w:name w:val="Field Line"/><w:basedOn w:val="Normal"/></w:style>';
/** A line with one own tab stop at 7200 twips, 360 pt, a blank after its label. */
const field = (pStyle: string): string =>
  `<w:p><w:pPr>${pStyle}<w:tabs><w:tab w:val="left" w:pos="7200"/></w:tabs></w:pPr><w:r><w:t>Applicant:</w:t></w:r><w:r><w:tab/></w:r></w:p>`;
const FIELD = field('<w:pStyle w:val="FieldLine"/>');
const para = (t: string): string => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>${field("")}</w:tc></w:tr></w:tbl>`;

const lineWith = (file: string, words: string): string =>
  bodyLines(file).find((l) => l.includes(words)) ?? "";
/** Each tab stop the file sets, as its position in twips and its leader. */
const stopsOf = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:tab (w:[^>]*)\/>/gu)].map((m) => {
    const attrs = m[1] ?? "";
    const pos = / w:pos="(\d+)"/u.exec(` ${attrs}`)?.[1] ?? "";
    return `${pos} ${/ w:leader="(\w+)"/u.exec(` ${attrs}`)?.[1] ?? "none"}`;
  });
const LEADERS = ["dotted", "dashed", "underlined", "heavy", "middle dots"];

describe("tab stop and indent words a save does not read", () => {
  it("on a styled line: the line is held with the forms, its stops stay, and a leader written so saves", async () => {
    const file = wordFile("Form.docx", `${FIELD}${para("Sign below.")}${para("Date.")}`);
    withStyles(file, STYLE);
    await runAo(["open", file], {});
    expect(lineWith(file, "Applicant")).toContain("[Field Line · tabs 360 pt]");
    editBody(file, (ls) => ls.map((l) => l.replace("tabs 360 pt]", "tabs 360 pt lined]")));
    const held = await runAo(["save", file], {});
    expect(held.exit).toBe(1);
    const said = held.text.split("\n").find((l) => l.includes("[tabs 360 pt lined]")) ?? "";
    expect(said).toContain("is not written");
    for (const w of LEADERS) expect(said).toContain(w);
    expect(stopsOf(file)).toEqual(["7200 none"]);
    editBody(file, (ls) => ls.map((l) => l.replace("360 pt lined]", "360 pt underline]")));
    const saved = await runAo(["save", file], {});
    expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
    expect(stopsOf(file)).toEqual(["7200 underscore"]);
  });

  it("on a new line, an indent word: the line is held, not written", async () => {
    const file = wordFile("Form.docx", `${FIELD}${para("Sign below.")}${para("Date.")}`);
    withStyles(file, STYLE);
    await runAo(["open", file], {});
    editBody(file, inserted("Sign below", "[Field Line · indent 1 thumb] Witness:"));
    const held = await runAo(["save", file], {});
    expect(held.exit).toBe(1);
    expect(held.text).toContain("[indent 1 thumb] is not written");
    expect(mainXml(file)).not.toContain("Witness");
  });

  it("in a cell paragraph's [ ]: the row is held, and no [ ] goes into the cell as words", async () => {
    const file = wordFile("Form.docx", `${para("Details.")}${TABLE}${para("End.")}`);
    await runAo(["open", file], {});
    expect(lineWith(file, "Applicant")).toContain("[tabs 360 pt]");
    editBody(file, (ls) => ls.map((l) => l.replace("[tabs 360 pt]", "[tabs 360 pt lined]")));
    const held = await runAo(["save", file], {});
    expect(held.exit).toBe(1);
    expect(held.text).toContain("[tabs 360 pt lined] is not written");
    expect(mainXml(file)).not.toContain("tabs 360");
    expect(stopsOf(file)).toEqual(["7200 none"]);
  });
});
