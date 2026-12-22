// A tracked format change has a ↳ line as an insertion has: under the paragraph, the table, its row, the section break
// or the body's end it changes, with its author and what it changes. Turned to accept, the look stays as it is and the
// record goes; turned to reject, the recorded properties come back whole (ECMA-376 Part 1 17.13.5.29 to .38). The
// guide's count is the receipt's, and one line decides every change of a person who made many.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { heldCount } from "./testing/held-count.ts";
import { boxRun, twoFormBoxRun } from "./testing/text-boxes.ts";
import { mainXml, wordFile, wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const WRENNA = 'w:author="Wrenna Orde" w:date="2041-02-03T08:00:00Z"';
const TANSY = 'w:author="Tansy" w:date="2041-02-05T08:00:00Z"';
const BY = "by Wrenna Orde, 2041-02-03";
let ids = 40;
const id = (): string => `w:id="${String(++ids)}"`;

const run = (text: string, look = ""): string =>
  `<w:r>${look === "" ? "" : `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (pPr: string, ...runs: readonly string[]): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}${runs.join("")}</w:p>`;
/** Properties `now` that a tracked change records as `was` before it. */
const changed = (kind: "pPr" | "rPr" | "tblPr" | "trPr" | "tcPr" | "sectPr", now: string, was: string, who = WRENNA): string =>
  `${now}<w:${kind}Change ${id()} ${who}><w:${kind}>${was}</w:${kind}></w:${kind}Change>`;

const OPENS = para("", run("The slipway opens in April."));
const ENDS = para("", run("Boats are kept ashore in winter."));
const BOLD = "<w:b/>";
const PAGE = (w: number, h: number, margin: number): string =>
  `<w:pgSz w:w="${w}" w:h="${h}"${w > h ? ' w:orient="landscape"' : ""}/><w:pgMar w:top="${margin}" w:right="${margin}" w:bottom="${margin}" w:left="${margin}" w:header="720" w:footer="720" w:gutter="0"/>`;
const UPRIGHT = PAGE(11906, 16838, 1440);
const WIDE = PAGE(16838, 11906, 1440);
const cell = (tcPr: string, text: string): string => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${para("", run(text))}</w:tc>`;
const table = (tblPr: string, grid: string, ...rows: readonly string[]): string =>
  `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>${grid}</w:tblGrid>${rows.join("")}</w:tbl>`;
const GRID = '<w:gridCol w:w="3000"/><w:gridCol w:w="3000"/>';
const CELL = '<w:tcW w:w="3000" w:type="dxa"/>';
const PLAIN_TABLE = '<w:tblStyle w:val="TableGrid"/><w:tblW w:w="6000" w:type="dxa"/>';
const YELLOW = '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>';

/** One change: the file's markup with it, its ↳ line, and the markup once accepted and once rejected. */
interface Case {
  readonly marked: string;
  readonly line: string;
  readonly accepted: string;
  readonly rejected: string;
}
const CASES: Readonly<Record<string, () => Case>> = {
  "a paragraph's alignment": () => ({
    marked: para(changed("pPr", '<w:jc w:val="center"/>', ""), run("Members paint them.")),
    line: `pending paragraph format change ${BY}: left → centered`,
    accepted: para('<w:jc w:val="center"/>', run("Members paint them.")),
    rejected: para("", run("Members paint them.")),
  }),
  "a paragraph's indent and space": () => ({
    marked: para(
      changed("pPr", '<w:spacing w:before="240"/><w:ind w:left="720"/>', '<w:spacing w:before="120"/>'),
      run("Members paint them."),
    ),
    line: `pending paragraph format change ${BY}: no indent → indent 36 pt · space before 6 pt → 12 pt`,
    accepted: para('<w:spacing w:before="240"/><w:ind w:left="720"/>', run("Members paint them.")),
    rejected: para('<w:spacing w:before="120"/>', run("Members paint them.")),
  }),
  "words' look, over two runs": () => ({
    marked: para(
      "",
      run("Keep the "),
      run("north ", changed("rPr", BOLD, "")),
      run("ladder", changed("rPr", `${BOLD}<w:color w:val="C00000"/>`, '<w:color w:val="C00000"/>')),
      run(" dry."),
    ),
    line: `pending format change ${BY}: "north ladder" · not bold → bold`,
    accepted: para("", run("Keep the "), run("north ", BOLD), run("ladder", `${BOLD}<w:color w:val="C00000"/>`), run(" dry.")),
    rejected: para("", run("Keep the "), run("north "), run("ladder", '<w:color w:val="C00000"/>'), run(" dry.")),
  }),
  "a section's page": () => ({
    marked: para(`<w:sectPr>${changed("sectPr", WIDE, UPRIGHT)}</w:sectPr>`),
    line: `pending section layout change ${BY}: A4 portrait → A4 landscape`,
    accepted: para(`<w:sectPr>${WIDE}</w:sectPr>`),
    rejected: para(`<w:sectPr>${UPRIGHT}</w:sectPr>`),
  }),
  "a table's, with its rows', cells' and columns'": () => {
    const [half, full] = ['<w:tcW w:w="1500" w:type="dxa"/>', CELL];
    const rows = (props: (now: string, was: string, kind: "trPr" | "tcPr") => string): string =>
      `<w:tr><w:trPr>${props("<w:tblHeader/>", "", "trPr")}</w:trPr>${cell(props(full, half, "tcPr"), "Slip")}${cell(props(full, half, "tcPr"), "Boat")}</w:tr>`;
    const narrow = GRID.replaceAll("3000", "1500");
    const was = PLAIN_TABLE.replace("6000", "3000");
    const now = `${PLAIN_TABLE}<w:jc w:val="center"/>`;
    return {
      marked: table(
        changed("tblPr", now, was),
        `${GRID}<w:tblGridChange ${id()}><w:tblGrid>${narrow}</w:tblGrid></w:tblGridChange>`,
        rows((a, b, kind) => changed(kind, a, b)),
      ),
      line: `pending table format change ${BY}: left → centered · changed: table width, column widths, header row, cell widths`,
      accepted: table(now, GRID, rows((a) => a)),
      rejected: table(was, narrow, rows((_, b) => b)).replace("<w:trPr></w:trPr>", ""),
    };
  },
  "a cell's fill": () => ({
    marked: table(PLAIN_TABLE, GRID, `<w:tr>${cell(CELL, "Slip")}${cell(changed("tcPr", `${CELL}${YELLOW}`, CELL), "Boat")}</w:tr>`),
    line: `pending cell format change ${BY}: "Boat" · shading none → FFFF00`,
    accepted: table(PLAIN_TABLE, GRID, `<w:tr>${cell(CELL, "Slip")}${cell(`${CELL}${YELLOW}`, "Boat")}</w:tr>`),
    rejected: table(PLAIN_TABLE, GRID, `<w:tr>${cell(CELL, "Slip")}${cell(CELL, "Boat")}</w:tr>`),
  }),
};

const shown = (file: string): string[] => bodyLines(file).filter((l) => l !== "");
/** The body's ↳ lines, less their marks. */
const under = (file: string): string[] =>
  bodyLines(file).flatMap((l) => (l.startsWith("  ↳ ") ? [l.slice(4)] : []));
async function opened(body: string): Promise<string> {
  const file = wordFile("Boat shed.docx", body);
  const said = await runAo(["open", file], {});
  expect(said.exit, said.text).toBe(0);
  return file;
}
const holds = (file: string): string =>
  /^Holds: .*$/mu.exec(readFileSync(join(`${file}.ao`, "README.md"), "utf8"))?.[0] ?? "";
const turned = (word: string) => (ls: readonly string[]): string[] =>
  ls.map((l) => l.replace("↳ pending ", `↳ ${word} `));

describe("a tracked format change", () => {
  it.each(Object.entries(CASES))("has its line, and one word accepts or rejects it: %s", async (_, of) => {
    const c = of();
    for (const [word, want] of [["accept", c.accepted], ["reject", c.rejected]] as const) {
      const file = await opened(`${OPENS}${c.marked}${ENDS}`);
      expect(under(file)).toEqual([c.line]);
      expect(holds(file)).toContain("1 pending change by Wrenna Orde");
      editBody(file, turned(word));
      const saved = await runAo(["save", file], {});
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).toContain(`${word}ed`);
      expect(saved.text).not.toContain("tracked change");
      expect(mainXml(file)).toContain(`${OPENS}${want}${ENDS}`);
    }
  });

  it("of the last section stands under the body's end", async () => {
    const section = `<w:sectPr>${changed("sectPr", `${UPRIGHT}<w:cols w:num="2"/>`, UPRIGHT)}</w:sectPr>`;
    const file = wordFileWithParts("Boat shed.docx", `${OPENS}${ENDS}${section}`, []);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(shown(file).slice(-2)).toEqual([
      "[A4 portrait · margins 72 pt · 2 columns] ⟦end of the document⟧",
      `  ↳ pending section layout change ${BY}: 1 column → 2 columns`,
    ]);
    editBody(file, turned("reject"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(mainXml(file)).toContain(`${ENDS}<w:sectPr>${UPRIGHT}</w:sectPr>`);
  });

  it("and an insertion in a text box stand under the box's line", async () => {
    const guests = `<w:ins ${id()} ${WRENNA}>${run("and guests ")}</w:ins>`;
    const file = await opened(
      `${OPENS}${para("", boxRun(para("", run("Members "), guests, run("only", changed("rPr", BOLD, "")))))}${ENDS}`,
    );
    expect(under(file)).toEqual([
      `pending insertion ${BY}: "and guests "`,
      `pending format change ${BY}: "only" · not bold → bold`,
    ]);
    editBody(file, turned("reject"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(mainXml(file)).toContain(para("", run("Members "), run("only")));
  });

  it.each([
    ["accept", "ids of their own", BOLD, "Bring gloves and hats"],
    ["reject", "ids of their own", "", "gloves"],
    ["reject", "the same ids", "", "gloves"],
  ])("in a text box the file holds in two forms is one, with its insertion: %s, %s", async (word, which, look, words) => {
    const form = (first: number): string =>
      para(
        "",
        `<w:ins w:id="${first}" ${WRENNA}>${run("Bring ")}</w:ins>`,
        run("gloves", changed("rPr", BOLD, "").replace(/w:id="\d+"/u, `w:id="${first + 1}"`)),
        `<w:ins w:id="${first + 2}" ${WRENNA}>${run(" and hats")}</w:ins>`,
      );
    const file = await opened(`${OPENS}${para("", twoFormBoxRun(form(201), form(which === "the same ids" ? 201 : 301)))}${ENDS}`);
    expect(under(file)).toEqual([
      `pending insertion ${BY}: "Bring "`,
      `pending format change ${BY}: "gloves" · not bold → bold`,
      `pending insertion ${BY}: " and hats"`,
    ]);
    expect(holds(file)).toContain("3 pending changes by Wrenna Orde");
    editBody(file, turned(word));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const xml = mainXml(file);
    expect(xml).not.toContain("Wrenna Orde");
    const boxes = [...xml.matchAll(/<w:txbxContent>(.*?)<\/w:txbxContent>/gu)].map((m) => m[1] ?? "");
    expect(boxes.map((b) => b.replace(/<[^>]*>/gu, ""))).toEqual([words, words]);
    expect(boxes.map((b) => b.includes(run("gloves", look)))).toEqual([true, true]);
  });

  it("that the save itself tracked is listed as the reader's own, and counted by guide and receipt alike", async () => {
    const file = await opened(`${OPENS}${ENDS}`);
    editBody(file, (ls) =>
      ls.map((l) => l.replace("slipway", "**slipway**").replace("Boats are", "[centered] Boats are")),
    );
    const saved = await runAo(["save", file, "--track"], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(heldCount(saved.text)).toBe("2 tracked changes (2 format changes)");
    expect(under(file).map((l) => l.replace(/\d{4}-\d\d-\d\d/u, "DAY"))).toEqual([
      'your pending format change, DAY: "slipway" · not bold → bold',
      "your pending paragraph format change, DAY: left → centered",
    ]);
    expect(holds(file)).toContain("2 pending changes of yours");
    editBody(file, (ls) => ls.map((l) => l.replace("↳ your pending ", "↳ your reject ")));
    const back = await runAo(["save", file], {});
    expect(back.exit, back.text).toBe(0);
    expect(mainXml(file)).not.toMatch(/PrChange|<w:b\/>|<w:jc/u);
  });

  it("beside a tracked section break counts with the break, whose line deleted again takes the break back out", async () => {
    const reference = '<w:headerReference w:type="default" r:id="rIdHead"/>';
    const head = { kind: "header", id: "rIdHead", file: "header7.xml", blocks: para("", run("Boat club")) } as const;
    const file = wordFileWithParts("Boat shed.docx", `${OPENS}${ENDS}<w:sectPr>${reference}${UPRIGHT}</w:sectPr>`, [head]);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) =>
      ls.flatMap((l) =>
        l.includes("Boats are kept")
          ? ["[A4 portrait · margins 72 pt] ⟦section break · next page⟧", l]
          : [l.replace("[A4 portrait", "[A4 landscape")],
      ),
    );
    const broken = await runAo(["save", file, "--track"], {});
    expect(broken.exit, broken.text).toBe(0);
    expect(heldCount(broken.text)).toBe("2 tracked changes (1 insertion, 1 format change)");
    expect(holds(file)).toContain("2 pending changes of yours");
    expect(under(file)).toHaveLength(2);
    editBody(file, (ls) => ls.filter((l) => !l.includes("⟦section break") && !l.includes("break insertion")));
    const back = await runAo(["save", file, "--track"], {});
    expect(back.exit, back.text).toBe(0);
    const xml = mainXml(file);
    expect(xml.match(/<w:sectPr>/gu)).toHaveLength(2);
    expect(xml).not.toContain("<w:ins ");
    expect(xml.slice(xml.lastIndexOf("</w:p>"))).toContain(`<w:sectPr>${reference}`);
  });

  it("cannot become a comment: the line is refused, naming accept and reject", async () => {
    const file = await opened(`${OPENS}${CASES["a paragraph's alignment"]?.().marked ?? ""}${ENDS}`);
    const before = mainXml(file);
    editBody(file, turned("comment"));
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("accept or reject it instead");
    expect(mainXml(file)).toBe(before);
  });
});

describe("one line for all of a person's changes", () => {
  const centred = (text: string, who = WRENNA): string => para(changed("pPr", '<w:jc w:val="center"/>', "", who), run(text));
  const MANY = ["Oars", "Ropes", "Pegs", "Sails"];
  const body = (): string =>
    [
      ...MANY.map((t) => centred(t)),
      para("", run("Bring "), `<w:ins ${id()} ${WRENNA}>${run("gloves")}</w:ins>`, run(".")),
      centred("Anchors", TANSY),
      ENDS,
    ].join("");
  const ALL = "  ↳ pending: all 5 changes by Wrenna Orde";

  it("stands last in the body where there are many, and not for a person of one", async () => {
    const file = await opened(body());
    expect(shown(file).at(-1)).toBe(ALL);
    expect(readFileSync(join(`${file}.ao`, "README.md"), "utf8")).toContain("the body's last line decides all of a person's at once");
    expect(bodyLines(file).join("\n")).not.toContain("changes by Tansy");
  });

  it("accepts them all, and leaves another person's", async () => {
    const file = await opened(body());
    editBody(file, (ls) => ls.map((l) => (l === ALL ? l.replace("pending", "accept") : l)));
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(saved.text).toContain("5 changes");
    const xml = mainXml(file);
    for (const t of MANY) expect(xml).toContain(para('<w:jc w:val="center"/>', run(t)));
    expect(xml.replaceAll('</w:t></w:r><w:r><w:t xml:space="preserve">', "")).toContain(para("", run("Bring gloves.")));
    expect(xml).not.toContain("Wrenna Orde");
    expect(xml).toContain("Tansy");
  });

  it("leaves a line of theirs turned the other way its own word", async () => {
    const file = await opened(body());
    editBody(file, (ls) =>
      ls.map((l) => (l === ALL ? l.replace("pending", "accept") : l.endsWith('"gloves"') ? l.replace("pending", "reject") : l)),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const xml = mainXml(file);
    expect(xml).toContain(para('<w:jc w:val="center"/>', run("Oars")));
    expect(xml).not.toContain("gloves");
    expect(xml).not.toContain("Wrenna Orde");
  });
});
