// Many programs write a style's typeface and size on every run, mark and list number as well. A new face typed on the
// style's line is then the one all of its words are drawn in: a copy of the old one goes along, in every script's slot,
// and words with a typeface of their own keep it and are named with their line.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { otherTool } from "./testing/lists.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const fonts = (latin: string, east: string): string =>
  `<w:rFonts w:ascii="${latin}" w:hAnsi="${latin}" w:eastAsia="${east}"/>`;
const OLD = fonts("Cambria", "SimSun");
const run = (text: string, props = ""): string =>
  `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const line = (runs: string, style = "", mark = ""): string => {
  const props = `${style === "" ? "" : `<w:pStyle w:val="${style}"/>`}${mark === "" ? "" : `<w:rPr>${mark}</w:rPr>`}`;
  return `<w:p>${props === "" ? "" : `<w:pPr>${props}</w:pPr>`}${runs}</w:p>`;
};

/** A Word file whose document defaults and Heading 1 name Cambria for Latin letters and SimSun for Chinese ones. */
function quay(blocks: string, file = wordFile("Quay.docx", blocks)): string {
  editStyles(file, (xml) =>
    xml
      .replace(/<w:rFonts [^>]*\/>/u, OLD)
      .replace(/(<w:style [^>]*w:styleId="Heading1".*?)(?:<w:rPr>.*?<\/w:rPr>)?<\/w:style>/su, `$1<w:rPr>${OLD}<w:sz w:val="32"/></w:rPr></w:style>`),
  );
  return file;
}

/** Two items of a numbered list, their words, their marks and with `face` their numbers with a typeface written on them. */
function numbered(face: string): string {
  const props = `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr><w:rPr>${OLD}</w:rPr>`;
  const items = ["早上检查", "晚上关门"].map((x) => `<w:p><w:pPr>${props}</w:pPr>${run(x, OLD)}</w:p>`).join("");
  const level = `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="（%1）"/><w:lvlJc w:val="left"/><w:rPr>${face}</w:rPr></w:lvl>`;
  const lists = `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="hybridMultilevel"/>${level}</w:abstractNum>`;
  const nums = '<w:num w:numId="5"><w:abstractNumId w:val="7"/></w:num>';
  return quay("", otherTool("Quay.docx", items, lists, nums));
}

/** The save of `file` with the typefaces of its line of styles.md that holds `style` made `face`. */
async function styled(file: string, style: string, face: string, ...flags: readonly string[]): Promise<string> {
  await runAo(["open", file, ...flags], {});
  const path = join(`${file}.ao`, "styles.md");
  const text = readFileSync(path, "utf8");
  const now = text.replace(new RegExp(`(${style} · )Latin font Cambria · East Asian font SimSun · `, "u"), `$1${face} · `);
  expect(now).not.toBe(text);
  writeFileSync(path, now);
  const r = await runAo(["save", file, ...flags], {});
  expect(r.exit, r.text).toBe(0);
  return r.text;
}

/** The slots the run with `words` states, by name. */
function slots(file: string, words: string): Record<string, string> {
  const own = mainXml(file).match(/<w:r>(?:(?!<w:r>).)*?<\/w:r>/gsu)?.find((r) => r.includes(`>${words}<`)) ?? "";
  const stated = /<w:rFonts([^>]*)\/>/u.exec(own.replace(/<w:rPrChange.*?<\/w:rPrChange>/su, ""))?.[1] ?? "";
  return Object.fromEntries([...stated.matchAll(/w:(\w+)="([^"]*)"/gu)].map((m) => [m[1] ?? "", m[2] ?? ""]));
}
const noteOf = (text: string): string => text.split("\n").find((l) => l.includes('note: style "Normal"')) ?? "";
const lineWith = (file: string, words: string): string => bodyLines(file).find((l) => l.includes(words)) ?? "";

const ALL = [
  line(run("码头报告", OLD), "Heading1"),
  line(run("这座码头有", OLD) + run("12", '<w:rFonts w:eastAsia="SimSun"/>') + run("条船。", OLD), "", OLD),
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${line(run("船名", OLD))}</w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${line(run("Heron", OLD))}</w:tc></w:tr></w:tbl>`,
  line(run("办公室六点关门。")),
].join("");

describe("a style's new typeface", () => {
  it("is taken by the words that only copied its old one, in the text and in cells, and one line says it", async () => {
    const file = quay(ALL);
    const text = await styled(file, "Normal", "SimHei");
    for (const words of ["这座码头有", "12", "条船。", "船名", "Heron"]) expect(slots(file, words), words).toEqual({});
    expect(mainXml(file).match(/SimSun/gu)).toHaveLength(1);
    expect(lineWith(file, "这座码头")).toMatch(/^\{\w+\} 这座码头有12条船。$/u);
    expect(text).toMatch(/^Saved Quay\.docx: 1 change, made directly\.\n- note: style "Normal": .*→ SimHei 11 pt; its \d+ paragraphs in the body follow\nProven/u);
  });

  it("goes slot by slot: a Latin one alone leaves the Chinese one, and a copy of it, as they were", async () => {
    const file = quay(ALL);
    await styled(file, "Normal", "Latin font Georgia · East Asian font SimSun");
    expect(slots(file, "这座码头有")).toEqual({ eastAsia: "SimSun" });
    expect(slots(file, "12")).toEqual({ eastAsia: "SimSun" });
    expect(lineWith(file, "这座码头")).toMatch(/^\{\w+\} 这座码头有12条船。$/u);
  });

  it("is taken by the reading over a word", async () => {
    const reading = `<w:r><w:rPr>${OLD}</w:rPr><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="18"/><w:hpsBaseText w:val="21"/><w:lid w:val="zh-CN"/></w:rubyPr><w:rt>${run("mǎtou", `${OLD}<w:sz w:val="10"/>`)}</w:rt><w:rubyBase>${run("码头", OLD)}</w:rubyBase></w:ruby></w:r>`;
    const file = quay(line(reading + run("冬天关闭。", OLD)));
    const text = await styled(file, "Normal", "SimHei");
    expect(mainXml(file)).not.toContain("SimSun");
    expect(mainXml(file)).toContain('<w:sz w:val="10"/>');
    expect(noteOf(text)).not.toContain("keep");
  });

  it("is taken by a size too, and by the paragraphs of a style based on it", async () => {
    const own = `${OLD}<w:sz w:val="22"/>`;
    const file = quay(line(run("这座码头有船。", own)) + line(run("船名表", own), "Caption"));
    editStyles(file, (xml) => xml.replace("</w:styles>", '<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/></w:style></w:styles>'));
    await runAo(["open", file], {});
    const path = join(`${file}.ao`, "styles.md");
    writeFileSync(path, readFileSync(path, "utf8").replace("Normal · Latin font Cambria · East Asian font SimSun · 11", "Normal · SimHei 12"));
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(mainXml(file)).not.toMatch(/SimSun|w:sz /u);
  });
});

describe("words with a typeface of their own", () => {
  const OWN = fonts("Consolas", "KaiTi");
  const KEPT = [
    line(run("码头报告", OWN), "Heading1"),
    line(run("这座码头有船。", OLD)),
    line(run("这一行用别的字体。", OWN)),
    line(run("船在九点", OLD) + run("离开", OWN) + run("。", OLD)),
  ].join("");

  it("keep it, and the save names their lines and how to make them follow", async () => {
    const file = quay(KEPT);
    const text = noteOf(await styled(file, "Normal", "SimHei"));
    expect(slots(file, "离开")).toMatchObject({ eastAsia: "KaiTi" });
    expect(slots(file, "这座码头有船。")).toEqual({});
    expect(text).toMatch(/but 2 lines keep KaiTi: \{\w+\} "这一行用别的字体。", \{\w+\} "船在九点离开。"\. To make one follow, take that out of the \[ \] or \{ \} on its line$/u);
    expect(text).not.toContain("doc.format");
    editBody(file, (lines) => lines.map((l) => l.replace(/\[[^\]]*\] 这一行/u, "这一行").replace(/\[离开\]\{[^}]*\}/u, "离开")));
    const again = await runAo(["save", file], {});
    expect(again.exit, again.text).toBe(0);
    expect(slots(file, "这一行用别的字体。")).toEqual({});
    expect(slots(file, "离开")).toEqual({});
  });

  it("are counted by their table where they stand in cells", async () => {
    const row = `<w:tr>${["长度", "价钱", "十二米", "三千", "备注"].map((x) => `<w:tc><w:tcPr><w:tcW w:w="1200" w:type="dxa"/></w:tcPr>${line(run(x, `${OLD}<w:sz w:val="18"/>`))}</w:tc>`).join("")}</w:tr>`;
    const file = quay(`<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1200"/>'.repeat(5)}</w:tblGrid>${row}</w:tbl>${line(run("这座码头有船。"))}`);
    await runAo(["open", file], {});
    const path = join(`${file}.ao`, "styles.md");
    writeFileSync(path, readFileSync(path, "utf8").replace("Normal · Latin font Cambria · East Asian font SimSun · 11", "Normal · SimHei 12"));
    const r = await runAo(["save", file], {});
    expect(r.exit, r.text).toBe(0);
    expect(slots(file, "长度")).toEqual({});
    expect(noteOf(r.text)).toMatch(/but 5 cells of table \{\w+\} keep 9 pt: "长度", "价钱", "十二米" and 2 more\./u);
  });

  it("are named as headings where the heading style's typeface is the one changed", async () => {
    const file = quay(KEPT);
    const text = await styled(file, "Heading 1", "SimHei");
    expect(text).toMatch(/1 heading keeps KaiTi: \{\w+\} "码头报告"/u);
    expect(text).not.toMatch(/keeps? KaiTi: \{\w+\} "这一行/u);
  });
});

describe("a list's numbers", () => {
  it("take the new typeface with the words they stand before", async () => {
    const file = numbered(OLD);
    await styled(file, "Normal · list ⟨（1）⟩", "SimHei");
    expect(mainXml(file, "/word/numbering.xml")).not.toContain("SimSun");
    expect(mainXml(file)).not.toContain("SimSun");
  });
});

describe("a list's numbers in a typeface of their own", () => {
  it("keep it, and the save says so", async () => {
    const file = numbered(fonts("Consolas", "KaiTi"));
    const text = await styled(file, "Normal · list ⟨（1）⟩", "SimHei");
    expect(mainXml(file, "/word/numbering.xml")).toContain("Consolas");
    expect(noteOf(text)).toMatch(/follow\. The numbers of the list from \{\w+\} "（1）" on keep Latin font Consolas, East Asian font KaiTi, which is changed in Word alone$/u);
  });
});

describe("a tracked save", () => {
  it("records the words that go along, which a rejection gives their typeface back", async () => {
    const file = quay(ALL);
    const text = await styled(file, "Normal", "SimHei", "--track");
    expect(slots(file, "这座码头有")).toEqual({});
    expect(mainXml(file).match(/<w:rPrChange /gu)?.length).toBeGreaterThanOrEqual(5);
    expect(text).toMatch(/^Saved Quay\.docx: 1 change, (?!made directly)/u);
    expect(text).toContain("so this was written directly; the words that had its old look written on them follow by tracked changes");
  });
});

it("two styles changed in one save, one that no line had before it, each give their own lines their typeface", async () => {
  const file = quay(line(run("早上六点开门。", OLD)));
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.flatMap((l) => (l.includes("早上六点") ? [l, "- 绳子", "- 渔网"] : [l])));
  const path = join(`${file}.ao`, "styles.md");
  const rows = readFileSync(path, "utf8").split("\n");
  const at = rows.findIndex((l) => l.includes("Normal · "));
  rows[at] = (rows[at] ?? "").replace(/Latin font Cambria · East Asian font SimSun/u, "KaiTi");
  writeFileSync(path, rows.toSpliced(at + 1, 0, "[List Bullet]  Georgia 13").join("\n"));
  const r = await runAo(["save", file], {});
  expect(r.exit, r.text).toBe(0);
  const face = (id: string): string | undefined =>
    new RegExp(`w:styleId="${id}".*?w:eastAsia="([^"]*)"`, "su").exec(mainXml(file, "/word/styles.xml"))?.[1];
  expect([slots(file, "早上六点开门。")["eastAsia"] ?? "", face("ListBullet")]).toEqual(["", "Georgia"]);
  expect(readFileSync(path, "utf8")).toMatch(/Normal · KaiTi/u);
});
