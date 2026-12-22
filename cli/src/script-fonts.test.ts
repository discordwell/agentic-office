// Word draws a run's Latin, East Asian and complex-script letters each in a typeface of its own (w:rFonts' slots): a
// font put on words is the one their letters are drawn in, the others stay, and the folder and the receipt name the
// typeface in effect for each script.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, fonts: string, more = ""): string =>
  `<w:r><w:rPr><w:rFonts ${fonts}/>${more}<w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const SONG = 'w:ascii="Cambria" w:hAnsi="Cambria" w:eastAsia="SimSun"';
const lineWith = (file: string, words: string): string => bodyLines(file).find((l) => l.includes(words)) ?? "";

/** The typefaces the run with `words` states, by slot, and the slots a theme font would win in. */
function slots(file: string, words: string): Record<string, string> {
  const own = mainXml(file).match(/<w:r>.*?<\/w:r>/gsu)?.find((r) => r.includes(`>${words}<`)) ?? "";
  const fonts = /<w:rFonts([^>]*)\/>/u.exec(own)?.[1] ?? "";
  return Object.fromEntries([...fonts.matchAll(/w:(\w+)="([^"]*)"/gu)].map((m) => [m[1] ?? "", m[2] ?? ""]));
}

/** A file of these paragraphs with `from` replaced in its line, saved. */
async function saved(body: string, from: string, to: string): Promise<{ file: string; text: string }> {
  const file = wordFile("Quay.docx", body);
  await runAo(["open", file], {});
  editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
  const r = await runAo(["save", file], {});
  expect(r.exit).toBe(0);
  return { file, text: r.text };
}

describe("a font put on words in a Word file", () => {
  it.each([
    ["Chinese", "这座码头", "有十二条船。", "SimHei"],
    ["Japanese", "この桟橋には", "船があります。", "MS Gothic"],
    ["Korean", "이 부두에는", "배가 있습니다.", "Dotum"],
  ])("is the one %s words are drawn in, and their Latin typeface stays", async (_, words, rest, font) => {
    const { file, text } = await saved(para(run(`${words}${rest}`, SONG)), words, `[${words}]{${font} 14 pt}`);
    expect(slots(file, words)).toMatchObject({ eastAsia: font, ascii: "Cambria", hAnsi: "Cambria" });
    expect(slots(file, rest)).toMatchObject({ eastAsia: "SimSun" });
    expect(text).toContain(`"${words}" made ${font}, 14 pt`);
    expect(lineWith(file, words)).toContain(`[SimSun 12 pt] [${words}]{${font} 14 pt}${rest}`);
  });

  it("is the one every letter of words in two scripts is drawn in", async () => {
    const { file } = await saved(
      para(run("码头在2026年有船，由Quay House管理。", SONG)),
      "2026年有船",
      "[2026年有船]{SimHei 14 pt}",
    );
    expect(slots(file, "2026年有船")).toMatchObject({ ascii: "SimHei", hAnsi: "SimHei", eastAsia: "SimHei" });
  });

  it("wins over a theme's font and keeps the hint", async () => {
    const themed = 'w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hint="eastAsia"';
    const { file } = await saved(para(run("“渡船”在九点离开。", themed)), "“渡船”", "[“渡船”]{font KaiTi}");
    const own = slots(file, "“渡船”");
    expect(own).toMatchObject({ eastAsia: "KaiTi", asciiTheme: "minorHAnsi", hint: "eastAsia" });
    expect(own).not.toHaveProperty("eastAsiaTheme");
  });

  it.each([
    ["Arabic", "تقرير", " الرصيف", "Amiri", "<w:rtl/>"],
    ["Hebrew", "דוח", " הרציף", "David", "<w:rtl/>"],
    ["Thai", "รายงาน", "ท่าเรือ", "Tahoma", "<w:cs/>"],
  ])("is the one %s words are drawn in", async (_, words, rest, font, marked) => {
    const body = para(run(`${words}${rest}`, 'w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Arial"', marked));
    const { file, text } = await saved(body, words, `[${words}]{font ${font}}`);
    expect(slots(file, words)).toMatchObject({ cs: font, ascii: "Calibri", hAnsi: "Calibri" });
    expect(text).toContain(`"${words}" made ${font}`);
    expect(lineWith(file, words)).toContain(`[Arial 12 pt] [${words}]{${font} 12 pt}${rest}`);
  });

  it("is named with the word font before it and its size after it too", async () => {
    const { file, text } = await saved(para(run("The office shuts at six.", SONG)), "The office", "[The office]{font Georgia 14 pt}");
    expect(slots(file, "The office")).toMatchObject({ ascii: "Georgia", hAnsi: "Georgia" });
    expect(text).toContain('"The office" made Georgia, 14 pt');
  });

  it("leaves the East Asian typeface of Latin words as it is", async () => {
    const { file } = await saved(para(run("The office shuts at six.", SONG)), "The office", "[The office]{font Georgia}");
    expect(slots(file, "The office")).toMatchObject({ ascii: "Georgia", hAnsi: "Georgia", eastAsia: "SimSun" });
  });
});

describe("the typefaces of a line in two scripts", () => {
  const MIXED = para(run("码头在2026年有12条船，由Quay House管理。", SONG));

  it("show one for each, and one of them is changed alone", async () => {
    const file = wordFile("Quay.docx", MIXED);
    await runAo(["open", file], {});
    expect(lineWith(file, "Quay House")).toContain(
      "[Latin font Cambria · East Asian font SimSun · 12 pt] 码头在2026年",
    );
    editBody(file, (lines) => lines.map((l) => l.replace("East Asian font SimSun", "East Asian font KaiTi")));
    const r = await runAo(["save", file], {});
    expect(r.exit).toBe(0);
    expect(mainXml(file).match(/<w:r>/gu)).toHaveLength(1);
    expect(slots(file, "码头在2026年有12条船，由Quay House管理。")).toMatchObject({ ascii: "Cambria", eastAsia: "KaiTi" });
    expect(r.text).toContain("made East Asian font KaiTi");
  });

  it("are one where the line shares it", async () => {
    const file = wordFile("Quay.docx", para(run("码头在2026年有船。", 'w:ascii="SimSun" w:hAnsi="SimSun" w:eastAsia="SimSun"')));
    await runAo(["open", file], {});
    expect(lineWith(file, "2026")).toContain("[SimSun 12 pt] 码头在2026年有船。");
  });

  it("are parted where the line shared one and another is typed for one script", async () => {
    const all = 'w:ascii="SimSun" w:hAnsi="SimSun" w:eastAsia="SimSun"';
    const { file } = await saved(
      para(run("码头在2026年有船。", all)),
      "[SimSun 12 pt]",
      "[Latin font SimSun · East Asian font KaiTi · 12 pt]",
    );
    expect(slots(file, "码头在2026年有船。")).toMatchObject({ ascii: "SimSun", hAnsi: "SimSun", eastAsia: "KaiTi" });
  });

  it("show no span where runs of figures and of Chinese words state the same ones", async () => {
    const file = wordFile("Quay.docx", para(run("码头在", SONG), run("2026", SONG), run("年有船。", SONG)));
    await runAo(["open", file], {});
    expect(lineWith(file, "2026")).toMatch(/12 pt\] 码头在2026年有船。$/u);
  });
});

describe("a table in a Word file whose words are Chinese", () => {
  const cell = (text: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(...(text === "" ? [] : [run(text, SONG)]))}</w:tc>`;
  const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${[
    ["船名", "备注"],
    ["白鹭", "-"],
    ["海燕", ""],
  ]
    .map((r) => `<w:tr>${r.map(cell).join("")}</w:tr>`)
    .join("")}</w:tbl>`;

  it("names their typeface on its line and none on a cell of a sign alone", async () => {
    const file = wordFile("Quay.docx", `${TABLE}${para(run("码头。", SONG))}`);
    await runAo(["open", file], {});
    expect(lineWith(file, "⟦table")).toContain("· SimSun 12 pt] ⟦table");
    expect(lineWith(file, "白鹭")).toContain("| 白鹭 | - |");
  });

  it("gives words typed into an empty cell the typeface of the words around it", async () => {
    const { file, text } = await saved(`${TABLE}${para(run("码头。", SONG))}`, "| 海燕 |  |", "| 海燕 | 新船 |");
    expect(slots(file, "新船")).toMatchObject({ eastAsia: "SimSun" });
    expect(text).toContain('added "新船" made SimSun, 12 pt, as the cells around it');
  });

  it("gives a new one after it their typeface, and the receipt names it", async () => {
    const { file, text } = await saved(
      `${TABLE}${para(run("码头。", SONG))}${para(run("船坞。", SONG))}`,
      "码头。",
      "码头。\n\n| 日期 | 船 |\n| 四月 | 新船 |\n",
    );
    expect(slots(file, "新船")).toMatchObject({ eastAsia: "SimSun", ascii: "Cambria" });
    expect(text).toContain('its cells are "Normal", SimSun, 12 pt');
  });
});

describe("a tracked change of the font of Chinese words", () => {
  it("tells the typeface they were drawn in and the one they are", async () => {
    const file = wordFile("Quay.docx", para(run("这座码头有十二条船。", SONG)));
    await runAo(["open", file], {});
    editBody(file, (lines) => lines.map((l) => l.replace("这座码头", "[这座码头]{font SimHei}")));
    const r = await runAo(["save", file, "--track"], {});
    expect(r.exit).toBe(0);
    expect(lineWith(file, "↳")).toContain('"这座码头" · font SimSun → SimHei');
  });
});
