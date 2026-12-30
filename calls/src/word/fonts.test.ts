// Word draws the Latin, the East Asian and the complex-script letters of a run each in a font of its own: a font put on
// words is the one that their letters are drawn in, the others stay, and the folder and the receipt name what is seen.
import { expect, test } from "vitest";
import { each } from "../testing/each.ts";
import { file, grid, p, saved, under, written } from "../testing/word-folder.ts";

const SONG = 'w:ascii="Cambria" w:hAnsi="Cambria" w:eastAsia="SimSun"', ALL = 'w:ascii="SimSun" w:hAnsi="SimSun" w:eastAsia="SimSun"';
const run = (text: string, fonts: string, more = ""): string => `<w:r><w:rPr><w:rFonts ${fonts}/>${more}<w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
/** What the run of these words names for each kind of letter. */
const slots = (xml: string, words: string): Record<string, string> => {
  const fonts = /<w:rFonts([^>]*)\/>/u.exec(xml.match(/<w:r>.*?<\/w:r>/gsu)?.find((r) => r.includes(`>${words}<`)) ?? "")?.[1] ?? "";
  return Object.fromEntries([...fonts.matchAll(/w:(\w+)="([^"]*)"/gu)].map((m) => [m[1] ?? "", m[2] ?? ""]));
};

test("a font put on words is the one their script is drawn in; the fonts of the other scripts and of the words beside them stay", async () => {
  const cs = 'w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Arial"';
  await each([
    ["Chinese", para(run("这座码头有十二条船。", SONG)), ["这座码头", "SimHei"], { eastAsia: "SimHei", ascii: "Cambria", hAnsi: "Cambria" }, "[SimSun 12 pt] [这座码头]{SimHei 12 pt}有十二条船。"],
    ["Arabic", para(run("تقرير الرصيف", cs, "<w:rtl/>")), ["تقرير", "Amiri"], { cs: "Amiri", ascii: "Calibri", hAnsi: "Calibri" }, "[Arial 12 pt] [تقرير]{Amiri 12 pt} الرصيف"],
    ["Thai", para(run("รายงานท่าเรือ", cs, "<w:cs/>")), ["รายงาน", "Tahoma"], { cs: "Tahoma", ascii: "Calibri", hAnsi: "Calibri" }, "[Arial 12 pt] [รายงาน]{Tahoma 12 pt}ท่าเรือ"],
    ["Latin", para(run("The office shuts at six.", SONG)), ["The office", "Georgia"], { ascii: "Georgia", hAnsi: "Georgia", eastAsia: "SimSun" }, "[Cambria 12 pt] [The office]{Georgia 12 pt} shuts at six."],
    ["two scripts", para(run("码头在2026年有船。", SONG)), ["2026年有船", "SimHei"], { ascii: "SimHei", hAnsi: "SimHei", eastAsia: "SimHei" }, "[2026年有船]{"],
  ] as const, async (_, body, [words, font], own, line) => {
    const s = await saved(file(body), written([words, `[${words}]{font ${font}}`]));
    expect(slots(s.xml(), words)).toMatchObject(own);
    expect(s.lines[0]).toContain(line);
    expect(s.told).toContain(`"${words}" made ${font}`);
  });
  // A font of the theme would win over one named beside it, so its name goes; what says how a sign of two scripts is drawn stays.
  const themed = 'w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hint="eastAsia"';
  const s = await saved(file(para(run("“渡船”在九点离开。", themed))), written(["“渡船”", "[“渡船”]{font KaiTi}"]));
  expect(slots(s.xml(), "“渡船”")).toEqual({ asciiTheme: "minorHAnsi", hAnsiTheme: "minorHAnsi", eastAsia: "KaiTi", hint: "eastAsia" });
});

test("a line in two scripts names the font of each, one where they share it, and one of them is changed alone", async () => {
  const words = "码头在2026年有船，由Quay House管理。";
  await each([
    ["one for each", SONG, "[Latin font Cambria · East Asian font SimSun · 12 pt]", ["East Asian font SimSun", "East Asian font KaiTi"], { ascii: "Cambria", hAnsi: "Cambria", eastAsia: "KaiTi" }],
    ["one for both", ALL, "[SimSun 12 pt]", ["[SimSun 12 pt]", "[Latin font SimSun · East Asian font KaiTi · 12 pt]"], { ascii: "SimSun", hAnsi: "SimSun", eastAsia: "KaiTi" }],
  ] as const, async (_, fonts, shown, typed, own) => {
    const s = await saved(file(para(run(words, fonts))), written([...typed]));
    expect(s.folder.before.get("body.md")).toContain(`${shown} ${words}`);
    expect(slots(s.xml(), words)).toEqual(own);
    expect(s.told).toContain("made East Asian font KaiTi");
  });
  const parts = await saved(file(para(run("码头在", SONG), run("2026", SONG), run("年有船。", SONG))), (l) => l);
  expect(parts.lines[0]).toMatch(/12 pt\] 码头在2026年有船。$/u);
});

test("a table's words in another script name their font on its line, and words typed in an empty cell or in a new table have it", async () => {
  const cell = (text: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(...(text === "" ? [] : [run(text, SONG)]))}</w:tc>`;
  const rows = [["船名", "备注"], ["白鹭", "-"], ["海燕", ""]].map((r) => r.map(cell).join(""));
  const s = await saved(file(grid("", ...rows), para(run("码头。", SONG)), para(run("船坞。", SONG))), (l) => under("码头。", "", "| 日期 | 船 |", "| 四月 | 汽艇 |")(written(["| 海燕 |  |", "| 海燕 | 新船 |"])(l)));
  expect(s.folder.before.get("body.md")).toMatch(/SimSun 12 pt\] ⟦table/u);
  expect(s.lines).toContain("| 白鹭 | - |");
  for (const words of ["新船", "汽艇"]) expect(slots(s.xml(), words)).toMatchObject({ eastAsia: "SimSun" });
  expect(s.told).toContain('added "新船" made SimSun, 12 pt, as the cells around it');
});

test("a change of font that waits is told with the font that the words were drawn in and the one they are to have", async () => {
  const s = await saved(file(para(run("这座码头有十二条船。", SONG))), written(["这座码头", "[这座码头]{font SimHei}"]), { tracked: true });
  expect(s.lines.find((l) => l.includes("↳"))).toContain('"这座码头" · font SimSun → SimHei');
});

test("a span says what its words have beside their line, and taken off gives them the line's look; one with no look is refused with those there are", async () => {
  const TNR = 'w:ascii="Times New Roman" w:hAnsi="Times New Roman"';
  const rule = file(para(run("If you begin ", TNR), run("actual", TNR, '<w:color w:val="FF0000"/>'), run(" construction, you need a permit.", TNR)), p("The forms are at the office."));
  const s = await saved(rule, written(["[actual]{colour FF0000}", "actual"], ["a permit", "[a permit]{highlight yellow}"], ["The forms", "[Arial 10 pt] The forms"]));
  expect(s.folder.before.get("body.md")).toContain("[Times New Roman 12 pt] If you begin [actual]{colour FF0000} construction");
  expect(s.lines).toEqual(["[Times New Roman 12 pt] If you begin actual construction, you need [a permit]{highlight yellow}.", "[Arial 10 pt] The forms are at the office."]);
  const bad = await saved(rule, written(["{colour FF0000}", "{red ink}"]));
  expect([bad.outcome, bad.problems.length]).toEqual(["refused", 1]);
  expect(bad.told).toContain("colour RRGGBB or colour auto");
});
