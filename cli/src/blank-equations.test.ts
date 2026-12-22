// A LibreOffice whose Math part is not installed, as a Linux package splits it off, draws a gap where a Word file has an
// equation, and the lines under it stand higher than the person's own. A look says so once and names the pages, so
// nobody mends the equation or doubts it; no page's end is given as known; and a PDF made of the file says that they
// are not in it. Nothing is said where Math is there, nor where it is not known. A stand-in soffice draws the pages.
import { writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { para, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const math = (t: string): string => `<m:oMath><m:r><m:t xml:space="preserve">${t}</m:t></m:r></m:oMath>`;
const alone = (t: string): string => `<w:p><m:oMathPara>${math(t)}</m:oMathPara></w:p>`;
const words = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const [FALL, SHAFT, WHEEL, MILL] = [
  "The mill race falls three metres.",
  "The shaft turns at ten a minute.",
  "The wheel gives off",
  "The mill stands still in August.",
];
/** An equation on its own under the first line, one among the words of the third, one in a table's cell. */
const race = (): string =>
  wordFile(
    "Mill race.docx",
    [
      para(FALL),
      alone("P = 9.8 × 3"),
      para(SHAFT),
      `<w:p>${words(`${WHEEL} `)}${math("Q = 4")}${words(" kilowatts.")}</w:p>`,
      `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para("Loss")}</w:tc><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p>${math("L = 2")}</w:p></w:tc></w:tr></w:tbl>`,
      para(MILL),
    ].join(""),
  );
const PAGES = [[FALL], [SHAFT], [`${WHEEL} kilowatts.`, "Loss", MILL]];

/** The stand-in LibreOffice, with the parts named beside it. */
function office(parts: readonly string[], pages: readonly (readonly string[])[] = PAGES): NodeJS.ProcessEnv {
  const { env } = cannedSoffice([textPdf(pages.map((p) => [...p]))]);
  for (const part of parts) writeFileSync(join(dirname(env["SOFFICE"] ?? ""), part), "");
  return env;
}
const [WRITER, MATH] = ["libswlo.so", "libsmlo.so"];
const SPLIT = [WRITER];
const about = (text: string): string[] => text.split("\n").filter((l) => /equation.*(?:not drawn|not in)|draws no equation/u.test(l));

describe("ao look, by a LibreOffice with no Math part", () => {
  it("says once how many equations it leaves blank, and on which pages", async () => {
    const file = race();
    await runAo(["open", file], { PATH: "" });
    const look = await runAo(["look", file], office(SPLIT));
    expect(look.exit, look.text).toBe(0);
    expect(about(look.text)).toEqual([
      "3 equations on pages 1 and 3 are in the file and not drawn here, as this LibreOffice has no Math part; Word draws them.",
    ]);
  });

  it("counts them alone where no folder says which page they are on", async () => {
    const look = await runAo(["look", race()], office(SPLIT));
    expect(about(look.text)).toEqual([
      "3 equations are in the file and not drawn here, as this LibreOffice has no Math part; Word draws them.",
    ]);
  });

  it("says it of one", async () => {
    const file = wordFile("Mill race.docx", [para(FALL), alone("P = 9.8 × 3"), para(MILL)].join(""));
    await runAo(["open", file], { PATH: "" });
    expect(about((await runAo(["look", file], office(SPLIT, [[FALL, MILL]]))).text)).toEqual([
      "1 equation on page 1 is in the file and not drawn here, as this LibreOffice has no Math part; Word draws it.",
    ]);
  });

  it("says nothing of a file with none", async () => {
    const file = wordFile("Mill race.docx", para(FALL) + para(MILL));
    expect(about((await runAo(["look", file], office(SPLIT, [[FALL, MILL]]))).text)).toEqual([]);
  });
});

it.each([
  ["Math is there", [WRITER, MATH]],
  ["its parts are not where they are looked for", []],
])("says nothing where %s", async (_, parts) => {
  const file = race();
  await runAo(["open", file], { PATH: "" });
  expect(about((await runAo(["look", file], office(parts))).text)).toEqual([]);
});

describe("where the pages end", () => {
  const marks = (file: string): string[] => bodyLines(file).filter((l) => l.includes("⟨page"));

  it("is not marked in a file whose equations are left blank, and is where they are drawn", async () => {
    const [blank, drawn] = [race(), race()];
    await runAo(["open", blank], office(SPLIT));
    await runAo(["open", drawn], office([WRITER, MATH]));
    expect(marks(blank)).toEqual([]);
    expect(marks(drawn).length).toBeGreaterThan(0);
  });

  it("is said by a save to be elsewhere in Word, for want of its equations", async () => {
    const TAIL = Array.from({ length: 12 }, (_, k) => `Sluice ${k + 1} is shut at dusk.`);
    const file = wordFile("Mill race.docx", [para(FALL), alone("P = 9.8 × 3"), ...TAIL.map((t) => para(t))].join(""));
    const env = office(SPLIT, [[FALL, ...TAIL]]);
    await runAo(["open", file], env);
    editBody(file, (lines) => lines.map((l) => l.replace("Sluice 12 is shut", "Sluice 12 is open")));
    const now = [...TAIL.slice(0, 11), "Sluice 12 is open at dusk."];
    const save = await runAo(["save", file], office(SPLIT, [[FALL, ...now.slice(0, 10)], now.slice(10)]));
    expect(save.text).toContain("New on its pages since ao open");
    expect(save.text).toContain("(this LibreOffice draws no equation, so Word ends its pages elsewhere)");
  });
});

it("a PDF made of the file says that its equations are not in it", async () => {
  const file = race();
  const out = join(dirname(file), "Mill race.pdf");
  const made = await runAo(["new", out, "--from", file], office(SPLIT));
  expect(made.exit, made.text).toBe(0);
  expect(about(made.text)).toEqual([
    'The 3 equations of "Mill race.docx" are not in this PDF: this LibreOffice has no Math part and leaves a gap for each. Export the PDF from Word, which draws them.',
  ]);
  const whole = join(dirname(file), "Mill race, whole.pdf");
  expect(about((await runAo(["new", whole, "--from", file], office([WRITER, MATH]))).text)).toEqual([]);
});
