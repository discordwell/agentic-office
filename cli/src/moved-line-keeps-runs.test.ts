// A paragraph moved by its line, cut and pasted with its anchor, is the paragraph it was: each of its words keeps the
// look it had, those no line of the folder shows too, capitals and letter spacing, whatever look its first words have.
// What the agent changed in the moved line is written on it as on a line that stayed.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (text: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (runs: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}${runs}</w:p>`;

const TEAL = '<w:color w:val="0B7A75"/>';
const WIDE = '<w:caps/><w:spacing w:val="30"/>';
const REST = [p(r("The hall opens at nine.")), p(r("Bring your own cup."))].join("");

type Run = readonly [look: string, text: string];
/**
 * The runs of the paragraph whose words start with `start`, those of one look side by side as one: no words a change
 * takes away, and no look a change records.
 */
function runsOf(xml: string, start: string): Run[] {
  const paras = [...xml.matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)].map((m) =>
    m[0].replace(
      /<w:del [\s\S]*?<\/w:del>|<w:moveFrom [^>]*[^/]>[\s\S]*?<\/w:moveFrom>|<w:rPrChange[\s\S]*?<\/w:rPrChange>/gu,
      "",
    ),
  );
  const words = (x: string): string =>
    [...x.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join("");
  const para = paras.find((x) => words(x).startsWith(start)) ?? "";
  const out: [string, string][] = [];
  for (const [run] of para.matchAll(/<w:r[ >][\s\S]*?<\/w:r>/gu)) {
    const look = /<w:rPr>([\s\S]*?)<\/w:rPr>/u.exec(run)?.[1] ?? "";
    const last = out.at(-1);
    if (last?.[0] === look) last[1] += words(run);
    else out.push([look, words(run)]);
  }
  return out.filter(([, text]) => text !== "");
}

/** Opens the file, moves its first line under the second as `edit` leaves it, and saves. */
async function moved(
  file: string,
  tracked: boolean,
  edit: (line: string) => string = (l) => l,
): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) => {
    // A line's own ↳ lines are cut and pasted with it.
    const second = lines.findIndex((l, k) => k > 0 && !/^\s*↳/u.test(l));
    const [first = "", ...own] = lines.slice(0, second);
    return [lines[second] ?? "", edit(first), ...own, ...lines.slice(second + 1)];
  });
  const saved = await runAo(["save", file, ...(tracked ? ["--track"] : [])], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

describe.each([
  ["direct", false],
  ["tracked", true],
] as const)("a line moved, %s", (_, tracked) => {
  it.each([
    ["colour", TEAL],
    ["size", '<w:sz w:val="34"/>'],
    ["font", '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>'],
    ["highlight", '<w:highlight w:val="yellow"/>'],
    ["shading", '<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>'],
    ["language", '<w:lang w:val="fr-FR"/>'],
    ["letter spacing", '<w:spacing w:val="30"/>'],
  ])("keeps the %s of its first words on those words alone", async (_name, look) => {
    const file = wordFile("Hall.docx", p(`${r("Dues.", look)}${r(" Four a month, in coins.")}`) + REST);
    await moved(file, tracked);
    expect(runsOf(mainXml(file), "Dues.")).toEqual([
      [look, "Dues."],
      ["", " Four a month, in coins."],
    ]);
  });

  it("keeps a heading's runs as they were", async () => {
    const heading = p(`${r("Dues", TEAL)}${r(" and gifts")}`, '<w:pStyle w:val="Heading1"/>');
    const file = wordFile("Hall.docx", heading + REST);
    await moved(file, tracked);
    expect(runsOf(mainXml(file), "Dues")).toEqual([
      [TEAL, "Dues"],
      ["", " and gifts"],
    ]);
  });

  it("keeps the capitals and letter spacing no line shows", async () => {
    const file = wordFile(
      "Hall.docx",
      p(`${r("Dues are ")}${r("four a month", WIDE)}${r(", in ")}${r("coins", `<w:b/>${TEAL}`)}${r(".")}`) + REST,
    );
    await moved(file, tracked);
    expect(runsOf(mainXml(file), "Dues")).toEqual([
      ["", "Dues are "],
      [WIDE, "four a month"],
      ["", ", in "],
      [`<w:b/>${TEAL}`, "coins"],
      ["", "."],
    ]);
  });

  it("writes a word changed in the moved line as in a line that stayed", async () => {
    const file = wordFile(
      "Hall.docx",
      p(`${r("Dues.", TEAL)}${r(" Four a month, ")}${r("in coins", WIDE)}${r(".")}`) + REST,
    );
    const text = await moved(file, tracked, (l) => l.replace("month", "season"));
    expect(runsOf(mainXml(file), "Dues.")).toEqual([
      [TEAL, "Dues."],
      ["", " Four a season, "],
      [WIDE, "in coins"],
      ["", "."],
    ]);
    expect(text).toContain(
      'moved "Dues. Four a month, in coins." here from line 1, now "Dues. Four a season, in coins."',
    );
  });

  it("takes off a colour the moved line no longer shows, and sets a bold it now shows", async () => {
    const file = wordFile("Hall.docx", p(`${r("Dues.", TEAL)}${r(" Four a month, in coins.")}`) + REST);
    await moved(file, tracked, (l) =>
      l.replace("[Dues.]{colour 0B7A75}", "Dues.").replace("in coins", "**in coins**"),
    );
    const now = runsOf(mainXml(file), "Dues.");
    expect(now.map(([look]) => look).join("")).not.toContain("0B7A75");
    expect(now.find(([, t]) => t === "in coins")?.[0]).toContain("<w:b/>");
  });

  it("keeps a tab set to the margin, and brackets that are the paragraph's own letters", async () => {
    const tab = '<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>';
    const file = wordFile(
      "Hall.docx",
      p(`${r("Dues.", TEAL)}<w:r>${tab}</w:r>${r(" Four ⟦odd⟧ a month.")}`) + REST,
    );
    await moved(file, tracked);
    expect(runsOf(mainXml(file), "Dues.")).toEqual([
      [TEAL, "Dues."],
      ["", " Four ⟦odd⟧ a month."],
    ]);
    // Tracked, the old place keeps its own beside the moved one.
    expect(mainXml(file).split(tab).length - 1).toBe(tracked ? 2 : 1);
  });

  it("keeps the look of words in fonts the folder names other formatting", async () => {
    const odd = '<w:outline/><w:position w:val="4"/>';
    const file = wordFile("Hall.docx", p(`${r("Dues. ", odd)}${r("Four a month.")}`) + REST);
    await moved(file, tracked);
    expect(runsOf(mainXml(file), "Dues.")).toEqual([
      [odd, "Dues. "],
      ["", "Four a month."],
    ]);
  });
});

it.each([
  ["direct", false],
  ["tracked", true],
] as const)("a line of [other formatting] moves with it, %s", async (_, tracked) => {
  // A heading whose words are not all in the bold its style gives.
  const file = wordFile(
    "Hall.docx",
    p(`${r("Dues.", '<w:b w:val="0"/>')}${r(" Four a month.", TEAL)}`, '<w:pStyle w:val="Heading2"/>') +
      REST,
  );
  let line = "";
  await moved(file, tracked, (l) => (line = l));
  expect(line).toContain("other formatting");
  expect(runsOf(mainXml(file), "Dues.")).toEqual([
    ['<w:b w:val="0"/>', "Dues."],
    [TEAL, " Four a month."],
  ]);
});

it("a paragraph with another author's pending deletion keeps its other words' looks when moved", async () => {
  const hers = 'w:author="Ilvara Quennet" w:date="2026-12-01T09:00:00Z"';
  const gone = `<w:del w:id="90" ${hers}><w:r><w:delText xml:space="preserve"> old</w:delText></w:r></w:del>`;
  const file = wordFile("Hall.docx", p(`${r("Dues.", TEAL)}${gone}${r(" Four a month.", WIDE)}`) + REST);
  await moved(file, true);
  expect(runsOf(mainXml(file), "Dues.")).toEqual([
    [TEAL, "Dues."],
    [WIDE, " Four a month."],
  ]);
});
