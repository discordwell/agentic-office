// A list of the document made one of the other kind: bullets typed as numbers are one numbered list that starts at the
// number typed, and numbers written as bullets are bullets, in each way a line writes them (1. in place of the bullet or
// of the whole mark, a [List Number] the file has no such style for, the shown mark typed as the other), with the lines'
// anchors and without. The new list is the file's own of that kind where it has one. A tracked save writes it as the
// tracked numbering change Word reads: the old w:numPr in w:pPrChange (ECMA-376 17.13.5.29). An item one level in turns
// alone. A new line typed "- " beside bullets made numbers stays a bullet of their list, and new numbered lines over
// them are the first of the numbered one. A number left out of one item, or of items put in another order, asks for no
// bullet: the item keeps its number, and the receipt says so.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { item, numbersOf, otherTool, para, paragraphOf, SAVES, savedWith } from "./testing/lists.ts";
import { mainXml } from "./testing/word.ts";
import { level } from "./testing/word-notes.ts";

afterEach(removeCopies);

const STEPS = ["Rinse the jars.", "Drain the jars.", "Fill the jars."];
const LATER = ["Label the lids.", "Date the lids."];

const bullet = (k: number, sign: string): string =>
  level(k, sign, 720 * (k + 1), 360).replace('w:val="decimal"', 'w:val="bullet"');
const ABSTRACTS =
  `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="hybridMultilevel"/>${bullet(0, "•")}${bullet(1, "o")}</w:abstractNum>` +
  `<w:abstractNum w:abstractNumId="8"><w:multiLevelType w:val="hybridMultilevel"/>${level(0, "%1.", 640, 320)}${level(1, "%2.", 1280, 320)}</w:abstractNum>`;
const NUMS = [7, 8].map((n) => `<w:num w:numId="${n}"><w:abstractNumId w:val="${n}"/></w:num>`);

/** A made-up jam recipe: its steps in list `id`, then, where given, two later lines in list `later`. */
const recipe = (id: number, later?: number): string =>
  otherTool(
    "Quince jam.docx",
    [
      para("Quince jam", '<w:pStyle w:val="Heading1"/>'),
      ...STEPS.map((s) => item(s, id)),
      para("Then rest them."),
      ...(later === undefined ? [] : LATER.map((s) => item(s, later))),
      para("Serve cold."),
    ].join(""),
    ABSTRACTS,
    NUMS.join(""),
  );

/** The body with each line of a step rewritten: its {anchor} and a space, its mark, its words, and its place. */
const steps =
  (write: (anchor: string, words: string, k: number) => string) =>
  (lines: string[]): string[] => {
    let k = 0;
    return lines.map((l) => {
      const m = /^(\{[0-9a-z]{6}\} )- ⟨[^⟩]*⟩ (.*)$/u.exec(l);
      return m === null || !STEPS.includes(m[2] ?? "") ? l : write(m[1] ?? "", m[2] ?? "", k++);
    });
  };

const TO_NUMBERS: readonly [string, (a: string, w: string, k: number) => string][] = [
  ["1. 2. 3. in place of the whole mark", (a, w, k) => `${a}${k + 1}. ${w}`],
  ["1. on every line", (a, w) => `${a}1. ${w}`],
  ["1. 2. 3. in place of the bullet", (a, w, k) => `${a}- ${k + 1}. ${w}`],
  ["1. 2. 3. with no anchors", (_, w, k) => `${k + 1}. ${w}`],
  ["a [List Number] the file has not", (a, w) => `${a}[List Number] ${w}`],
  ["the mark typed as ⟨1.⟩", (a, w, k) => `${a}- ⟨${k + 1}.⟩ ${w}`],
];
const TO_BULLETS: readonly [string, (a: string, w: string) => string][] = [
  ["- with the numbers left out", (a, w) => `${a}- ${w}`],
  ["- with no numbers and no anchors", (_, w) => `- ${w}`],
  ["- • in place of the number", (a, w) => `${a}- • ${w}`],
  ["• in place of the whole mark", (a, w) => `${a}• ${w}`],
  ["* in place of the whole mark", (a, w) => `${a}* ${w}`],
  ["a [List Bullet] the file has not", (a, w) => `${a}[List Bullet] ${w}`],
  ["the mark typed as ⟨•⟩", (a, w) => `${a}- ⟨•⟩ ${w}`],
];

/** The w:numPr a paragraph has and the one its tracked change keeps, as their lists' ids. */
function numbering(file: string, words: string): (string | null)[] {
  const p =
    [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].find((m) => m[0].includes(words))?.[0] ??
    "";
  const [now = "", was = ""] = p.split("<w:pPrChange");
  const id = (s: string): string | null => /<w:numId w:val="(\d+)"/u.exec(s)?.[1] ?? null;
  return [id(now), id(was)];
}
const lists = (file: string, words: readonly string[]): Set<string | null> =>
  new Set(words.map((w) => paragraphOf(file, w).numId));

describe.each(SAVES)("in a $how save", ({ how, flags }) => {
  it.each(TO_NUMBERS)("bullets typed %s are one numbered list", async (_, write) => {
    const file = recipe(7);
    await savedWith(file, flags, steps(write));
    expect(await numbersOf(file, ...STEPS)).toEqual(["1.", "2.", "3."]);
    expect(lists(file, STEPS).size).toBe(1);
    const [now, was] = numbering(file, "Drain the jars.");
    expect({ left: now !== "7", was }).toEqual({ left: true, was: how === "tracked" ? "7" : null });
  });

  it.each(TO_BULLETS)("numbers written %s are one bulleted list", async (_, write) => {
    const file = recipe(8);
    await savedWith(file, flags, steps(write));
    expect(await numbersOf(file, ...STEPS)).toEqual(["•", "•", "•"]);
    expect(lists(file, STEPS).size).toBe(1);
    const [now, was] = numbering(file, "Drain the jars.");
    expect({ left: now !== "8", was }).toEqual({ left: true, was: how === "tracked" ? "8" : null });
  });
});

/** The lines with `added` typed right over or right under the line that holds `words`. */
const beside =
  (words: string, side: "over" | "under", added: readonly string[]) =>
  (lines: string[]): string[] =>
    lines.flatMap((l) => (!l.includes(words) ? [l] : side === "over" ? [...added, l] : [l, ...added]));

describe.each(SAVES)("a new line beside lines typed as numbers in one $how save", ({ flags }) => {
  it.each([
    ["under them", "Fill the jars.", "under"],
    ["between them", "Rinse the jars.", "under"],
    ["over them", "Rinse the jars.", "over"],
  ] as const)('typed "- " %s stays in the bullets\' list', async (_, at, side) => {
    const file = recipe(7);
    const numbered = steps((a, w, k) => `${a}${k + 1}. ${w}`);
    await savedWith(file, flags, (lines) => beside(at, side, ["- Warm the jars."])(numbered(lines)));
    expect(paragraphOf(file, "Warm the jars.").numId).toBe("7");
    expect(await numbersOf(file, ...STEPS)).toEqual(["1.", "2.", "3."]);
  });

  it.each([
    ["one line", ["1. Sort the quinces."]],
    ["two lines", ["1. Sort the quinces.", "2. Wash the quinces."]],
  ])("numbered on from by them, %s over the first, is one list with them", async (_, added) => {
    const file = recipe(7);
    const numbered = steps((a, w, k) => `${a}${k + 1 + added.length}. ${w}`);
    await savedWith(file, flags, (lines) => beside("Rinse the jars.", "over", added)(numbered(lines)));
    const all = [...added.map((l) => l.slice(3)), ...STEPS];
    expect(await numbersOf(file, ...all)).toEqual(all.map((_line, k) => `${k + 1}.`));
    expect(lists(file, all).size).toBe(1);
  });

  it("over plain lines the same save numbers on from it, is one list with them", async () => {
    const all = ["Sort the quinces.", ...STEPS];
    const body = [para("Quince jam", '<w:pStyle w:val="Heading1"/>'), ...STEPS.map((s) => para(s))];
    const file = otherTool("Quince jam.docx", [...body, para("Serve cold.")].join(""), ABSTRACTS, NUMS.join(""));
    await savedWith(file, flags, (lines) =>
      beside("Rinse the jars.", "over", ["1. Sort the quinces."])(
        lines.map((l) => {
          const k = STEPS.findIndex((s) => l.endsWith(` ${s}`));
          return k < 0 ? l : l.replace(STEPS[k] ?? "", `${k + 2}. ${STEPS[k]}`);
        }),
      ),
    );
    expect(await numbersOf(file, ...all)).toEqual(["1.", "2.", "3.", "4."]);
    expect(lists(file, all).size).toBe(1);
  });
});

it("bullets typed 4. to 6. are numbered from 4", async () => {
  const file = recipe(7);
  await savedWith(file, [], steps((a, w, k) => `${a}${k + 4}. ${w}`));
  expect(await numbersOf(file, ...STEPS)).toEqual(["4.", "5.", "6."]);
});

it("bullets made numbers look as the file's own numbered list, which keeps its numbers", async () => {
  const file = recipe(7, 8);
  await savedWith(file, [], steps((a, w, k) => `${a}${k + 1}. ${w}`));
  expect(await numbersOf(file, ...STEPS, ...LATER)).toEqual(["1.", "2.", "3.", "1.", "2."]);
  const id = paragraphOf(file, "Rinse the jars.").numId;
  const numbers = mainXml(file, "/word/numbering.xml");
  const abstract = new RegExp(`<w:num w:numId="${id}"[^>]*><w:abstractNumId w:val="(\\d+)"`, "u").exec(numbers)?.[1];
  const def = new RegExp(`<w:abstractNum w:abstractNumId="${abstract}"[\\s\\S]*?</w:abstractNum>`, "u").exec(numbers)?.[0];
  expect(def).toContain('w:left="640" w:hanging="320"');
});

it("numbers made bullets join the file's own bulleted list", async () => {
  const file = recipe(8, 7);
  await savedWith(file, [], steps((a, w) => `${a}- ${w}`));
  expect(await numbersOf(file, ...STEPS, ...LATER)).toEqual(["•", "•", "•", "•", "•"]);
  expect([...lists(file, STEPS)]).toEqual(["7"]);
});

it("an item one level in turned to a bullet leaves the numbers over it", async () => {
  const inner = para("Twice, if cloudy.", '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="8"/></w:numPr>');
  const body = [item("Rinse the jars.", 8), inner, item("Drain the jars.", 8), para("Serve cold.")];
  const file = otherTool("Quince jam.docx", body.join(""), ABSTRACTS, NUMS.join(""));
  await savedWith(file, [], (ls) =>
    ls.map((l) => l.replace(/ {2}- ⟨[^⟩]*⟩ (Twice, if cloudy\.)/u, "  - • $1")),
  );
  const [inside] = await numbersOf(file, "Twice, if cloudy.");
  expect(inside).toMatch(/^[•o]$/u);
  expect(await numbersOf(file, "Rinse the jars.", "Drain the jars.")).toEqual(["1.", "2."]);
});

describe("a number left out where that asks for no bullet", () => {
  async function left(edit: (lines: string[]) => string[]) {
    const file = recipe(8);
    await runAo(["open", file], {});
    editBody(file, edit);
    const r = await runAo(["save", file], {});
    return { r, lines: bodyLines(file).filter((l) => STEPS.some((s) => l.endsWith(s))) };
  }

  it("of one item among numbered ones keeps the number, and the receipt says how a bullet is written", async () => {
    const { r, lines } = await left((ls) => ls.map((l) => l.replace("⟨2.⟩ ", "")));
    expect(lines[1]).toMatch(/ - ⟨2\.⟩ Drain the jars\.$/u);
    expect(r.text).not.toContain("no change was needed");
    expect(r.text).toMatch(/^Quince jam\.docx: nothing was written/mu);
    expect(r.text).toMatch(/body\.md line 3: .*stays numbered: for a bullet write - •/u);
  });

  it("of items put in another order keeps them numbered in it", async () => {
    const { r, lines } = await left((ls) => {
      const bare = ls.map((l) => l.replace(/⟨\d\.⟩ /u, ""));
      return [bare[0], bare[3], bare[1], bare[2], ...bare.slice(4)] as string[];
    });
    expect(r.exit).toBe(0);
    expect(lines.map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""))).toEqual([
      "- ⟨1.⟩ Fill the jars.",
      "- ⟨2.⟩ Rinse the jars.",
      "- ⟨3.⟩ Drain the jars.",
    ]);
  });
});

describe("in a table's cell", () => {
  const cell = (ps: readonly string[]): string =>
    `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${ps.join("")}</w:tc>`;
  const table = (id: number): string =>
    otherTool(
      "Quince jam.docx",
      `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell([para("Day one")])}${cell(STEPS.map((s) => item(s, id)))}</w:tr></w:tbl>${para("Serve cold.")}`,
      ABSTRACTS,
      NUMS.join(""),
    );
  /** Each step's shown mark in the row, in its order. */
  const marks = (file: string): string[] =>
    bodyLines(file)
      .filter((l) => l.includes("Day one"))
      .flatMap((l) => [...l.matchAll(/- ⟨([^⟩]*)⟩ (?:Rinse|Drain|Fill)/gu)].map((m) => m[1] ?? ""));

  it.each(SAVES)("bullets typed as numbers are numbered 1. to 3. ($how)", async ({ how, flags }) => {
    const file = table(7);
    let k = 0;
    await savedWith(file, flags, (ls) =>
      ls.map((l) => (l.includes("Day one") ? l.replace(/- ⟨•⟩/gu, () => `${++k}.`) : l)),
    );
    expect(marks(file)).toEqual(["1.", "2.", "3."]);
    const [now, was] = numbering(file, "Drain the jars.");
    expect({ left: now !== "7", was }).toEqual({ left: true, was: how === "tracked" ? "7" : null });
  });

  it.each([
    ["left out", ""],
    ["typed as ⟨•⟩", "⟨•⟩ "],
    ["typed as •", "• "],
  ])("numbers %s are bullets", async (_, mark) => {
    const file = table(8);
    await savedWith(file, [], (ls) => ls.map((l) => l.replace(/⟨\d\.⟩ /gu, mark)));
    expect(marks(file)).toEqual(["•", "•", "•"]);
    expect(STEPS.map((s) => numbering(file, s)[0])).not.toContain("8");
  });
});
