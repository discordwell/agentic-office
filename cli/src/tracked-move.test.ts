// A line moved with changes tracked is one move, as Word writes a moved paragraph: its runs as they were at the old
// place and at the new, listed as one pending change, accepted or rejected as one. What a later save adds to the moved
// line stands in the move as a change of its own; one that strikes its words, or takes the line elsewhere, goes on from
// the deletion and the insertion the move is made of.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (text: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (runs: string): string => `<w:p>${runs}</w:p>`;
const TEAL = '<w:color w:val="0B7A75"/>';
const CAPS = "<w:caps/>";
const DUES = `${r("Dues.", TEAL)}${r(" Four a month.")}${r(" Pay early.", CAPS)}`;
const REST = [p(r("The hall opens at nine.")), p(r("Bring your own cup."))].join("");
const WORDS = "Dues. Four a month. Pay early.";
const [NINE, CUP] = ["The hall opens at nine.", "Bring your own cup."];

/** Runs `ao save --track` on the body's lines as `edit` leaves them, and gives what it said. */
async function save(file: string, edit: (lines: string[]) => string[]): Promise<string> {
  editBody(file, edit);
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}
/** The file with its first line, and the ↳ lines under it, moved below the next one. */
async function movedFile(runs = DUES, comments = ""): Promise<{ file: string; text: string }> {
  const file = wordFile("Hall.docx", p(runs) + REST);
  if (comments !== "") withComments(file, comments);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const text = await save(file, (ls) => {
    const next = ls.findIndex((l) => l.includes(NINE));
    return [ls[next] ?? "", ...ls.slice(0, next), ...ls.slice(next + 1)];
  });
  return { file, text };
}
const decide =
  (verb: "accept" | "reject") =>
  (ls: string[]): string[] =>
    ls.map((l) => l.replace(/^(\s*↳ your) pending (?!: all)/u, `$1 ${verb} `));
const isMoved = (l: string): boolean => l.includes("Dues.") && !l.includes("↳");
const onLine =
  (edit: (line: string) => string) =>
  (ls: string[]): string[] =>
    ls.map((l) => (isMoved(l) ? edit(l) : l));
/** Where the moved line starts and where the lines under it end. */
function own(ls: readonly string[]): readonly [number, number] {
  const at = ls.findIndex(isMoved);
  const after = ls.findIndex((l, k) => k > at && !/^\s*↳/u.test(l));
  return [at, after < 0 ? ls.length : after];
}

/** The body's paragraphs, as the file holds them. */
const paragraphs = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)].map((m) => m[0]);
const words = (xml: string): string => xml.replace(/<[^>]*>/gu, "");
const pendingOf = (file: string): string[] =>
  bodyLines(file).flatMap((l) => /^\s*↳ your pending (.*)$/u.exec(l)?.[1] ?? []);
const half = (file: string, side: "From" | "To"): string =>
  paragraphs(file).find((x) => x.includes(`<w:move${side}RangeStart`)) ?? "";

describe("a line moved with changes tracked", () => {
  it("is one move, its runs as they were at both places, and one pending change", async () => {
    const { file, text } = await movedFile();
    for (const side of ["From", "To"] as const) {
      const xml = half(file, side);
      expect(xml).toContain(DUES);
      expect(xml).toMatch(new RegExp(`<w:rPr><w:move${side} [^>]*/></w:rPr></w:pPr>`, "u"));
    }
    const names = [...mainXml(file).matchAll(/<w:move(?:From|To)RangeStart [^>]*w:name="([^"]*)"/gu)];
    expect(names).toHaveLength(2);
    expect(names[0]?.[1]).toBe(names[1]?.[1]);
    expect(mainXml(file)).not.toMatch(/<w:(?:ins|del) /u);
    expect(pendingOf(file)).toEqual([expect.stringMatching(new RegExp(`^move, .*: "${WORDS}"$`, "u"))]);
    expect(text).toContain("1 tracked change (1 moved by Agent)");
  });

  it.each([
    ["accept", [NINE, WORDS, CUP]],
    ["reject", [WORDS, NINE, CUP]],
  ] as const)("reads as it should after %s, and the receipt names the move alone", async (verb, order) => {
    const { file } = await movedFile();
    const text = await save(file, decide(verb));
    expect(paragraphs(file).map(words)).toEqual(order);
    expect(paragraphs(file).find((x) => x.includes("Dues."))).toContain(DUES);
    expect(mainXml(file)).not.toContain("w:move");
    expect(text).toMatch(new RegExp(`^- body\\.md line \\d+: ${verb}ed rev:\\d+, move by Agent$`, "mu"));
  });

  it.each([
    ["accept", 1],
    ["reject", 0],
  ] as const)("has its bookmark and its comment on its words after %s", async (verb, place) => {
    const marked = `${r("Dues.")}<w:bookmarkStart w:id="5" w:name="fee"/>${r(" Four")}<w:bookmarkEnd w:id="5"/><w:commentRangeStart w:id="1"/>${r(" a month")}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>${r(".")}`;
    const said = `<w:comment w:id="1" w:author="Ilvara Quennet" w:date="2026-12-09T10:00:00Z" w:initials="IQ"><w:p><w:r><w:annotationRef/></w:r>${r("Still so?")}</w:p></w:comment>`;
    const { file } = await movedFile(marked, said);
    await save(file, decide(verb));
    expect(paragraphs(file)[place]).toContain(marked);
    expect(bodyLines(file).join("\n")).toContain('on " a month": Still so?');
  });
});

describe("a line moved with changes tracked, then in a later save", () => {
  it.each([
    ["accept", [NINE, "Dues. Four a month. Pay very early.", CUP]],
    ["reject", [WORDS, NINE, CUP]],
  ] as const)("has a word typed into it in the move, which %s decides with it", async (verb, order) => {
    const { file } = await movedFile();
    await save(file, onLine((l) => l.replace("Pay early", "Pay very early")));
    expect(half(file, "From")).toContain(DUES);
    expect(pendingOf(file).map((l) => l.replace(/, [\d-]+/u, ""))).toEqual([
      `move: "${WORDS}"`,
      'insertion: "very "',
    ]);
    await save(file, decide(verb));
    expect(paragraphs(file).map(words)).toEqual(order);
    expect(mainXml(file)).not.toMatch(/<w:(?:move|ins |del )/u);
  });

  it.each([
    ["accept", [NINE, "Dues. Six a month. Pay early.", CUP]],
    ["reject", [WORDS, NINE, CUP]],
  ] as const)("has a word changed: a deletion and an insertion, which %s decides", async (verb, order) => {
    const { file } = await movedFile();
    await save(file, onLine((l) => l.replace("Four", "Six")));
    expect(mainXml(file)).not.toContain("w:move");
    expect(pendingOf(file).map((l) => l.replace(/, [\d-]+/u, ""))).toEqual([
      `deletion: "${WORDS}"`,
      "paragraph break deletion",
      'insertion: "Dues. Six a month. Pay early."',
      "paragraph break insertion",
    ]);
    await save(file, decide(verb));
    expect(paragraphs(file).map(words)).toEqual(order);
    expect(paragraphs(file).find((x) => x.includes("Dues."))).toContain(r(" Pay early.", CAPS));
  });

  it("has words made bold in the move, a change of their own", async () => {
    const { file } = await movedFile();
    await save(file, onLine((l) => l.replace("a month", "**a month**")));
    expect(half(file, "To")).toMatch(/<w:b\/>.*?<w:rPrChange .*?>a month</u);
    expect(pendingOf(file).map((l) => l.split(",")[0])).toEqual(["move", "format change"]);
  });

  it("takes a comment on its words", async () => {
    const { file } = await movedFile();
    await save(file, (ls) => ls.flatMap((l) => (isMoved(l) ? [l, '  ↳ comment on "Four": Is it?'] : [l])));
    const range = /<w:commentRangeStart [^>]*>(.*?)<w:commentRangeEnd /u.exec(half(file, "To"))?.[1];
    expect(words(range ?? "")).toBe("Four");
    expect(pendingOf(file)).toEqual([expect.stringContaining(`"${WORDS}"`)]);
  });

  it("is deleted: only its old place is left struck", async () => {
    const { file } = await movedFile();
    await save(file, (ls) => ls.toSpliced(own(ls)[0], own(ls)[1] - own(ls)[0]));
    expect(mainXml(file)).not.toContain("w:move");
    expect(pendingOf(file).map((l) => l.split(",")[0])).toEqual(["deletion", "paragraph break deletion"]);
    await save(file, decide("accept"));
    expect(paragraphs(file).map(words)).toEqual([NINE, CUP]);
  });

  it("is moved on, its runs as they were", async () => {
    const { file } = await movedFile();
    await save(file, (ls) => {
      const [at, to] = own(ls);
      const cut = ls.splice(at, to - at);
      return ls.toSpliced(ls.findIndex((l) => l.includes(CUP)) + 1, 0, ...cut);
    });
    await save(file, decide("accept"));
    expect(paragraphs(file).map(words)).toEqual([NINE, CUP, WORDS]);
    expect(paragraphs(file).at(-1)).toContain(DUES);
  });

  it.each([
    ["line", "A new line.", "<w:p>"],
    ["table", "| North | South |\n| Oak | Ash |", "<w:tbl>"],
  ])("gets a new %s under it, outside the move", async (_, typed, start) => {
    const { file } = await movedFile();
    await save(file, (ls) => ls.toSpliced(own(ls)[1], 0, ...typed.split("\n")));
    expect(mainXml(file)).toMatch(new RegExp(`</w:p><w:moveToRangeEnd [^>]*/>${start}`, "u"));
    await save(file, decide("reject"));
    expect(paragraphs(file).map(words)).toEqual([WORDS, NINE, CUP]);
  });
});
