// A paragraph moved by its line takes along what stands on its words: its bookmarks, so a cross-reference still finds
// them, its comments with their replies, and its links; and what the agent wrote to its comments in the same save, and
// a style or a look its line changed on the way, are written on it at its new place.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, withComments, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (text: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (runs: string, pPr = ""): string =>
  `<w:p>${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}${runs}</w:p>`;
const marked = (id: number, name: string, runs: string): string =>
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${runs}<w:bookmarkEnd w:id="${id}"/>`;
const on = (id: number, runs: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${runs}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;
const comment = (id: number, text: string): string =>
  `<w:comment w:id="${id}" w:author="Ilvara Quennet" w:date="2026-12-09T10:00:00Z" w:initials="IQ"><w:p><w:r><w:annotationRef/></w:r>${r(text)}</w:p></w:comment>`;

const TEAL = '<w:color w:val="0B7A75"/>';
const WIDE = '<w:spacing w:val="30"/>';
const REST = [p(r("The hall opens at nine.")), p(r("Bring your own cup."))].join("");
const field = (code: string, shown: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;

/** The paragraph whose words start with `start`, not one they moved away from, and with no look a change records. */
const para = (file: string, start: string): string =>
  [...mainXml(file).matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)]
    .map((m) => m[0].replace(/<w:moveFrom [^>]*[^/]>[\s\S]*?<\/w:moveFrom>|<w:([rp]PrChange)[\s\S]*?<\/w:\1>/gu, ""))
    .find((x) =>
      [...x.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)]
        .map((m) => m[1])
        .join("")
        .startsWith(start),
    ) ?? "";
/** The words between the two ends of a bookmark or a comment's range. */
const spanned = (xml: string, what: "bookmark" | "commentRange", id: number): string | null => {
  const at = new RegExp(
    `<w:${what}Start w:id="${id}"[^>]*/>([\\s\\S]*)<w:${what}End w:id="${id}"/>`,
    "u",
  ).exec(xml);
  return at === null ? null : (at[1] ?? "").replace(/<[^>]*>/gu, "");
};

/** The first line and its ↳ lines moved under the next line, each passed through `edit`; "" drops one. */
async function moved(
  file: string,
  edit: (line: string) => string = (l) => l,
  ...args: string[]
): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) => {
    const second = lines.findIndex((l, k) => k > 0 && !/^\s*↳/u.test(l));
    const own = lines.slice(0, second).map(edit);
    return [lines[second] ?? "", ...own.filter((l) => l !== ""), ...lines.slice(second + 1)];
  });
  const saved = await runAo(["save", file, ...args], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

const DUES = p(
  `${r("Dues are ")}${marked(5, "dues", r("four a month", TEAL))}${r(", ")}${on(1, r("in coins", WIDE))}${r(".")}`,
);

describe("a paragraph moved, directly", () => {
  it("takes its bookmark and its comment along, on the words they stood on", async () => {
    const file = wordFile("Hall.docx", DUES + REST);
    withComments(file, comment(1, "Why coins?"));
    const text = await moved(file);
    const xml = para(file, "Dues");
    expect(spanned(xml, "bookmark", 5)).toBe("four a month");
    expect(spanned(xml, "commentRange", 1)).toBe("in coins");
    expect(xml).toContain('<w:commentReference w:id="1"/>');
    expect(mainXml(file).match(/<w:bookmarkStart /gu)).toHaveLength(1);
    expect(bodyLines(file)[2]).toBe('  ↳ comment #1 by Ilvara Quennet on "in coins": Why coins?');
    expect(text).not.toContain("went with the words");
  });

  it("keeps them where words beside them change in the same save", async () => {
    const file = wordFile("Hall.docx", DUES + REST);
    withComments(file, comment(1, "Why coins?"));
    await moved(file, (l) => l.replace("Dues are", "All dues are").replace("in coins.", "in notes."));
    const xml = para(file, "All dues");
    expect(spanned(xml, "bookmark", 5)).toBe("four a month");
    expect(spanned(xml, "commentRange", 1)).toBe("in notes");
  });

  it("leaves a bookmark that runs on into the next paragraph where the rest of it is", async () => {
    const over = `${p(`<w:bookmarkStart w:id="5" w:name="both"/>${r("Dues are four.")}`)}${p(`${r("The hall opens at nine.")}<w:bookmarkEnd w:id="5"/>`)}`;
    const file = wordFile("Hall.docx", over + p(r("Bring your own cup.")));
    await moved(file);
    expect(spanned(mainXml(file), "bookmark", 5)).toBe("The hall opens at nine.");
  });

  it("moves though a field elsewhere shows its bookmark's words, and the field still finds it", async () => {
    const file = wordFile("Hall.docx", DUES.replace(/<w:comment(?!s).*?\/>/gu, "") + REST + p(`${r("Pay ")}${field("REF dues \\h", "four a month")}${r(".")}`));
    await moved(file);
    expect(spanned(para(file, "Dues"), "bookmark", 5)).toBe("four a month");
  });

  it.each([
    ["a reply", (l: string) => (l.includes("↳") ? `${l}\n  ↳ reply #1: The till is old.` : l), "The till is old."],
    ["its resolution", (l: string) => l.replace("↳ comment #1", "↳ resolved #1"), "resolved"],
  ])("writes %s to its comment in the same save", async (_, edit, said) => {
    const file = wordFile("Hall.docx", DUES + REST);
    withComments(file, comment(1, "Why coins?"));
    const text = await moved(file, edit);
    expect(text).toContain(said);
    expect(spanned(para(file, "Dues"), "commentRange", 1)).toBe("in coins");
    expect(bodyLines(file).slice(1, 4).join("\n")).toContain(said);
  });

  it("deletes its comment where the agent took the comment's line out", async () => {
    const file = wordFile("Hall.docx", DUES + REST);
    withComments(file, comment(1, "Why coins?"));
    const text = await moved(file, (l) => (l.includes("↳") ? "" : l));
    expect(text).toContain('thread "Why coins?" deleted');
    expect(mainXml(file)).not.toContain("w:commentReference");
    expect(spanned(para(file, "Dues"), "bookmark", 5)).toBe("four a month");
  });
});

const LINKED = p(
  `${r("Dues.", TEAL)}${r(" See ")}<w:hyperlink w:anchor="gate">${r("the gate", WIDE)}</w:hyperlink>${r(" for ")}${r("all", "<w:caps/>")}${r(" of them.")}`,
);
const GATE = p(marked(9, "gate", r("The gate is green.")));

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
] as const)("a paragraph moved, %s,", (_, args) => {
  /** The looks of the paragraph's runs, each with its words. */
  const looks = (file: string, start: string): string[][] =>
    [...para(file, start).matchAll(/<w:r>(?:<w:rPr>(.*?)<\/w:rPr>)?<w:t[^>]*>([^<]*)<\/w:t>/gu)].map(
      (m) => [m[1] ?? "", m[2] ?? ""],
    );

  it("keeps its link, and the look of the words on both sides of it", async () => {
    const file = wordFile("Hall.docx", LINKED + REST + GATE);
    await moved(file, undefined, ...args);
    expect(looks(file, "Dues.")).toEqual([
      [TEAL, "Dues."],
      ["", " See "],
      [WIDE, "the gate"],
      ["", " for "],
      ["<w:caps/>", "all"],
      ["", " of them."],
    ]);
    expect(para(file, "Dues.")).toContain('<w:hyperlink w:anchor="gate">');
  });

  it("loses the link its line no longer shows, and says so", async () => {
    const file = wordFile("Hall.docx", LINKED + REST + GATE);
    const text = await moved(file, (l) => l.replace(/\[(the gate)\]\(#gate\)/u, "$1"), ...args);
    expect(para(file, "Dues.")).not.toContain("w:hyperlink");
    expect(text).toContain('link taken off "the gate"');
  });

  it("keeps its runs beside a new line with a link", async () => {
    const file = wordFile("Hall.docx", p(`${r("Dues.", TEAL)}${r(" Four a month.")}`) + REST + GATE);
    await moved(file, (l) => `${l}\nThen see [the gate](#gate).`, ...args);
    expect(looks(file, "Dues.")).toEqual([
      [TEAL, "Dues."],
      ["", " Four a month."],
    ]);
  });

  it("becomes a heading of another level with its words' own looks, and says so", async () => {
    const heading = p(`${r("Dues", TEAL)}${r(" and gifts", WIDE)}`, '<w:pStyle w:val="Heading1"/>');
    const file = wordFile("Hall.docx", heading + REST);
    const text = await moved(file, (l) => l.replace("} # ", "} ## "), ...args);
    expect(looks(file, "Dues")).toEqual([
      [TEAL, "Dues"],
      [WIDE, " and gifts"],
    ]);
    expect(para(file, "Dues")).toContain('<w:pStyle w:val="Heading2"/>');
    expect(text).toContain("style set to Heading 2");
  });
});
