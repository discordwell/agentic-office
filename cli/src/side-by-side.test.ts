// Body lines laid out side by side in a new table: each line rewritten as a row line that keeps its anchor, its own
// content in the left cell and a second language in the right. The moved paragraphs keep their styles and lists in
// their cells, and the new paragraphs beside them take the same, directly and tracked.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const r = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (t: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${r(t)}</w:p>`;

const HANDBOOK = (): string =>
  wordFile(
    "Choir handbook.docx",
    [
      p("Choir handbook", "Title"),
      p("Before rehearsal", "Heading1"),
      p("Warm up your voice at home."),
      p("On the night", "Heading1"),
      p("Bring your folder", "ListBullet"),
      p("Arrive by seven", "ListBullet"),
      p("See you there."),
      p("Last page."),
    ].join(""),
  );
/** Each of the six lines' words, and the second language's beside it. */
const SECOND: readonly (readonly [string, string])[] = [
  ["Choir handbook", "Livret de la chorale"],
  ["Before rehearsal", "Avant la répétition"],
  ["Warm up your voice at home.", "Échauffez votre voix chez vous."],
  ["On the night", "Le soir même"],
  ["Bring your folder", "Apportez votre classeur"],
  ["Arrive by seven", "Arrivez avant sept heures"],
];

/** Each line of the six rewritten in place as "{anchor} | its content | the same with the second language |". */
const sideBySide = (ls: string[]): string[] =>
  ls.map((l) => {
    const m = /^(\{[0-9a-z]{6}\}) (.*)$/u.exec(l);
    const pair = SECOND.find(([w]) => m?.[2]?.endsWith(w) === true);
    if (m === null || pair === undefined) return l;
    const content = m[2] ?? "";
    return `${m[1]} | ${content} | ${content.slice(0, content.length - pair[0].length)}${pair[1]} |`;
  });

/** The table's rows, each cell's paragraphs as "style words" ("-" for no style), and the body's paragraphs outside it. */
function laidOut(file: string): { rows: string[][]; outside: string[]; struck: string[] } {
  const xml = mainXml(file);
  const para = (x: string): string =>
    `${/<w:pStyle w:val="([^"]+)"/u.exec(x)?.[1] ?? "-"} ${[...x.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join("")}`;
  const tbl = /<w:tbl>[\s\S]*?<\/w:tbl>/u.exec(xml)?.[0] ?? "";
  const rows = [...tbl.matchAll(/<w:tr\b[\s\S]*?<\/w:tr>/gu)].map((tr) =>
    [...tr[0].matchAll(/<w:tc>[\s\S]*?<\/w:tc>/gu)].map((tc) =>
      [...tc[0].matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) => para(m[0])).join(" ¶ "),
    ),
  );
  const rest = [...xml.replace(tbl, "").matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) => m[0]);
  return {
    rows,
    outside: rest.map(para).filter((x) => x !== "- "),
    struck: rest.flatMap((x) =>
      [...x.matchAll(/<w:delText(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1] ?? ""),
    ),
  };
}

const LEFT = [
  "Title Choir handbook",
  "Heading1 Before rehearsal",
  "- Warm up your voice at home.",
  "Heading1 On the night",
  "ListBullet Bring your folder",
  "ListBullet Arrive by seven",
];

describe("six body lines laid out side by side", () => {
  it("rewritten as rows that keep their anchors, they move into the left cells with their styles and lists", async () => {
    const file = HANDBOOK();
    await runAo(["open", file], {});
    editBody(file, sideBySide);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const { rows, outside } = laidOut(file);
    expect(rows.map((x) => x[0])).toEqual(LEFT);
    expect(rows.map((x) => x[1])).toEqual([
      "Title Livret de la chorale",
      "Heading1 Avant la répétition",
      "- Échauffez votre voix chez vous.",
      "Heading1 Le soir même",
      "ListBullet Apportez votre classeur",
      "ListBullet Arrivez avant sept heures",
    ]);
    expect(outside).toEqual(["- See you there.", "- Last page."]);
    const again = await reopenedLines(file);
    // A new table with no table above it shades its header row, as its receipt says: its cells show that fill.
    const title = "\\[Title(?: · shaded [0-9A-F]{6})?\\]";
    expect(again.find((l) => l.includes("Choir handbook"))).toMatch(
      new RegExp(`\\| ${title} Choir handbook \\| ${title} Livret de la chorale \\|$`, "u"),
    );
    expect(again.find((l) => l.includes("Before rehearsal"))).toMatch(
      /\| # Before rehearsal \| # Avant la répétition \|$/u,
    );
    expect(again.find((l) => l.includes("Bring your folder"))).toMatch(
      /\| - ⟨•⟩ Bring your folder \| - ⟨•⟩ Apportez votre classeur \|$/u,
    );
  });

  it("tracked, the six paragraphs are struck where they stood and the table's rows are inserted", async () => {
    const file = HANDBOOK();
    await runAo(["open", file, "--track"], {});
    editBody(file, sideBySide);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const { rows, struck } = laidOut(file);
    expect(rows.map((x) => x[0])).toEqual(LEFT);
    expect(struck.join(" ")).toBe(SECOND.map(([w]) => w).join(" "));
    const marks = [...mainXml(file).matchAll(/<w:trPr>([\s\S]*?)<\/w:trPr>/gu)].map(
      (m) => m[1] ?? "",
    );
    expect(marks.filter((m) => m.includes("<w:ins ")).length).toBe(6);
  });
});
