// Clause numbers typed on new lines become a list's own numbers. An appendix of clauses written "- C1 …", "  - C1.1 …"
// after the last paragraph is one multi-level list, numbered "C%1" and "C%1.%2", each line at its number's depth, the
// typed numbers off its words; a clause added in a later save under the last of its level numbers itself; a heading
// keeps its style and takes its number. A number that does not go on is refused, naming the one that does, never
// written as a bullet. A numbered line two spaces in is an item of the second level.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { partText } from "./testing/word-notes.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const site = (): string =>
  wordFile(
    "Thornbury Workshop rules.docx",
    [
      p("Thornbury Workshop rules"),
      p("These rules apply to members."),
      p("Report hazards at once."),
    ].join(""),
  );

/** A part's paragraphs: each one's words, style, list and level, and whether it holds an insertion. */
function paras(xml: string) {
  return [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) => ({
    words: [...m[0].matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((t) => t[1]).join(""),
    style: /<w:pStyle w:val="([^"]+)"/u.exec(m[0])?.[1] ?? null,
    num: /<w:numId w:val="(\d+)"/u.exec(m[0])?.[1] ?? null,
    level: Number(/<w:ilvl w:val="(\d+)"/u.exec(m[0])?.[1] ?? "0"),
    ins: m[0].includes("<w:ins "),
  }));
}

/** The level texts and formats of the definition a list (numId) numbers by. */
function levels(file: string, num: string): { text: string; fmt: string }[] {
  const numbering = partText(file, "/word/numbering.xml");
  const abstract = new RegExp(
    `<w:num w:numId="${num}"[^>]*>[\\s\\S]*?<w:abstractNumId w:val="(\\d+)"`,
    "u",
  ).exec(numbering)?.[1];
  const def = new RegExp(
    `<w:abstractNum\\b[^>]*w:abstractNumId="${abstract ?? ""}"[\\s\\S]*?</w:abstractNum>`,
    "u",
  ).exec(numbering)?.[0];
  return [...(def ?? "").matchAll(/<w:lvl\b[\s\S]*?<\/w:lvl>/gu)].map((l) => ({
    text: /<w:lvlText w:val="([^"]*)"/u.exec(l[0])?.[1] ?? "",
    fmt: /<w:numFmt w:val="([^"]*)"/u.exec(l[0])?.[1] ?? "",
  }));
}

const CLAUSES: readonly (readonly [string, string])[] = [
  ["C1", "Doors"],
  ["C1.1", "Doors are opened by a member."],
  ["C1.2", "Guests sign the book at the door."],
  ["C2", "Benches"],
  ["C2.1", "Tools are returned clean."],
  ["C2.2", "Blades are covered after use."],
  ["C2.3", "Lathe work needs a second person."],
  ["C3", "Sweeping"],
];
const depth = (label: string): number => label.split(".").length;

describe("clause numbers typed on new lines", () => {
  for (const tracked of [false, true])
    it(`make an appendix of eight clauses one two-level list in their form, and a ninth numbers itself${tracked ? ", tracked" : ""}`, async () => {
      const file = site();
      const track = tracked ? ["--track"] : [];
      await runAo(["open", file, ...track], {});
      editBody(
        file,
        inserted(
          "Report hazards at once.",
          "## Appendix C: Bench rules",
          ...CLAUSES.map(([n, w]) => `${"  ".repeat(depth(n) - 1)}- ${n} ${w}`),
        ),
      );
      expect((await runAo(["save", file], {})).exit).toBe(0);
      const clauses = paras(mainXml(file)).filter((x) => CLAUSES.some(([, w]) => w === x.words));
      expect(clauses.map((x) => x.words)).toEqual(CLAUSES.map(([, w]) => w));
      expect(clauses.map((x) => x.level)).toEqual(CLAUSES.map(([n]) => depth(n) - 1));
      const num = clauses[0]?.num ?? "";
      expect(clauses.every((x) => x.num === num && num !== "")).toBe(true);
      expect(clauses.every((x) => x.ins === tracked)).toBe(true);
      expect(levels(file, num).slice(0, 2)).toEqual([
        { text: "C%1", fmt: "decimal" },
        { text: "C%1.%2", fmt: "decimal" },
      ]);
      for (const [n, w] of CLAUSES)
        expect(bodyLines(file).some((l) => l.endsWith(`- ⟨${n}⟩ ${w}`))).toBe(true);

      await runAo(["open", file, ...track], {});
      editBody(
        file,
        inserted("Lathe work needs a second person.", "  - C2.4 Gloves are worn at the bench."),
      );
      expect((await runAo(["save", file], {})).exit).toBe(0);
      const ninth = paras(mainXml(file)).find((x) => x.words === "Gloves are worn at the bench.");
      expect(ninth).toMatchObject({ num, level: 1 });
      expect(
        bodyLines(file).some((l) => l.endsWith("- ⟨C2.4⟩ Gloves are worn at the bench.")),
      ).toBe(true);
      expect(bodyLines(file).some((l) => l.endsWith("- ⟨C3⟩ Sweeping"))).toBe(true);
    });

  it("number a heading in its list where the clauses under it are items", async () => {
    const file = site();
    await runAo(["open", file], {});
    editBody(
      file,
      inserted(
        "Report hazards at once.",
        ...CLAUSES.map(([n, w]) => (depth(n) === 1 ? `### ${n} ${w}` : `- ${n} ${w}`)),
      ),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const clauses = paras(mainXml(file)).filter((x) => CLAUSES.some(([, w]) => w === x.words));
    expect(clauses.map((x) => [x.level, x.style === "Heading3"])).toEqual(
      CLAUSES.map(([n]) => [depth(n) - 1, depth(n) === 1]),
    );
    expect(new Set(clauses.map((x) => x.num)).size).toBe(1);
    expect(bodyLines(file).some((l) => l.endsWith("### ⟨C2⟩ Benches"))).toBe(true);
  });

  it("that do not go on are refused, naming the number that does, and nothing is written", async () => {
    const file = site();
    await runAo(["open", file], {});
    const was = mainXml(file);
    editBody(
      file,
      inserted(
        "Report hazards at once.",
        "- C1 Doors",
        "  - C1.1 Doors are opened by a member.",
        "  - C1.3 Guests sign the book.",
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(1);
    expect(saved.text).toContain("write C1.2 here");
    expect(mainXml(file)).toBe(was);
  });
});

describe("a numbered line", () => {
  it("written two spaces in is an item of the second level, not words", async () => {
    const file = site();
    await runAo(["open", file], {});
    editBody(
      file,
      inserted("Report hazards at once.", "1. Wear boots.", "  1. Steel toes on the yard."),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    const inner = paras(mainXml(file)).find((x) => x.words.includes("Steel toes"));
    expect(inner).toMatchObject({ words: "Steel toes on the yard.", level: 1 });
    expect(inner?.num).not.toBeNull();
  });
});
